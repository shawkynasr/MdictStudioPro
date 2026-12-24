import sys
import os
import shutil
import openpyxl
import subprocess
import time
import inspect
import importlib.util
import tempfile
import io
import struct
import locale
import stat
import string
import re
from contextlib import ExitStack
import xml.etree.ElementTree as ET
import zlib
from codecs import BOM_UTF8, BOM_UTF16_BE, BOM_UTF16_LE
from html import escape
from pathlib import Path

from PyQt6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QHBoxLayout, QTabWidget, QLabel, QLineEdit, 
                             QPushButton, QTextEdit, QFileDialog, QCheckBox, 
                             QComboBox, QGroupBox, QFormLayout, QMessageBox, 
                             QProgressBar, QRadioButton, QButtonGroup)
from PyQt6.QtCore import Qt, QThread, QTimer, pyqtSignal
from PyQt6.QtGui import QAction

from mdict_utils.__main__ import run as mdict_run
from mdict_utils.writer import MDictWriter as MDictUtilsWriter

from base_plugin import BaseConverterPlugin

PACK_REVISION = "Patch V3.1"

# ==========================================================
# PLUGIN MANAGER
# ==========================================================
class PluginManager:
    def __init__(self, plugin_dir="plugins"):
        self.plugins = {}
        self.load_errors = []
        
        # 1. Define the User's visible folder: ~/Documents/Mdict Studio Pro
        self.app_folder = os.path.join(Path.home(), "Documents", "Mdict Studio Pro")
        self.plugin_dir = os.path.join(self.app_folder, plugin_dir)
        
        # Create the visible folders if they don't exist
        os.makedirs(self.plugin_dir, exist_ok=True)
        
        # 2. Find the internal bundled folder (sealed inside the .app / .exe)
        if getattr(sys, 'frozen', False):
            internal_base = sys._MEIPASS # PyInstaller's hidden temp folder
        else:
            internal_base = os.path.dirname(os.path.abspath(__file__))
            
        internal_plugin_dir = os.path.join(internal_base, plugin_dir)
        
        # 3. AUTO-EXTRACT: If the user's plugin folder is empty, copy the 6 defaults over!
        if os.path.exists(internal_plugin_dir) and not os.listdir(self.plugin_dir):
            for item in os.listdir(internal_plugin_dir):
                src = os.path.join(internal_plugin_dir, item)
                dst = os.path.join(self.plugin_dir, item)
                if os.path.isfile(src):
                    shutil.copy2(src, dst)
            
            # Crucial: Copy base_plugin.py to the Documents folder too, 
            # so the user's future plugins can import it easily!
            for helper_file in ["base_plugin.py", "excel_utils.py"]:
                src = os.path.join(internal_base, helper_file)
                dst = os.path.join(self.app_folder, helper_file)
                if os.path.exists(src) and not os.path.exists(dst):
                    shutil.copy2(src, dst)

        # 4. Ensure the user's Documents folder is in sys.path so imports work
        if self.app_folder not in sys.path:
            sys.path.insert(0, self.app_folder)

        self.load_plugins()

    def load_plugins(self):
        # Gracefully handle a missing base_plugin.py (Bug #2)
        try:
            from base_plugin import BaseConverterPlugin
        except ImportError as e:
            self.load_errors.append(("Core System", f"CRITICAL: base_plugin.py is missing. {e}"))
            return

        if not os.path.exists(self.plugin_dir):
            return

        for filename in os.listdir(self.plugin_dir):
            if filename.endswith(".py") and not filename.startswith("__"):
                filepath = os.path.join(self.plugin_dir, filename)
                module_name = filename[:-3]
                
                try:
                    spec = importlib.util.spec_from_file_location(module_name, filepath)
                    module = importlib.util.module_from_spec(spec)
                    spec.loader.exec_module(module)
                    
                    for attr_name in dir(module):
                        attr = getattr(module, attr_name)
                        # Safely skip abstract classes so they don't crash the loader (Bug #6)
                        if (isinstance(attr, type) and 
                            issubclass(attr, BaseConverterPlugin) and 
                            attr is not BaseConverterPlugin and 
                            not inspect.isabstract(attr)):
                            
                            instance = attr()
                            # Key by 'id' instead of 'name' to prevent silent overwrites (Bug #1)
                            # Safely check for an ID, otherwise fall back to the display name
                            plugin_id = getattr(instance, 'id', None) or instance.name
                            self.plugins[plugin_id] = instance
                            
                except Exception as e:
                    # Catch the error instead of printing it to a hidden console (Bug #4)
                    self.load_errors.append((filename, str(e)))

# ==========================================================
# THREAD WORKERS
# ==========================================================
# Packing is scoped to one worker. mdict-utils 1.3.14 normally caches open
# input handles globally, which can return an older revision after a save.
MAX_PACK_HEADER_BYTES = 64 * 1024
SOURCE_ENCODINGS = ("utf-8", "utf-16le", "big5", "gb18030", "gbk")
DESCRIPTION_ENCODINGS = ("Auto", "Same as source", *SOURCE_ENCODINGS, "utf-16be")


def read_pack_description(path, source_encoding, choice="Auto", *, as_entry=False):
    if not Path(path).is_file():
        raise ValueError(f"Missing description file: {path}")
    with open(path, "rb") as file:
        raw = file.read() if as_entry else file.read(MAX_PACK_HEADER_BYTES * 2 + 1)
    if not as_entry and len(raw) > MAX_PACK_HEADER_BYTES * 2:
        raise ValueError("Description is too large for the 64 KiB Studio header. "
                         "Use a summary and keep the full HTML in a dictionary entry.")
    if choice == "Same as source":
        choice = source_encoding
    for bom, codec in ((BOM_UTF8, "utf-8"), (BOM_UTF16_LE, "utf-16le"),
                       (BOM_UTF16_BE, "utf-16be")):
        if raw.startswith(bom):
            if choice not in ("Auto", codec):
                raise ValueError(f"Description BOM indicates {codec}. Select Auto or {codec}.")
            choice, raw = codec, raw[len(bom):]
            break
    if choice == "Auto":
        # Never resolve conflicting valid interpretations just by trying
        # UTF-8 first. Short BOM-less CJK strings are especially ambiguous.
        codecs = ["utf-8"]
        if source_encoding != "utf-8":
            codecs.append(source_encoding)
        candidates = {}
        for codec in codecs:
            try:
                text = raw.decode(codec)
            except UnicodeDecodeError:
                continue
            if "\0" not in text:
                candidates[text] = codec
        if len(candidates) != 1:
            raise ValueError("Ambiguous or invalid description encoding. "
                             "Choose the Description Encoding explicitly.")
        text = next(iter(candidates))
        # Some short Chinese UTF-16LE strings are entirely ASCII as bytes.
        # Ask only for ambiguous bare text, never silently reinterpret it.
        if (raw.isascii() and not raw.isalnum() and 4 <= len(raw) <= 128
                and len(raw) % 2 == 0 and not re.search(rb'[\s<>]', raw)):
            alt = raw.decode("utf-16le", errors="replace")
            if all("\u3400" <= c <= "\u9fff" for c in alt):
                raise ValueError("Description may be ASCII or BOM-less UTF-16LE. "
                                 "Select UTF-8 or UTF-16LE explicitly.")
    else:
        text = raw.decode(choice, errors="strict")
    if as_entry:
        if not text.strip() or "\0" in text:
            raise ValueError("The guide must contain nonempty text without NUL characters.")
        return text
    return text.replace("\r\n", "\n").replace("\r", "\n")


def guide_summary(key):
    if not key.strip() or not any(c.isalnum() for c in key) or not key.isprintable():
        raise ValueError("Enter a printable guide headword containing letters or numbers.")
    return f"Search for {escape(key, quote=False)} in this dictionary to read the full guide."


def add_guide(records, key, text, encoding):
    # Check for duplicate lookups under either of Studio's sort modes.
    strip = re.compile("[%s ]+" % re.escape(string.punctuation))
    def canonical(word):
        return strip.sub("", word.casefold())
    normalized = canonical(key)
    if any(canonical(item["key"]) == normalized for item in records):
        raise ValueError("Guide headword already exists. Choose another headword.")
    try:
        key.encode(encoding)
        body = text.encode(encoding)
    except UnicodeEncodeError as exc:
        raise ValueError(f"Guide cannot be stored in {encoding}. Convert the dictionary source to UTF-8 first.") from exc
    records.append(dict(key=key, source=io.BytesIO(body), pos=0, size=len(body) + 1))


def _read_exact(stream, count):
    data = stream.read(count)
    if len(data) != count:
        raise ValueError("Truncated MDX/MDD output.")
    return data


def _header(stream, is_mdd, encoding):
    size, = struct.unpack(">I", _read_exact(stream, 4))
    if size > MAX_PACK_HEADER_BYTES:
        raise ValueError(f"Header is {size:,} bytes including escaped metadata. "
                         f"Studio allows {MAX_PACK_HEADER_BYTES:,} bytes. "
                         "Shorten the title or select Store full description as an MDX entry.")
    if size < 4 or size % 2:
        raise ValueError("Invalid UTF-16LE header length.")
    data = _read_exact(stream, size)
    if struct.unpack("<I", _read_exact(stream, 4))[0] != zlib.adler32(data):
        raise ValueError("Header checksum mismatch.")
    if data.startswith((BOM_UTF16_BE, BOM_UTF16_LE)) or not data.endswith(b"\0\0"):
        raise ValueError("Expected BOM-free UTF-16LE and a final NUL.")
    try:
        root = ET.fromstring(data[:-2].decode("utf-16le"))
    except (ET.ParseError, UnicodeError) as error:
        raise ValueError(f"Invalid title or description XML. Check for control characters. {error}") from error
    if root.tag != ("Library_Data" if is_mdd else "Dictionary") or len(root) or root.text:
        raise ValueError("Unexpected metadata structure.")
    required = {"GeneratedByEngineVersion": "2.0", "RequiredEngineVersion": "2.0",
                "Encrypted": "No", "Format": "" if is_mdd else "Html",
                "Encoding": "" if is_mdd else encoding.upper()}
    if any(root.get(k) != v for k, v in required.items()):
        raise ValueError("Header does not match the selected dictionary format and encoding.")
    return data


def preview_header(options):
    # Use the installed serializer, including its date, flags and terminator.
    buffer = io.BytesIO()
    MDictUtilsWriter([], **options)._write_header(buffer)
    buffer.seek(0)
    return _header(buffer, options["is_mdd"], options["encoding"])


def _verify_record_block(file, size, raw_size):
    if size < 8 or _read_exact(file, 4) != b"\x02\0\0\0":
        raise ValueError("Invalid zlib record block.")
    expected, = struct.unpack(">I", _read_exact(file, 4))
    left = size - 8
    decoder = zlib.decompressobj()
    total, checksum = 0, 1
    while left:
        chunk = _read_exact(file, min(left, 65536))
        left -= len(chunk)
        while chunk:
            plain = decoder.decompress(chunk, 1024 * 1024)
            total += len(plain)
            checksum = zlib.adler32(plain, checksum)
            if total > raw_size or decoder.unused_data:
                raise ValueError("Invalid record block boundaries.")
            chunk = decoder.unconsumed_tail
    if not decoder.eof or total != raw_size or checksum != expected:
        raise ValueError("Record length or checksum mismatch.")


def verify_output(file, writer, expected_header, encoding, count):
    """Validate this writer's plaintext v2 output before replacing a destination."""
    file.seek(0)
    if _header(file, writer._is_mdd, encoding) != expected_header:
        raise ValueError("Header changed during packing. Retry the build.")
    key_header = _read_exact(file, 40)
    if struct.unpack(">I", _read_exact(file, 4))[0] != zlib.adler32(key_header):
        raise ValueError("Key section checksum mismatch.")
    blocks, entries, plain_size, index_size, data_size = struct.unpack(">5Q", key_header)
    if (not count or entries != count or blocks != len(writer._key_blocks)
            or plain_size != writer._keyb_index_decomp_size
            or index_size != len(writer._keyb_index)
            or _read_exact(file, index_size) != writer._keyb_index):
        raise ValueError("Invalid key index or entry count.")
    start = file.tell()
    for block in writer._key_blocks:
        expected = block.get_block()
        if _read_exact(file, len(expected)) != expected:
            raise ValueError("Key block differs from the compiled source.")
    if file.tell() - start != data_size:
        raise ValueError("Invalid key section length.")
    blocks, entries, index_size, data_size = struct.unpack(">4Q", _read_exact(file, 32))
    if (entries != count or not blocks or blocks != len(writer._record_blocks)
            or index_size != blocks * 16 or index_size != len(writer._recordb_index)):
        raise ValueError("Invalid record count or index length.")
    index = _read_exact(file, index_size)
    if index != writer._recordb_index:
        raise ValueError("Record index mismatch.")
    start = file.tell()
    total = 0
    for size, plain_size in struct.iter_unpack(">QQ", index):
        _verify_record_block(file, size, plain_size)
        total += plain_size
    if file.tell() - start != data_size or file.read(1) or total != writer._total_record_len:
        raise ValueError("Incorrect record section length.")


def _signature(stat):
    return stat.st_dev, stat.st_ino, stat.st_size, stat.st_mtime_ns


class _JobEntry:
    """Offset and record interface used by mdict-utils' v2 block builders."""
    __slots__ = ("offset", "key", "key_null", "key_len", "record_size", "source", "pos", "stamp")

    def __init__(self, item, offset, codec, width):
        self.offset = offset
        self.key = item["key"].encode(codec)
        self.key_null = self.key + bytes(width)
        self.key_len = len(self.key) // width
        if not 0 < self.key_len <= 65535:
            raise ValueError("Key length is outside the MDX v2 range.")
        self.record_size = item["size"]
        self.source = item["source"]
        self.pos = item.get("pos")
        self.stamp = item.get("stamp")

    def get_record_null(self):
        if self.pos is None:
            with open(self.source, "rb") as resource:
                if _signature(os.fstat(resource.fileno())) != self.stamp:
                    raise ValueError(f"Resource changed during packing: {self.source}")
                data = resource.read()
        else:
            self.source.seek(self.pos)
            data = self.source.read(self.record_size - 1) + b"\0"
        if len(data) != self.record_size:
            raise ValueError("Source size changed while writing records.")
        return data


class MDictWriterCustomSort(MDictUtilsWriter):
    def __init__(self, *args, sort_style="mdict-utils", **kwargs):
        self._sort_style = sort_style
        super().__init__(*args, **kwargs)

    def _build_offset_table(self, items):
        strip = re.compile("[%s ]+" % re.escape(string.punctuation))
        ascii_lower = str.maketrans(string.ascii_uppercase, string.ascii_lowercase)

        def sort_key(item):
            key = item["key"]
            key = key.translate(ascii_lower) if self._sort_style == "mdxbuilder" else key.lower()
            return locale.strxfrm(key if self._is_mdd else strip.sub("", key))

        items.sort(key=sort_key)
        self._offset_table = []
        offset = 0
        for item in items:
            entry = _JobEntry(item, offset, self._python_encoding, self._encoding_length)
            self._offset_table.append(entry)
            offset += entry.record_size
        self._total_record_len = offset


def _index_text(path, encoding, stack):
    source = stack.enter_context(open(path, "rb"))
    original = _signature(os.fstat(source.fileno()))
    if encoding in ("utf-16le", "gb18030"):
        # These input encodings are not accepted as writer labels. Stream
        # conversion into a private seekable file, retaining line endings.
        converted = stack.enter_context(tempfile.TemporaryFile(mode="w+b"))
        text = stack.enter_context(io.TextIOWrapper(source, encoding=encoding, newline=""))
        for line in text:
            converted.write(line.encode("utf-8"))
        converted.seek(0)
        source, encoding = converted, "utf-8"
    if encoding == "utf-8" and source.read(3) != BOM_UTF8:
        source.seek(0)
    records = []
    key = None
    offset = source.tell()
    for number, raw in enumerate(source, 1):
        line = raw.decode(encoding, errors="strict")
        if "\0" in line:
            raise ValueError(f"Unexpected NUL at line {number}. Check Source Encoding.")
        value = line.strip()
        if value == "</>":
            if key is None or not has_body:
                raise ValueError(f"Missing headword or definition at line {number}.")
            records.append(dict(key=key, pos=start, size=offset - start + 1, source=source))
            key = None
        elif key is None:
            if value:
                key, start, has_body = value, offset + len(raw), False
        elif value:
            has_body = True
        offset += len(raw)
    if key is not None:
        raise ValueError(f"Unfinished entry {key[:80]!r}. Add a final </> line.")
    if not records:
        raise ValueError("No complete dictionary entries were found.")
    return records, original


def _raise_walk_error(error):
    raise error


def _resources(folder, destination):
    if not folder.is_dir():
        raise ValueError(f"Resource directory does not exist: {folder}")
    items = []
    for root, _, names in os.walk(folder, onerror=_raise_walk_error):
        for name in names:
            path = Path(root) / name
            if path == destination or (destination.exists() and path.samefile(destination)):
                continue
            stamp = path.stat()
            if not stat.S_ISREG(stamp.st_mode):
                raise ValueError(f"Invalid resource: {path}")
            key = "\\" + str(path.relative_to(folder)).replace("/", "\\")
            items.append(dict(key=key, source=path, size=stamp.st_size, stamp=_signature(stamp)))
    if not items or not any(item["size"] for item in items):
        raise ValueError("The resource directory contains no nonempty resources.")
    return items


class PythonPackWorker(QThread):
    succeeded = pyqtSignal(str)
    error = pyqtSignal(str)
    log_msg = pyqtSignal(str)

    def __init__(self, input_path, output_path, sort_style, is_mdd=False,
                 encoding="utf-8", title="", description_path="",
                 key_size=32*1024, record_size=64*1024, description_encoding="Auto", guide_key=None):
        super().__init__()
        self.input_path = input_path
        self.output_path = output_path
        self.sort_style = sort_style
        self.is_mdd = is_mdd
        self.encoding = encoding
        self.title = title
        self.description_path = description_path
        self.description_encoding = description_encoding
        self.guide_key = guide_key.strip() if guide_key is not None else None
        self.key_size = key_size
        self.record_size = record_size

    def run(self):
        try:
            self._pack()
        except Exception as error:
            self.error.emit(f"Packing Failed: {error}")
        else:
            self.succeeded.emit(("MDD" if self.is_mdd else "MDX") + " Pack Successful!")

    def _pack(self):
        if not self.input_path or not self.output_path:
            raise ValueError("Both input and output paths are required.")
        src = Path(self.input_path).absolute()
        dst = Path(self.output_path).absolute()
        if dst.is_symlink():
            raise ValueError("Select a regular output filename instead of a symbolic link.")
        original_output = _signature(dst.stat()) if dst.exists() else None
        for path in (src, self.description_path):
            if path and dst.exists() and Path(path).exists() and dst.samefile(path):
                raise ValueError("The destination cannot be an input file.")
        description = ""
        metadata_stamp = None
        if self.description_path:
            metadata_stamp = _signature(Path(self.description_path).stat())
            description = read_pack_description(self.description_path, self.encoding, self.description_encoding,
                                                as_entry=self.guide_key is not None)
        if self.guide_key is not None:
            if self.is_mdd or not self.description_path:
                raise ValueError("Select a Description File for the MDX guide entry.")
            guide_body = description
            description = guide_summary(self.guide_key)
        encoding = "utf-8" if self.is_mdd or self.encoding in ("utf-16le", "gb18030") else self.encoding
        options = dict(title=self.title, description=description, encoding=encoding, is_mdd=self.is_mdd,
                       key_size=self.key_size, record_size=self.record_size)
        expected = preview_header(options)
        self.log_msg.emit(f"Serialized header uses {len(expected):,} of {MAX_PACK_HEADER_BYTES:,} bytes.")
        with ExitStack() as stack:
            if self.is_mdd:
                self.log_msg.emit("Scanning resource directory...")
                items = _resources(src, dst)
            else:
                if not src.is_file():
                    raise ValueError(f"Missing source text: {src}")
                if self.encoding != encoding:
                    self.log_msg.emit(f"Converting {self.encoding} source to UTF-8 for MDX output.")
                self.log_msg.emit("Checking entries and indexing source text...")
                items, stamp = _index_text(src, self.encoding, stack)
                if self.guide_key is not None:
                    add_guide(items, self.guide_key, guide_body, encoding)
                    self.log_msg.emit(f"Added one guide entry: {escape(self.guide_key)}")
            count = len(items)
            writer = MDictWriterCustomSort(items, sort_style=self.sort_style, **options)
            if not self.is_mdd:
                del items
            dst.parent.mkdir(parents=True, exist_ok=True)
            self.log_msg.emit(f"Writing and validating staged output for {count:,} entries...")
            with tempfile.NamedTemporaryFile(mode="w+b", dir=dst.parent, prefix=".mdict-", delete=False) as file:
                staged = Path(file.name)
                stack.callback(staged.unlink, missing_ok=True)
                writer.write(file)
                verify_output(file, writer, expected, encoding, count)
                file.flush()
                os.fsync(file.fileno())
            if self.is_mdd:
                for item in items:
                    if _signature(item["source"].stat()) != item["stamp"]:
                        raise ValueError(f"Resource changed during packing: {item['source']}")
            elif _signature(src.stat()) != stamp:
                raise ValueError("Source changed during packing. Please retry.")
            if metadata_stamp and _signature(Path(self.description_path).stat()) != metadata_stamp:
                raise ValueError("Description changed during packing. Please retry.")
            if dst.is_symlink() or (_signature(dst.stat()) if dst.exists() else None) != original_output:
                raise ValueError("Destination changed during packing. Please retry.")
            os.replace(staged, dst)


class MdictCliWorker(QThread):
    finished = pyqtSignal(str)
    error = pyqtSignal(str)
    log_msg = pyqtSignal(str)

    def __init__(self, cli_args):
        super().__init__()
        self.cli_args = cli_args

    def run(self):
        self.log_msg.emit(f"Running native mdict: mdict {' '.join(self.cli_args)}")
        
        old_argv = sys.argv
        old_stdout = sys.stdout
        captured_out = io.StringIO()
        
        try:
            sys.argv = ["mdict"] + self.cli_args
            sys.stdout = captured_out  # Catch all print statements!
            exit_code = mdict_run()
            
            # Funnel the captured text to the UI
            output_text = captured_out.getvalue().strip()
            if output_text:
                self.log_msg.emit(output_text)
                
            if exit_code in (0, None):
                self.finished.emit("Operation completed successfully.")
            else:
                self.error.emit(f"mdict_utils exited with code: {exit_code}")
                
        except SystemExit as e:
            output_text = captured_out.getvalue().strip()
            if output_text:
                self.log_msg.emit(output_text)

            if e.code in (0, None):
                self.finished.emit("Operation completed successfully.")
            else:
                self.error.emit(f"Process exited with error code: {e.code}")
        except Exception as e:
            self.error.emit(f"Operation failed: {str(e)}")
        finally:
            sys.argv = old_argv
            sys.stdout = old_stdout

class PluginWorker(QThread):
    """Executes dynamic dictionary parsers safely in the background."""
    progress_changed = pyqtSignal(int)
    log_msg = pyqtSignal(str)
    finished = pyqtSignal(str)
    error = pyqtSignal(str)

    def __init__(self, plugin: BaseConverterPlugin, infile: str, outfile: str, encoding: str):
        super().__init__()
        self.plugin = plugin
        self.infile = infile
        self.outfile = outfile
        self.encoding = encoding

    def run(self):
        try:
            summary = self.plugin.convert(
                input_file=self.infile,
                output_file=self.outfile,
                encoding=self.encoding,
                progress_callback=self.progress_changed.emit,
                log_callback=self.log_msg.emit
            )
            self.finished.emit(summary)
        except Exception as e:
            self.error.emit(str(e))

# ==========================================================
# MAIN APPLICATION
# ==========================================================
class MdictStudio(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"Mdict Studio Pro V2.2.0 · {PACK_REVISION} By (Shawky Nasr)")
        self.resize(900, 750)
        
        self.mdict_path = shutil.which("mdict") or "mdict"
        self.python_path = sys.executable
        
        # Keep references to prevent threads from being garbage collected
        self.active_workers = [] 

        self.create_menu_bar()

        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        self.layout = QVBoxLayout(main_widget)

        self.tabs = QTabWidget()
        self.layout.addWidget(self.tabs)

        self.init_pack_tab()       # Tab 1
        self.init_unpack_tab()     # Tab 2
        self.init_plugin_tab()     # Tab 3: Converters (Plugins) moved here
        self.init_database_tab()   # Tab 4
        self.init_morphology_tab() # Tab 5
        self.init_tools_tab()      # Tab 6

        self.layout.addWidget(QLabel("Process Log:"))
        self.log_output = QTextEdit()
        self.log_output.setReadOnly(True)
        self.log_output.setStyleSheet("font-family: Menlo, Monaco; font-size: 12px; background-color: #1e1e1e; color: #00ff00;")
        self.log_output.setFixedHeight(180)
        self.layout.addWidget(self.log_output)
        
        self.progress = QProgressBar()
        self.progress.setTextVisible(False)
        self.layout.addWidget(self.progress)
    # ---> THE ERROR DISPLAY CODE HERE <---
        if hasattr(self, 'plugin_mgr') and self.plugin_mgr.load_errors:
            self.log_output.append("<b><font color='red'>⚠️ Plugin Load Errors Detected:</font></b>")
            for filename, err in self.plugin_mgr.load_errors:
                self.log_output.append(f"<font color='red'> - <b>{filename}</b>: {err}</font>")
            self.log_output.append("<br>")

    def closeEvent(self, event):
        if self.active_workers:
            event.ignore()
            self.log_output.append("Wait for the current task to finish before closing.")
            return
        super().closeEvent(event)

    def lock_ui(self):
        """Locks the UI to prevent concurrent operations and race conditions."""
        self.tabs.setEnabled(False)

    def unlock_ui(self):
        """Unlocks the UI only if no background workers are currently active."""
        if not self.active_workers:
            self.tabs.setEnabled(True)

    def create_menu_bar(self):
        menu_bar = self.menuBar()
        help_menu = menu_bar.addMenu("&Help")
        about_action = QAction("About Mdict Studio Pro", self)
        about_action.triggered.connect(self.show_about_dialog)
        help_menu.addAction(about_action)

    def show_about_dialog(self):
        msg = QMessageBox(self)
        msg.setWindowTitle("About Mdict Studio Pro")
        # Enable rich text and clickable links
        msg.setTextFormat(Qt.TextFormat.RichText)
        msg.setTextInteractionFlags(Qt.TextInteractionFlag.TextBrowserInteraction)
        
        msg.setText(
            f"<h3>Mdict Studio Pro V2.2.0 · {PACK_REVISION}</h3>"
            "<p><b>Author:</b> Shawky Nasr &lt;shawkynasr@126.com&gt;</p>"
            "<p><b>GitHub:</b> <a href='https://github.com/shawkynasr/MdictStudioPro'>Official Repository</a></p>"
        )
        msg.exec()

    # ==========================================================
    # 0. PLUGIN TAB (New Modular Converter)
    # ==========================================================
    def init_plugin_tab(self):
        tab = QWidget()
        layout = QVBoxLayout()
        self.plugin_mgr = PluginManager()

        grp_plugin = QGroupBox("Select Dictionary Converter")
        form_plugin = QFormLayout()
        self.combo_plugins = QComboBox()
        self.combo_plugins.currentIndexChanged.connect(self.on_plugin_selected)
        
        self.lbl_plugin_desc = QLabel()
        self.lbl_plugin_desc.setWordWrap(True)
        self.lbl_plugin_desc.setStyleSheet("color: gray; font-style: italic;")
        
        btn_reload = QPushButton("🔄 Refresh Plugins")
        btn_reload.clicked.connect(self.reload_plugins)
        
        # NEW Open Folder Button
        btn_open_folder = QPushButton("📂 Open Plugins Folder")
        btn_open_folder.clicked.connect(self.open_plugin_folder)
        
        btn_layout = QHBoxLayout()
        btn_layout.addWidget(btn_reload)
        btn_layout.addWidget(btn_open_folder)
        
        form_plugin.addRow("Plugin:", self.combo_plugins)
        form_plugin.addRow("Description:", self.lbl_plugin_desc)
        form_plugin.addRow("", btn_layout) # <--- Now it adds the layout with BOTH buttons!
        grp_plugin.setLayout(form_plugin)
        layout.addWidget(grp_plugin)

        grp_io = QGroupBox("Input / Output")
        form_io = QFormLayout()
        
        self.plugin_src_line = QLineEdit()
        self.plugin_src_btn = QPushButton("Browse")
        self.plugin_src_btn.clicked.connect(self.browse_plugin_file)
        
        src_layout = QHBoxLayout()
        src_layout.addWidget(self.plugin_src_line)
        src_layout.addWidget(self.plugin_src_btn)
        
        self.plugin_encoding = QComboBox()
        
        form_io.addRow("Source File:", src_layout)
        form_io.addRow("Encoding:", self.plugin_encoding)
        grp_io.setLayout(form_io)
        layout.addWidget(grp_io)

        btn_convert = QPushButton("⚡ Run Converter Plugin")
        btn_convert.setFixedHeight(45)
        btn_convert.clicked.connect(self.run_plugin)
        layout.addWidget(btn_convert)

        layout.addStretch()
        tab.setLayout(layout)
        self.tabs.addTab(tab, "Converters (Plugins)")
        
        self.reload_plugins() # Initialize list

    def reload_plugins(self):
        # Clear old data before reloading
        self.plugin_mgr.plugins.clear()
        self.plugin_mgr.load_errors.clear()
        
        self.plugin_mgr.load_plugins()
        
        self.combo_plugins.clear()
        self.combo_plugins.addItems(list(self.plugin_mgr.plugins.keys()))
        
        if not self.plugin_mgr.plugins:
            # If empty, print the EXACT absolute path it tried to read to the UI
            self.lbl_plugin_desc.setText(f"No plugins found in:\n{self.plugin_mgr.plugin_dir}")

    def open_plugin_folder(self):
        import platform
        import subprocess
        path = self.plugin_mgr.plugin_dir
        
        if platform.system() == "Windows":
            os.startfile(path)
        elif platform.system() == "Darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    def on_plugin_selected(self):
        plugin_name = self.combo_plugins.currentText()
        if plugin_name in self.plugin_mgr.plugins:
            plugin = self.plugin_mgr.plugins[plugin_name]
            self.lbl_plugin_desc.setText(plugin.description)
            self.plugin_encoding.clear()
            self.plugin_encoding.addItems(plugin.default_encodings)

    def browse_plugin_file(self):
        plugin_name = self.combo_plugins.currentText()
        filter_str = "All Files (*.*)"
        if plugin_name in self.plugin_mgr.plugins:
            filter_str = self.plugin_mgr.plugins[plugin_name].file_filter
            
        f, _ = QFileDialog.getOpenFileName(self, "Select Source", "", filter_str)
        if f: self.plugin_src_line.setText(f)

    def run_plugin(self):
        plugin_name = self.combo_plugins.currentText()
        infile = self.plugin_src_line.text()
        
        if not plugin_name or plugin_name not in self.plugin_mgr.plugins:
            return QMessageBox.warning(self, "Error", "No valid plugin selected.")
        if not infile:
            return QMessageBox.warning(self, "Error", "Please select an input file.")

        plugin = self.plugin_mgr.plugins[plugin_name]
        encoding = self.plugin_encoding.currentText()
        outfile = infile + "_mdict_source.txt"

        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.log_output.append(f"--- Starting Plugin: {plugin.name} ---")

        worker = PluginWorker(plugin, infile, outfile, encoding)
        worker.progress_changed.connect(self.progress.setValue)
        worker.log_msg.connect(self.log_output.append)
        worker.finished.connect(self.on_success)
        worker.error.connect(self.on_error)
        
        self.active_workers.append(worker)
        
        def cleanup_plugin_worker():
            if worker in self.active_workers:
                self.active_workers.remove(worker)
            self.unlock_ui()

        worker.finished.connect(cleanup_plugin_worker)
        if hasattr(worker, 'error'):
            worker.error.connect(cleanup_plugin_worker)
            
        self.lock_ui()
        worker.start()

    # ==========================================================
    # 1. PACKING TAB
    # ==========================================================
    def init_pack_tab(self):
        tab = QWidget()
        layout = QVBoxLayout()
        
        grp_src = QGroupBox("1. Source Files")
        form = QFormLayout()
        self.txt_source = self.create_file_selector("Select Source TXT/HTML", "Text Files (*.txt *.html)")
        
        # --------------------------------
        
        self.pack_encoding = QComboBox()
        self.pack_encoding.addItems(SOURCE_ENCODINGS)
        self.pack_encoding.setToolTip("UTF-16LE and GB18030 source files are converted to UTF-8 when packed.")
        
        self.mdd_source_dir = self.create_dir_selector("Select Resource Folder (for MDD)")
        
        form.addRow("Source Text:", self.txt_source)
        form.addRow("Source Encoding:", self.pack_encoding)
        form.addRow("Resource Dir:", self.mdd_source_dir)
        grp_src.setLayout(form)
        layout.addWidget(grp_src)

        grp_meta = QGroupBox("2. Metadata (Optional)")
        form_meta = QFormLayout()
        self.meta_title = QLineEdit()
        self.meta_desc = self.create_file_selector("Select Description HTML", "HTML (*.html *.txt)")
        form_meta.addRow("Title:", self.meta_title)
        form_meta.addRow("Description File:", self.meta_desc)
        self.desc_encoding = QComboBox()
        self.desc_encoding.addItems(DESCRIPTION_ENCODINGS)
        self.desc_encoding.setToolTip("For BOM-less legacy files select the description encoding explicitly.")
        form_meta.addRow("Description Encoding:", self.desc_encoding)
        self.store_guide = QCheckBox("Store full description as an MDX entry")
        self.store_guide.setToolTip("Adds one searchable MDX entry and a short header. MDD skips this description.")
        self.guide_name = QLineEdit("Dictionary Guide")
        self.guide_name.setEnabled(False)
        self.store_guide.toggled.connect(self.guide_name.setEnabled)
        guide_row = QHBoxLayout()
        guide_row.addWidget(self.store_guide)
        guide_row.addWidget(self.guide_name)
        form_meta.addRow("Guide headword:", guide_row)
        self.desc_preview = QLabel("For files without a BOM, select the correct description encoding.")
        self.desc_preview.setTextFormat(Qt.TextFormat.PlainText)
        self.desc_preview.setWordWrap(True)
        form_meta.addRow("Preview:", self.desc_preview)
        self.preview_timer = QTimer(self)
        self.preview_timer.setSingleShot(True)
        self.preview_timer.setInterval(300)
        self.preview_timer.timeout.connect(self.preview_description)
        for signal in (self.meta_desc.findChild(QLineEdit).textChanged, self.desc_encoding.currentTextChanged,
                       self.pack_encoding.currentTextChanged, self.meta_title.textChanged,
                       self.store_guide.toggled, self.guide_name.textChanged):
            signal.connect(lambda *_: self.preview_timer.start())
        grp_meta.setLayout(form_meta)
        layout.addWidget(grp_meta)

        grp_out = QGroupBox("3. Output")
        layout_out = QHBoxLayout()
        self.pack_out_path = QLineEdit()
        self.pack_out_path.setPlaceholderText("Output filename will be auto-generated if empty")
        layout_out.addWidget(self.pack_out_path)
        grp_out.setLayout(layout_out)
        layout.addWidget(grp_out)
        # ==========================================
        # 4. Sorting Standard Block (New code)
        # ==========================================
        grp_sort = QGroupBox("4. Sorting Standard")
        sort_layout = QHBoxLayout()
        
        self.radio_sort_mdictutils = QRadioButton("mdict-utils / Unicode (BlueDict, GoldenDict)")
        self.radio_sort_mdxbuilder = QRadioButton("MdxBuilder (MDict, DictTango)")
        # Recommendation: Set MdxBuilder as default since it fixes the core bug!
        self.radio_sort_mdxbuilder.setChecked(True)
        
        self.sort_style_group = QButtonGroup(self)
        # CRITICAL FIX: Add IDs (2 for mdictutils, 1 for mdxbuilder) to match our Worker logic
        self.sort_style_group.addButton(self.radio_sort_mdictutils, 2) # ID 2
        self.sort_style_group.addButton(self.radio_sort_mdxbuilder, 1) # ID 1
        
        sort_layout.addWidget(self.radio_sort_mdictutils)
        sort_layout.addWidget(self.radio_sort_mdxbuilder)
        grp_sort.setLayout(sort_layout)
        
        layout.addWidget(grp_sort)
        
        btn_layout = QHBoxLayout()
        btn_pack_mdx = QPushButton("🔨 Build MDX")
        btn_pack_mdx.setFixedHeight(40)
        btn_pack_mdx.clicked.connect(self.run_pack_mdx)
        
        btn_pack_mdd = QPushButton("📦 Build MDD")
        btn_pack_mdd.setFixedHeight(40)
        btn_pack_mdd.clicked.connect(self.run_pack_mdd)

        btn_layout.addWidget(btn_pack_mdx)
        btn_layout.addWidget(btn_pack_mdd)
        layout.addLayout(btn_layout)
        
        layout.addStretch()
        tab.setLayout(layout)
        self.tabs.addTab(tab, "Pack (Build)")

    # ==========================================================
    # 2. UNPACK TAB
    # ==========================================================
    def init_unpack_tab(self):
        tab = QWidget()
        layout = QVBoxLayout()

        grp_in = QGroupBox("Input Dictionary")
        form = QFormLayout()
        self.unpack_src = self.create_file_selector("Select MDX/MDD", "Mdict Files (*.mdx *.mdd)")
        
        self.unpack_encoding = QComboBox()
        self.unpack_encoding.addItems(["Auto-Detect", "utf-8", "utf-16le", "big5", "gb18030", "gbk"])
        
        form.addRow("File:", self.unpack_src)
        form.addRow("Force Encoding:", self.unpack_encoding)
        grp_in.setLayout(form)
        layout.addWidget(grp_in)

        btn_unpack = QPushButton("🔓 Extract to Folder")
        btn_unpack.setFixedHeight(40)
        btn_unpack.clicked.connect(self.run_unpack)
        layout.addWidget(btn_unpack)

        layout.addStretch()
        tab.setLayout(layout)
        self.tabs.addTab(tab, "Unpack (Extract)")

    # ==========================================================
    # OTHER TABS (Simplified for brevity, matches original)
    # ==========================================================
    def init_database_tab(self):
        tab = QWidget()
        layout = QVBoxLayout()
        lbl = QLabel("Convert between Text/MDX and fast SQLite Databases (useful for queries).")
        layout.addWidget(lbl)
        
        grp_1 = QGroupBox("TXT <-> DB")
        l1 = QHBoxLayout()
        self.db_txt_src = self.create_file_selector("Source", "Files (*.txt *.db)")
        btn_txt2db = QPushButton("TXT -> DB")
        btn_txt2db.clicked.connect(lambda: self.run_shell_cmd([self.mdict_path, "--txt-db", self.db_txt_src.text()]))
        l1.addWidget(self.db_txt_src)
        l1.addWidget(btn_txt2db)
        grp_1.setLayout(l1)
        layout.addWidget(grp_1)

        layout.addStretch()
        tab.setLayout(layout)
        self.tabs.addTab(tab, "Database (SQLite)")

    def init_morphology_tab(self):
        tab = QWidget()
        layout = QVBoxLayout()
        grp_scripts = QGroupBox("External Scripts Setup")
        form = QFormLayout()
        self.path_addflex = self.create_file_selector("Locate 'addflex.py'", "Python (*.py)")
        self.path_wordforms = self.create_file_selector("Locate 'wordforms.txt'", "Text (*.txt)")
        form.addRow("addflex.py:", self.path_addflex)
        form.addRow("wordforms:", self.path_wordforms)
        grp_scripts.setLayout(form)
        layout.addWidget(grp_scripts)
        layout.addStretch()
        tab.setLayout(layout)
        self.tabs.addTab(tab, "Morphology")

    def init_tools_tab(self):
        tab = QWidget()
        layout = QVBoxLayout()
        
        # --- NEW: Inspect MDX Feature ---
        grp_info = QGroupBox("Inspect MDX (Get Meta Info and Styles)")
        l_info = QHBoxLayout()
        self.info_src = self.create_file_selector("Select MDX", "MDX (*.mdx)")
        btn_info = QPushButton("Get Meta Info")
        
        # Connect the button to mdict-utils with the '-m' flag
        btn_info.clicked.connect(
            lambda: self.run_shell_cmd([self.mdict_path, "-m", self.info_src.text()])
        )
        
        # --- NEW EXPORT BUTTON ---
        btn_export_style = QPushButton("Export .style")
        btn_export_style.clicked.connect(self.run_export_style)
        
        l_info.addWidget(self.info_src)
        l_info.addWidget(btn_info)
        l_info.addWidget(btn_export_style) # Add to layout
        grp_info.setLayout(l_info)
        layout.addWidget(grp_info)
        # --------------------------------

        # --- Existing Query Feature ---
        grp_query = QGroupBox("Query (Test Dictionary)")
        form = QFormLayout()
        self.query_key = QLineEdit()
        self.query_file = self.create_file_selector("Target MDX", "MDX (*.mdx)")
        btn_query = QPushButton("Search Key")
        def execute_query():
            word = self.query_key.text().strip()
            dict_file = self.query_file.text().strip()
            if not word or not dict_file:
                return QMessageBox.warning(self, "Missing Info", "Please provide both a search word and a dictionary file.")
            self.run_shell_cmd([self.mdict_path, "-q", word, dict_file])

        btn_query.clicked.connect(execute_query)
        form.addRow("Search Word:", self.query_key)
        form.addRow("Dictionary:", self.query_file)
        form.addRow("", btn_query)
        grp_query.setLayout(form)
        layout.addWidget(grp_query)
        # ------------------------------

        layout.addStretch()
        tab.setLayout(layout)
        self.tabs.addTab(tab, "Tools")

    # --- UI Helpers ---
    def create_file_selector(self, placeholder, filter_str):
        container = QWidget()
        layout = QHBoxLayout(container)
        layout.setContentsMargins(0,0,0,0)
        line = QLineEdit()
        line.setPlaceholderText(placeholder)
        btn = QPushButton("Browse")
        btn.clicked.connect(lambda: self.browse_file(line, filter_str))
        layout.addWidget(line)
        layout.addWidget(btn)
        container.text = line.text
        container.setText = line.setText
        return container

    def create_dir_selector(self, placeholder):
        container = QWidget()
        layout = QHBoxLayout(container)
        layout.setContentsMargins(0,0,0,0)
        line = QLineEdit()
        line.setPlaceholderText(placeholder)
        btn = QPushButton("Folder")
        btn.clicked.connect(lambda: self.browse_dir(line))
        layout.addWidget(line)
        layout.addWidget(btn)
        
        # Make sure 'text' is entirely lowercase here!
        container.text = line.text
        container.setText = line.setText
        
        return container

    def browse_file(self, line_edit, filter_str):
        f, _ = QFileDialog.getOpenFileName(self, "Select File", "", filter_str)
        if f: line_edit.setText(f)

    def browse_dir(self, line_edit):
        d = QFileDialog.getExistingDirectory(self, "Select Directory")
        if d: line_edit.setText(d)

    # --- Shell Execution ---
    def run_shell_cmd(self, cmd):
        if not cmd: return
        self.progress.setRange(0, 0) 
        
        # Strip "mdict" from the front so we only pass the arguments to the worker
        args = cmd[1:] if cmd[0] in ("mdict", self.mdict_path) else cmd
        
        worker = MdictCliWorker(args)
        worker.log_msg.connect(self.log_output.append)
        worker.finished.connect(self.on_success)
        worker.error.connect(self.on_error)
        
        self.active_workers.append(worker)
        
        def cleanup_shell_worker():
            if worker in self.active_workers:
                self.active_workers.remove(worker)
            self.unlock_ui()

        worker.finished.connect(cleanup_shell_worker)
        if hasattr(worker, 'error'):
            worker.error.connect(cleanup_shell_worker)
            
        self.lock_ui()
        worker.start()

    def on_success(self, log):
        self.progress.setRange(0, 100)
        self.progress.setValue(100)
        self.log_output.append(log)
        self.log_output.append("--- SUCCESS ---")

    def on_error(self, err):
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.log_output.append(f"ERROR: {err}")
        QMessageBox.critical(self, "Error", err)

    # --- Actions ---
    def preview_description(self):
        path = self.meta_desc.text().strip()
        try:
            if path and not Path(path).is_file():
                raise ValueError("Choose an existing description file.")
            source = self.pack_encoding.currentText()
            if self.store_guide.isChecked():
                if not path:
                    raise ValueError("Choose the full Description File.")
                text = guide_summary(self.guide_name.text().strip())
            else:
                text = read_pack_description(path, source, self.desc_encoding.currentText()) if path else ""
            options = dict(title=self.meta_title.text().strip(), description=text,
                           encoding="utf-8" if source in ("utf-16le", "gb18030") else source, is_mdd=False)
            header = preview_header(options)
            preview = ("+1 guide entry. MDD skips description." if self.store_guide.isChecked()
                       else " ".join(text.split())[:65])
            self.desc_preview.setText(f"MDX {len(header):,} / {MAX_PACK_HEADER_BYTES:,} bytes  {preview}")
        except Exception as error:
            self.desc_preview.setText(str(error)[:180])

    def run_pack_mdx(self):
        # 1. Validate Input Source
        src = self.txt_source.text().strip()
        if not src: 
            return QMessageBox.warning(self, "Missing", "Source TXT required")
            
        # 2. Validate Output Destination
        raw_dst = self.pack_out_path.text().strip()
        
        if not raw_dst:
            dst = os.path.splitext(src)[0] + ".mdx"
        elif os.path.isdir(raw_dst):
            base_name = os.path.splitext(os.path.basename(src))[0]
            dst = os.path.join(raw_dst, base_name + ".mdx")
        elif not os.path.isabs(raw_dst):
            dst = os.path.join(os.path.dirname(src), raw_dst)
        else:
            dst = raw_dst
            
        if not dst.lower().endswith(".mdx"):
            dst += ".mdx"
            
        self.start_pack_worker(src, dst, is_mdd=False)

    def start_pack_worker(self, src, dst, is_mdd):
        sort_style = "mdxbuilder" if self.sort_style_group.checkedId() == 1 else "mdict-utils"
        encoding = self.pack_encoding.currentText()
        worker = PythonPackWorker(
            input_path=src,
            output_path=dst,
            sort_style=sort_style,
            is_mdd=is_mdd,
            encoding=encoding,
            title=self.meta_title.text().strip(),
            description_path="" if is_mdd and self.store_guide.isChecked() else self.meta_desc.text().strip(),
            guide_key=self.guide_name.text() if self.store_guide.isChecked() and not is_mdd else None,
            description_encoding=self.desc_encoding.currentText(),
        )
        worker.log_msg.connect(self.log_output.append)
        worker.succeeded.connect(self.on_pack_success)
        worker.error.connect(self.on_pack_error)

        def cleanup():
            if worker in self.active_workers:
                self.active_workers.remove(worker)
            self.unlock_ui()

        worker.finished.connect(cleanup)
        self.progress.setRange(0, 0)
        self.active_workers.append(worker)
        self.lock_ui()
        worker.start()

    def on_pack_success(self, message):
        # Reset the range to normal and fill the bar to 100%
        if hasattr(self, 'progress'):
            self.progress.setRange(0, 100)
            self.progress.setValue(100)
            
        self.log_output.append(escape(message))
        QMessageBox.information(self, "Success", message)

    def on_pack_error(self, err_msg):
        # Reset the range to normal and empty the bar to 0%
        if hasattr(self, 'progress'):
            self.progress.setRange(0, 100)
            self.progress.setValue(0)
            
        self.log_output.append(f"<p>ERROR: {escape(err_msg)}</p>")
        QMessageBox.critical(self, "Pack Failed", err_msg)

    def run_pack_mdd(self):
        src = self.mdd_source_dir.text().strip()
        if not src:
            return QMessageBox.warning(self, "Missing", "Resource Dir required")

        # --- FIX: Read the Output field exactly like MDX does ---
        raw_dst = self.pack_out_path.text().strip()
        
        if not raw_dst:
            # Default to folder name if output box is empty
            dst = src.rstrip("/\\") + ".mdd"
        elif os.path.isdir(raw_dst):
            # If they just gave a folder, put the file inside it
            base_name = os.path.basename(src.rstrip("/\\"))
            dst = os.path.join(raw_dst, base_name + ".mdd")
        elif not os.path.isabs(raw_dst):
            # Handle relative filenames
            dst = os.path.join(os.path.dirname(src.rstrip("/\\")), raw_dst)
        else:
            # Absolute path (what you typed: CC-CEDICT 092026)
            dst = raw_dst
            
        # Ensure it ends with .mdd
        if not dst.lower().endswith(".mdd"):
            dst += ".mdd"
        self.start_pack_worker(src, dst, is_mdd=True)

    def run_unpack(self):
        src = self.unpack_src.text()
        if not src: return
        cmd = [self.mdict_path, "-x", src, "-d", src + "_unpacked"]
        
        enc = self.unpack_encoding.currentText()
        if enc != "Auto-Detect":
            cmd.extend(["--encoding", enc])
            
        self.run_shell_cmd(cmd)
    def run_export_style(self):
        src = self.info_src.text()
        if not src:
            return QMessageBox.warning(self, "Missing", "Please select an MDX file first.")
        
        self.progress.setRange(0, 0)
        self.log_output.append(f"Extracting style file from {src}...")
        
        try:
            # 1. Run the metadata command natively and hijack stdout in-memory
            captured_output = io.StringIO()
            old_stdout, old_argv = sys.stdout, sys.argv
            
            try:
                sys.stdout = captured_output
                sys.argv = ["mdict", "-m", src]
                mdict_run()
            except SystemExit:
                pass # Prevent mdict-utils from closing the app
            finally:
                sys.stdout = old_stdout
                sys.argv = old_argv

            output = captured_output.getvalue()
                        
                        # 2. Safely extract the block using string splitting
            if 'Stylesheet: "' in output:
                style_part = output.split('Stylesheet: "', 1)[1]
                
                # Find the closing quotation mark at the very end of the block
                if '"' in style_part:
                    raw_escaped_string = '"' + style_part.rsplit('"', 1)[0] + '"'
                else:
                    raw_escaped_string = '"' + style_part + '"'
                
                import ast
                try:
                    # Converts python-escaped \n back into real newlines
                    style_content = ast.literal_eval(raw_escaped_string)
                except Exception:
                    # Fallback in case ast eval fails
                    style_content = raw_escaped_string.strip('"').replace('\\n', '\n').replace('\\t', '\t')
                
                # 3. Clean up the <StyleSheet> wrapper tags
                style_content = style_content.replace("<StyleSheet>\n", "")
                style_content = style_content.replace("</StyleSheet>\n", "")
                style_content = style_content.replace("<StyleSheet>", "")
                style_content = style_content.replace("</StyleSheet>", "")
                
                # Remove leading/trailing blank space, but keep internal blank lines intact
                style_content = style_content.strip()
                
                if not style_content:
                    self.log_output.append("The Stylesheet is empty. Nothing to export.")
                    self.progress.setRange(0, 100)
                    self.progress.setValue(100)
                    return
                    
                # 4. Save it as "_style.txt" next to the original MDX
                if src.lower().endswith(".mdx"):
                    out_path = src[:-4] + "_style.txt"
                else:
                    out_path = src + "_style.txt"
                    
                with open(out_path, "w", encoding="utf-8") as f:
                    f.write(style_content)
                    
                self.log_output.append(f"--- SUCCESS: Exported to {out_path} ---")
                QMessageBox.information(self, "Success", f"Style file successfully extracted to:\n{out_path}")
                self.progress.setRange(0, 100)
                self.progress.setValue(100)
                
            else:
                self.log_output.append("No Stylesheet was found inside this MDX file.")
                QMessageBox.information(self, "Not Found", "This dictionary does not contain an embedded .style file.")
                self.progress.setRange(0, 100)
                self.progress.setValue(100)
                
        except Exception as e:
            self.log_output.append(f"Error extracting style: {e}")
            self.progress.setRange(0, 100)
            self.progress.setValue(0)
            
if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    window = MdictStudio()
    window.show()
    sys.exit(app.exec())
