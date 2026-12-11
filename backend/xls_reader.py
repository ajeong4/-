"""Small binary XLS (OLE/BIFF8) table reader using ONLY Python's standard library.

This is a local project module, not an installed package. It reads cell values
from normal Excel 97-2003 workbooks, including the supplied university file.
It does not run macros, calculate formulas, or interpret visual formatting.
"""
import os  # Folder traversal in resolve_excel_sources().
import struct  # Decode little-endian integers and floating-point binary records.
from pathlib import Path  # Accept Windows paths and Unicode filenames.

OLE_SIGNATURE = bytes.fromhex("d0cf11e0a1b11ae1")
FREE = 0xFFFFFFFF  # Unused allocation entry.
END = 0xFFFFFFFE  # End of an allocation chain.
MAX_XLS_BYTES = 64 * 1024 * 1024  # Bound memory use before reading a workbook.
MAX_XLS_CELLS = 1_000_000  # This reader is for course lists, not huge spreadsheets.


def resolve_excel_sources(inputs):
    """Expand a file, folder, or list of them into unique, ordered XLS/XLSX paths.

    Both binary XLS and XML XLSX files are supported by the backend dispatcher.
    Folder traversal is deterministic; Excel lock files and Python environments
    are not course sources. Repeating a path does not import the same file twice.
    Only combine exports from the SAME academic term: lecture IDs repeat by term.
    """
    items = [inputs] if isinstance(inputs, (str, Path)) else list(inputs)
    sources, seen = [], set()  # Preserve explicit input order; deduplicate paths.
    ignored = {".venv", "venv", "__pycache__", ".git", "node_modules"}
    for item in items:
        path = Path(item).resolve()  # Normalize relative/absolute references once.
        if not path.exists():
            raise FileNotFoundError(f"Excel input does not exist: {path}")
        if path.is_dir():
            found = []
            # walk() permits pruning, unlike rglob() over a large copied venv.
            def raise_walk_error(error):
                """Abort discovery rather than publish an incomplete catalog."""
                raise error

            for folder, directories, names in os.walk(path, onerror=raise_walk_error, followlinks=False):
                directories[:] = sorted(d for d in directories if d not in ignored)
                found.extend(Path(folder) / name for name in names
                             if Path(name).suffix.lower() in {".xls", ".xlsx"}
                             and not name.startswith("~$"))
            candidates = sorted(found, key=lambda p: str(p).casefold())
        else:
            if path.suffix.lower() not in {".xls", ".xlsx"} or path.name.startswith("~$"):
                raise ValueError(f"Expected an XLS/XLSX workbook, not: {path}")
            candidates = [path]
        for candidate in candidates:
            candidate = candidate.resolve()
            if candidate not in seen:
                seen.add(candidate)
                sources.append(candidate)
    if not sources:
        raise ValueError("No XLS/XLSX lecture workbooks were found")
    return sources


def _u16(data, offset=0):
    """Read a two-byte unsigned integer from a binary structure."""
    return struct.unpack_from("<H", data, offset)[0]


def _u32(data, offset=0):
    """Read a four-byte unsigned integer from a binary structure."""
    return struct.unpack_from("<I", data, offset)[0]


def _workbook_stream(path) -> bytes:
    """Unpack the Workbook stream from the OLE compound-file container.

    OLE divides a file into sectors connected through allocation tables. Small
    streams use a separate mini-sector table; both storage methods are handled.
    No file contents are executed or extracted to the filesystem.
    """
    source = Path(path)
    if source.stat().st_size > MAX_XLS_BYTES:
        raise ValueError("XLS file exceeds MAX_XLS_BYTES")
    data = source.read_bytes()
    if len(data) < 512 or data[:8] != OLE_SIGNATURE:
        raise ValueError("Not a binary OLE XLS file")
    version, shift, mini_shift = _u16(data, 26), _u16(data, 30), _u16(data, 32)
    if _u16(data, 28) != 0xFFFE or (version, shift) not in {(3, 9), (4, 12)} or mini_shift != 6:
        raise ValueError("Unsupported OLE sector layout")
    sector_size, mini_size = 1 << shift, 1 << mini_shift
    sector_count = len(data) // sector_size - 1

    def sector(number):
        """Return a validated regular sector, excluding the OLE header sector."""
        if not 0 <= number < sector_count:
            raise ValueError("Invalid OLE sector number")
        start = (number + 1) * sector_size
        return data[start:start + sector_size]

    def words(block):
        """Decode a sector containing four-byte allocation entries."""
        return list(struct.unpack(f"<{len(block) // 4}I", block))

    # The first FAT-sector addresses are in the header; overflow uses DIFAT sectors.
    fat_sectors = [value for value in words(data[76:512]) if value != FREE]
    next_difat, difat_count = _u32(data, 68), _u32(data, 72)
    seen_difat = set()
    if difat_count > sector_count:
        raise ValueError("Invalid OLE DIFAT count")
    for _ in range(difat_count):
        if next_difat in seen_difat:
            raise ValueError("Cycle in OLE DIFAT chain")
        seen_difat.add(next_difat)
        entries = words(sector(next_difat))
        fat_sectors.extend(value for value in entries[:-1] if value != FREE)
        next_difat = entries[-1]
    fat_count = _u32(data, 44)
    if fat_count > sector_count or len(fat_sectors) != fat_count or len(set(fat_sectors)) != fat_count:
        raise ValueError("Invalid OLE FAT-sector list")
    fat = [entry for number in fat_sectors for entry in words(sector(number))]

    def chain(start, table, get_sector):
        """Follow allocation entries, detecting cycles and invalid indexes."""
        pieces, visited, current = [], set(), start
        while current != END:
            if current in visited or not 0 <= current < len(table):
                raise ValueError("Invalid/cyclic OLE allocation chain")
            visited.add(current)
            pieces.append(get_sector(current))
            current = table[current]
        return b"".join(pieces)

    directory = chain(_u32(data, 48), fat, sector)
    streams, root = [], None
    for offset in range(0, len(directory), 128):
        entry = directory[offset:offset + 128]
        if len(entry) != 128 or entry[66] == 0:
            continue
        name_size = _u16(entry, 64)
        if name_size < 2 or name_size > 64 or name_size % 2:
            raise ValueError("Invalid OLE directory name")
        name = entry[:name_size - 2].decode("utf-16-le")
        size = struct.unpack_from("<Q", entry, 120)[0] if version == 4 else _u32(entry, 120)
        item = (name, _u32(entry, 116), size)
        if entry[66] == 5:
            root = item
        elif entry[66] == 2 and name in {"Workbook", "Book"}:
            streams.append(item)
    if len(streams) != 1 or root is None:
        raise ValueError("Missing/ambiguous Excel Workbook stream in XLS")
    _, start, size = streams[0]
    if not 0 < size <= MAX_XLS_BYTES:
        raise ValueError("Invalid XLS Workbook stream size")
    cutoff = _u32(data, 56)
    if cutoff != 4096:
        raise ValueError("Unsupported OLE mini-stream cutoff")
    if size >= cutoff:
        stream = chain(start, fat, sector)
    else:
        root_data = chain(root[1], fat, sector)[:root[2]]
        mini_count = _u32(data, 64)
        if mini_count > sector_count:
            raise ValueError("Invalid OLE mini-FAT count")
        mini_bytes = chain(_u32(data, 60), fat, sector)
        if len(mini_bytes) != mini_count * sector_size:
            raise ValueError("Invalid OLE mini-FAT size")
        mini_fat = words(mini_bytes)

        def mini_sector(number):
            """Read one mini-sector inside the root storage stream."""
            begin = number * mini_size
            if begin + mini_size > len(root_data):
                raise ValueError("Invalid OLE mini-sector")
            return root_data[begin:begin + mini_size]

        stream = chain(start, mini_fat, mini_sector)
    if len(stream) < size:
        raise ValueError("Truncated XLS Workbook stream")
    return stream[:size]


def _records(data, start=0):
    """Yield BIFF record IDs/payloads with their original byte offsets."""
    position = start
    while position + 4 <= len(data):
        kind, length = struct.unpack_from("<HH", data, position)
        end = position + 4 + length
        if end > len(data):
            raise ValueError("Truncated XLS BIFF record")
        yield position, kind, data[position + 4:end]
        position = end


class _Segments:
    """Read SST text across BIFF CONTINUE records without losing Unicode state."""
    def __init__(self, chunks):
        self.chunks, self.index, self.position = chunks, 0, 0

    def _next(self):
        """Move to the next CONTINUE payload; exhaustion means corrupt input."""
        self.index += 1
        self.position = 0
        if self.index >= len(self.chunks):
            raise ValueError("Truncated XLS shared-string table")

    def read(self, count):
        """Read non-character bytes; crossing a record adds no encoding flag."""
        result = bytearray()
        while count:
            available = len(self.chunks[self.index]) - self.position
            if not available:
                self._next()
                continue
            take = min(count, available)
            result.extend(self.chunks[self.index][self.position:self.position + take])
            self.position += take
            count -= take
        return bytes(result)

    def text(self, count, wide):
        """Read characters; CONTINUE can change between 8-bit and UTF-16 text."""
        utf16 = bytearray()
        while count:
            if self.position == len(self.chunks[self.index]):
                self._next()
                flags = self.read(1)[0]  # Encoding flag occurs ONLY during character data.
                if flags not in (0, 1):
                    raise ValueError("Invalid XLS CONTINUE text encoding")
                wide = bool(flags)
            width = 2 if wide else 1
            available = (len(self.chunks[self.index]) - self.position) // width
            if not available:
                raise ValueError("Split Unicode code unit in XLS string")
            take = min(count, available)
            content = self.read(take * width)
            utf16.extend(content if wide else content.decode("latin-1").encode("utf-16-le"))
            count -= take
        return utf16.decode("utf-16-le")  # Decode after joining surrogate pairs.

    def string(self):
        """Read BIFF8 Unicode text plus optional rich-text/phonetic metadata."""
        count = _u16(self.read(2))
        flags = self.read(1)[0]
        if flags & ~0x0D:
            raise ValueError("Invalid BIFF8 string flags")
        rich_runs = _u16(self.read(2)) if flags & 8 else 0
        extension = _u32(self.read(4)) if flags & 4 else 0
        result = self.text(count, bool(flags & 1))
        self.read(rich_runs * 4 + extension)  # Formatting is not part of the course name.
        return result


def _rk(raw):
    """Decode BIFF's compact RK numeric representation, including /100 values."""
    if raw & 2:
        result = float(struct.unpack("<i", struct.pack("<I", raw))[0] >> 2)
    else:
        result = struct.unpack("<d", struct.pack("<II", 0, raw & ~3))[0]
    return result / 100 if raw & 1 else result


def read_xls_rows(path, *, sheet=None):
    """Return (1-based row, {0-based column: value}, error_cells) for BIFF8 XLS.

    Reads the stored data, not Excel's formatted display. Dates remain serial
    numbers. Formula caches are read, never recalculated. Unsupported workbook
    versions/encryption fail explicitly rather than being guessed or converted.
    """
    try:
        return _read_xls_rows(path, sheet=sheet)
    except (struct.error, IndexError, UnicodeError, OverflowError) as error:
        raise ValueError(f"Malformed/unsupported binary XLS: {error}") from error


def _read_xls_rows(path, *, sheet=None):
    """Read workbook-global metadata first, then decode the requested worksheet."""
    data = _workbook_stream(path)
    if data[:2] != b"\x09\x08" or len(data) < 8 or _u16(data, 4) != 0x0600:
        raise ValueError("Only Excel 97-2003 BIFF8 binary XLS is supported")
    sheets, strings, sst_chunks = {}, [], None
    for _, kind, payload in _records(data):
        if kind == 0x002F:  # FILEPASS is Excel workbook encryption.
            raise ValueError("Password-encrypted XLS must be decrypted in Excel first")
        if kind == 0x00FC:
            sst_chunks = [payload]
            continue
        if kind == 0x003C and sst_chunks is not None:
            sst_chunks.append(payload)
            continue
        if sst_chunks is not None:
            reader = _Segments(sst_chunks)
            header = reader.read(8)
            unique = _u32(header, 4)
            if unique > MAX_XLS_CELLS:
                raise ValueError("XLS shared-string count exceeds resource guard")
            strings = [reader.string() for _ in range(unique)]
            sst_chunks = None
        if kind == 0x0085 and payload[5] == 0:  # BOUNDSHEET with worksheet type.
            length, wide = payload[6], payload[7] & 1
            name = payload[8:8 + length * (2 if wide else 1)].decode("utf-16-le" if wide else "latin-1")
            if name in sheets:
                raise ValueError("Duplicate XLS worksheet name")
            sheets[name] = _u32(payload)
        if kind == 0x000A:  # EOF of workbook-global records.
            break
    if not sheets or (sheet is not None and sheet not in sheets):
        raise ValueError(f"Unknown XLS sheet {sheet!r}; choose from {list(sheets)}")
    start = sheets[next(iter(sheets)) if sheet is None else sheet]
    if data[start:start + 2] != b"\x09\x08":
        raise ValueError("Invalid XLS worksheet offset")
    rows, errors, count, pending_string = {}, {}, 0, None

    def put(row, column, value, is_error=False):
        """Store a validated cell, retaining the coordinates for audit messages."""
        nonlocal count
        if not 0 <= row < 65536 or not 0 <= column < 256:
            raise ValueError("Invalid BIFF8 XLS cell coordinate")
        values = rows.setdefault(row + 1, {})
        if column in values:
            raise ValueError("Duplicate XLS cell coordinate")
        count += 1
        if count > MAX_XLS_CELLS:
            raise ValueError("XLS selected sheet exceeds MAX_XLS_CELLS")
        values[column] = value
        if is_error:
            errors.setdefault(row + 1, []).append(f"row {row + 1}, column {column + 1}")

    for _, kind, payload in _records(data, start):
        if pending_string is not None and kind != 0x0207:
            raise ValueError("Missing XLS cached formula string")
        if kind == 0x000A:
            break
        if kind == 0x0207:  # STRING immediately after a string-valued FORMULA.
            if pending_string is None:
                raise ValueError("Unexpected XLS formula STRING record")
            put(*pending_string, _Segments([payload]).string())
            pending_string = None
        elif kind in {0x00FD, 0x0203, 0x027E, 0x0205, 0x0204, 0x0006}:
            row, column = _u16(payload), _u16(payload, 2)
            if kind == 0x00FD:  # LABELSST: the cell references the shared-string table.
                index = _u32(payload, 6)
                if index >= len(strings):
                    raise ValueError("Invalid XLS shared-string index")
                put(row, column, strings[index])
            elif kind == 0x0203:
                put(row, column, struct.unpack_from("<d", payload, 6)[0])
            elif kind == 0x027E:
                put(row, column, _rk(_u32(payload, 6)))
            elif kind == 0x0205:
                put(row, column, f"Excel error {payload[6]}" if payload[7] else bool(payload[6]), bool(payload[7]))
            elif kind == 0x0204:
                put(row, column, _Segments([payload[6:]]).string())
            else:  # FORMULA: numeric or a special Boolean/error/string/empty cache.
                result = payload[6:14]
                if len(result) != 8:
                    raise ValueError("Truncated XLS formula result")
                if result[6:] != b"\xff\xff":
                    put(row, column, struct.unpack("<d", result)[0])
                elif result[0] == 0:
                    pending_string = (row, column)
                elif result[0] == 1:
                    put(row, column, bool(result[2]))
                elif result[0] == 2:
                    put(row, column, f"Excel error {result[2]}", True)
                elif result[0] == 3:
                    put(row, column, "")
                else:
                    raise ValueError("Unknown XLS formula cache type")
        elif kind == 0x00BD:  # MULRK stores several adjacent compact numbers.
            row, first, last = _u16(payload), _u16(payload, 2), _u16(payload, len(payload) - 2)
            if len(payload) != 6 + (last - first + 1) * 6:
                raise ValueError("Invalid XLS MULRK length")
            for offset, column in enumerate(range(first, last + 1)):
                put(row, column, _rk(_u32(payload, 6 + offset * 6)))
        # BLANK/MULBLANK, styles, print settings, charts, and drawings carry no values.
    if pending_string is not None:
        raise ValueError("Unterminated XLS formula string")
    return [(number, values, errors.get(number, [])) for number, values in sorted(rows.items())]
