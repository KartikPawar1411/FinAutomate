"""Lint the exported VBA source against the code stored inside FinAutomate.xlsm.

Python 3, standard library only, so it runs on any OS without Excel. It reads the
workbook's xl/vbaProject.bin (an OLE compound file), lists the VBA modules from the
project's dir stream, decompresses each module's source (MS-OVBA 2.4.1) and checks:

  1. every module in the workbook has a file in vba_modules/ (.bas for standard
     modules, .cls for ThisWorkbook), and every .bas/.cls file is in the workbook;
  2. each exported file's code is identical to the code in the workbook, line by line
     (line endings, trailing blanks, Attribute lines and the VBA editor's re-casing
     of identifiers are ignored; string literals must match exactly);
  3. each exported file declares Option Explicit and its VB_Name matches its filename.

Worksheet code-behind modules that hold no code are allowed to have no file.
"""
from pathlib import Path
import re
import struct
import sys
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
ENDOFCHAIN = 0xFFFFFFFE


class CompoundFile:
    """Minimal reader for the OLE/CFB container used by vbaProject.bin."""

    def __init__(self, data):
        if data[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
            raise ValueError("vbaProject.bin is not an OLE compound file")
        self.data = data
        self.sector = 1 << struct.unpack_from("<H", data, 0x1E)[0]
        self.mini = 1 << struct.unpack_from("<H", data, 0x20)[0]
        dir_start, = struct.unpack_from("<I", data, 0x30)
        self.cutoff, minifat_start, _, difat_start, difat_count = struct.unpack_from("<IIIII", data, 0x38)
        fat_sectors = [s for s in struct.unpack_from("<109I", data, 0x4C) if s < ENDOFCHAIN]
        sid = difat_start
        for _ in range(difat_count):
            block = self._raw(sid)
            entries = struct.unpack(f"<{self.sector // 4}I", block)
            fat_sectors += [s for s in entries[:-1] if s < ENDOFCHAIN]
            sid = entries[-1]
        self.fat = []
        for s in fat_sectors:
            self.fat += struct.unpack(f"<{self.sector // 4}I", self._raw(s))
        raw_dir = self._chain(dir_start)
        self.entries = []
        for off in range(0, len(raw_dir), 128):
            e = raw_dir[off:off + 128]
            name_len, kind = struct.unpack_from("<HB", e, 64)
            left, right, child = struct.unpack_from("<III", e, 68)
            start, size = struct.unpack_from("<II", e, 116)
            self.entries.append(dict(name=e[:max(name_len - 2, 0)].decode("utf-16-le"), kind=kind,
                                     left=left, right=right, child=child, start=start, size=size))
        root = self.entries[0]
        self.ministream = self._chain(root["start"])[:root["size"]]
        self.minifat = []
        if minifat_start < ENDOFCHAIN:
            raw = self._chain(minifat_start)
            self.minifat = list(struct.unpack(f"<{len(raw) // 4}I", raw))
        self.paths = {}
        self._walk(root["child"], "")

    def _raw(self, sid):
        off = (sid + 1) * self.sector
        return self.data[off:off + self.sector]

    def _chain(self, sid):
        out = bytearray()
        seen = set()
        while sid < ENDOFCHAIN:
            if sid in seen:
                raise ValueError("Cyclic sector chain")
            seen.add(sid)
            out += self._raw(sid)
            sid = self.fat[sid]
        return bytes(out)

    def _walk(self, idx, prefix):
        stack = [idx]
        while stack:
            i = stack.pop()
            if i >= len(self.entries):
                continue
            e = self.entries[i]
            path = prefix + e["name"]
            self.paths[path.upper()] = e
            stack += [e["left"], e["right"]]
            if e["kind"] == 1:  # storage
                self._walk(e["child"], path + "/")

    def read(self, path):
        e = self.paths[path.upper()]
        if e["size"] < self.cutoff:
            out = bytearray()
            sid = e["start"]
            while sid < ENDOFCHAIN:
                out += self.ministream[sid * self.mini:(sid + 1) * self.mini]
                sid = self.minifat[sid]
            return bytes(out[:e["size"]])
        return self._chain(e["start"])[:e["size"]]


def decompress(buf):
    """MS-OVBA 2.4.1 CompressedContainer -> bytes."""
    if not buf or buf[0] != 1:
        raise ValueError("Bad VBA compression signature")
    out = bytearray()
    pos = 1
    while pos < len(buf):
        header, = struct.unpack_from("<H", buf, pos)
        size = (header & 0x0FFF) + 3
        compressed = header >> 15
        chunk = buf[pos + 2:pos + size]
        pos += size
        if not compressed:
            out += chunk[:4096]
            continue
        start = len(out)
        i = 0
        while i < len(chunk):
            flags = chunk[i]
            i += 1
            for bit in range(8):
                if i >= len(chunk):
                    break
                if not (flags >> bit) & 1:
                    out.append(chunk[i])
                    i += 1
                    continue
                token, = struct.unpack_from("<H", chunk, i)
                i += 2
                done = len(out) - start
                bits = max((done - 1).bit_length(), 4)
                length = (token & (0xFFFF >> bits)) + 3
                offset = (token >> (16 - bits)) + 1
                for _ in range(length):
                    out.append(out[-offset])
    return bytes(out)


def modules(cfb):
    """Return {name: (type, source_text)} from the VBA project's dir stream."""
    d = decompress(cfb.read("VBA/dir"))
    pos, codepage, found, current = 0, 1252, {}, None
    while pos + 6 <= len(d):
        rid, size = struct.unpack_from("<HI", d, pos)
        if rid == 0x0009:  # PROJECTVERSION: declared size 4, actual payload 6
            size = 6
        body = d[pos + 6:pos + 6 + size]
        pos += 6 + size
        if rid == 0x0003:
            codepage, = struct.unpack("<H", body)
        elif rid == 0x0019:
            current = dict(name=body.decode(f"cp{codepage}"), type="standard")
        elif rid == 0x001A and current is not None:
            current["stream"] = body.decode(f"cp{codepage}")
        elif rid == 0x0022 and current is not None:
            current["type"] = "document/class"
        elif rid == 0x0031 and current is not None:
            current["offset"], = struct.unpack("<I", body)
        elif rid == 0x002B and current is not None:  # module terminator
            raw = cfb.read("VBA/" + current["stream"])
            text = decompress(raw[current["offset"]:]).decode(f"cp{codepage}")
            found[current["name"]] = (current["type"], text)
            current = None
    return found


def code_lines(text):
    """Comparable code: drop VERSION/BEGIN header and Attribute lines, normalise endings."""
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    if lines and lines[0].startswith("VERSION "):
        end = lines.index("END")
        lines = lines[end + 1:]
    lines = [ln.rstrip() for ln in lines if not ln.startswith("Attribute VB_")]
    while lines and not lines[-1]:
        lines.pop()
    while lines and not lines[0]:
        lines.pop(0)
    return lines


def fold_case(line):
    """VBA identifiers are case-insensitive and the editor re-cases them (Value -> value)
    across a project, so compare code case-insensitively but keep string literals exact."""
    parts = line.split('"')
    return '"'.join(p if i % 2 else p.lower() for i, p in enumerate(parts))


def check(workbook=ROOT / "FinAutomate.xlsm", folder=ROOT / "vba_modules"):
    problems = []
    with ZipFile(workbook) as z:
        if "xl/vbaProject.bin" not in z.namelist():
            return ["Workbook has no embedded VBA project"], {}
        cfb = CompoundFile(z.read("xl/vbaProject.bin"))
    found = modules(cfb)
    files = {p.stem: p for p in folder.iterdir() if p.suffix in (".bas", ".cls")}
    for name, (kind, text) in sorted(found.items()):
        code = code_lines(text)
        if name not in files:
            if kind == "document/class" and not any(ln and ln != "Option Explicit" for ln in code):
                continue  # empty worksheet code-behind
            problems.append(f"{name}: in the workbook but no file in vba_modules/")
            continue
        path = files[name]
        want = ".bas" if kind == "standard" else ".cls"
        if path.suffix != want:
            problems.append(f"{path.name}: workbook module type is {kind}, expected {want}")
        source = path.read_text(encoding="cp1252")
        m = re.search(r'^Attribute VB_Name = "([^"]+)"', source, re.M)
        if not m or m.group(1) != name:
            problems.append(f"{path.name}: VB_Name does not match the filename")
        if "Option Explicit" not in source:
            problems.append(f"{path.name}: missing Option Explicit")
        exported = [fold_case(ln) for ln in code_lines(source)]
        code = [fold_case(ln) for ln in code]
        if exported != code:
            diff = next((i for i, (a, b) in enumerate(zip(exported, code)) if a != b), min(len(exported), len(code)))
            problems.append(f"{path.name}: differs from the workbook's code at line {diff + 1} "
                            f"({len(exported)} exported lines vs {len(code)} in workbook)")
    for name, path in sorted(files.items()):
        if name not in found:
            problems.append(f"{path.name}: in vba_modules/ but not in the workbook")
    return problems, found


if __name__ == "__main__":
    problems, found = check(*(Path(a) for a in sys.argv[1:3]))
    for p in problems:
        print("FAIL:", p)
    if problems:
        sys.exit(1)
    names = {p.stem for p in (ROOT / "vba_modules").iterdir() if p.suffix in (".bas", ".cls")}
    lines = sum(len(code_lines(t)) for n, (_, t) in found.items() if n in names)
    print(f"PASS: all {len(names)} exported VBA modules match the code inside the workbook "
          f"({lines:,} lines, Option Explicit in each); the other {len(found) - len(names)} "
          f"of {len(found)} project modules are empty worksheet modules.")
