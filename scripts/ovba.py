#!/usr/bin/env python3
"""Build a vbaProject.bin (OLE Compound File + MS-OVBA streams) from VBA sources,
without Excel. Compression uses raw chunks for full 4096-byte blocks and
literal-only token chunks for the tail (both legal per MS-OVBA 2.4.1)."""
import struct
from math import ceil

FREESECT = 0xFFFFFFFF
ENDOFCHAIN = 0xFFFFFFFE
FATSECT = 0xFFFFFFFD
NOSTREAM = 0xFFFFFFFF
CP = "cp1252"

# ---------------- MS-OVBA compression -----------------------------------------


def compress_container(data: bytes) -> bytes:
    # pad tail so the final chunk fits literal-only encoding (n + ceil(n/8) <= 4096)
    data = bytearray(data)
    while (len(data) % 4096) > 3640:
        data += b" "
    out = bytearray(b"\x01")
    for off in range(0, len(data), 4096):
        chunk = bytes(data[off : off + 4096])
        if len(chunk) == 4096:
            out += struct.pack("<H", 4095 | 0x3000)  # raw chunk, flag=0
            out += chunk
        else:
            comp = bytearray()
            for i in range(0, len(chunk), 8):
                comp += b"\x00" + chunk[i : i + 8]  # flag byte: 8 literals
            total = 2 + len(comp)
            assert total <= 4098
            out += struct.pack("<H", (total - 3) | 0x3000 | 0x8000)
            out += comp
    return bytes(out)


def decompress_container(data: bytes) -> bytes:
    assert data[0] == 0x01
    pos, out = 1, bytearray()
    while pos < len(data):
        hdr = struct.unpack_from("<H", data, pos)[0]
        pos += 2
        size = (hdr & 0x0FFF) + 3
        compressed = bool(hdr & 0x8000)
        end = pos + size - 2
        if not compressed:
            out += data[pos : pos + 4096]
            pos += 4096
            continue
        chunk_start = len(out)
        while pos < end:
            flags = data[pos]
            pos += 1
            for bit in range(8):
                if pos >= end:
                    break
                if not (flags >> bit) & 1:
                    out.append(data[pos])
                    pos += 1
                else:
                    tok = struct.unpack_from("<H", data, pos)[0]
                    pos += 2
                    diff = len(out) - chunk_start
                    bits = 4
                    while (1 << bits) < diff:
                        bits += 1
                    lenbits = 16 - bits
                    length = (tok & ((1 << lenbits) - 1)) + 3
                    offset = (tok >> lenbits) + 1
                    for _ in range(length):
                        out.append(out[-offset])
    return bytes(out)


# ---------------- dir stream ----------------------------------------------------


def _rec(rid: int, payload: bytes) -> bytes:
    return struct.pack("<HI", rid, len(payload)) + payload


def build_dir_stream(doc_modules, std_modules) -> bytes:
    d = bytearray()
    d += _rec(0x0001, struct.pack("<I", 3))  # SysKind Win64
    d += _rec(0x0002, struct.pack("<I", 0x409))  # LCID
    d += _rec(0x0014, struct.pack("<I", 0x409))  # LCIDInvoke
    d += _rec(0x0003, struct.pack("<H", 1252))  # CodePage
    d += _rec(0x0004, b"VBAProject")  # Name
    d += _rec(0x0005, b"") + _rec(0x0040, b"")  # DocString
    d += _rec(0x0006, b"") + _rec(0x003D, b"")  # HelpFilePath
    d += _rec(0x0007, struct.pack("<I", 0))  # HelpContext
    d += _rec(0x0008, struct.pack("<I", 0))  # LibFlags
    d += struct.pack("<HIIH", 0x0009, 4, 0x000000A5, 0x0010)  # Version
    d += _rec(0x000C, b"") + _rec(0x003C, b"")  # Constants
    refs = [
        ("stdole", "*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation"),
        ("Office", "*\\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#C:\\Program Files\\Microsoft Office\\Root\\Office16\\MSO.DLL#Microsoft Office 16.0 Object Library"),
    ]
    for name, libid in refs:
        d += _rec(0x0016, name.encode(CP)) + _rec(0x003E, name.encode("utf-16-le"))
        lb = libid.encode(CP)
        payload = struct.pack("<I", len(lb)) + lb + b"\x00\x00\x00\x00\x00\x00"
        d += _rec(0x000D, payload)
    mods = doc_modules + std_modules
    d += _rec(0x000F, struct.pack("<H", len(mods)))  # module count
    d += _rec(0x0013, struct.pack("<H", 0xFFFF))  # cookie
    for name, _src, is_doc in mods:
        nb, nu = name.encode(CP), name.encode("utf-16-le")
        d += _rec(0x0019, nb) + _rec(0x0047, nu)
        d += _rec(0x001A, nb) + _rec(0x0032, nu)
        d += _rec(0x001C, b"") + _rec(0x0048, b"")
        d += _rec(0x0031, struct.pack("<I", 0))  # offset of source in stream
        d += _rec(0x001E, struct.pack("<I", 0))  # help context
        d += _rec(0x002C, struct.pack("<H", 0xFFFF))  # cookie
        d += _rec(0x0022 if is_doc else 0x0021, b"")  # type
        d += _rec(0x002B, b"")  # module terminator
    d += _rec(0x0010, b"")  # dir terminator
    return bytes(d)


def build_project_stream(doc_modules, std_modules) -> bytes:
    lines = ['ID="{C9F5B3A0-4A2B-4E9F-9C1D-8E2F5A7B6C3D}"']
    for name, _src, _ in doc_modules:
        lines.append(f"Document={name}/&H00000000")
    for name, _src, _ in std_modules:
        lines.append(f"Module={name}")
    lines += [
        'Name="VBAProject"',
        'HelpContextID="0"',
        'VersionCompatible32="393222000"',
        "",
        "[Host Extender Info]",
        "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000",
        "",
    ]
    return "\r\n".join(lines).encode(CP)


def build_projectwm(modules) -> bytes:
    out = bytearray()
    for name, _src, _ in modules:
        out += name.encode(CP) + b"\x00" + name.encode("utf-16-le") + b"\x00\x00"
    out += b"\x00\x00"
    return bytes(out)


# ---------------- CFB writer ----------------------------------------------------


def write_cfb(tree) -> bytes:
    """tree: dict name -> bytes (stream) or dict (storage)."""
    entries = []

    def add(name, etype, data=None):
        entries.append(
            {"name": name, "type": etype, "data": data, "left": NOSTREAM,
             "right": NOSTREAM, "child": NOSTREAM, "start": 0, "size": 0}
        )
        return len(entries) - 1

    def add_children(parent_id, d):
        ids = []
        for name, val in d.items():
            if isinstance(val, dict):
                cid = add(name, 1)
                add_children(cid, val)
            else:
                cid = add(name, 2, val)
            ids.append(cid)
        ids.sort(key=lambda c: (len(entries[c]["name"]), entries[c]["name"].upper()))

        def bst(lo, hi):
            if lo > hi:
                return NOSTREAM
            mid = (lo + hi) // 2
            cid = ids[mid]
            entries[cid]["left"] = bst(lo, mid - 1)
            entries[cid]["right"] = bst(mid + 1, hi)
            return cid

        entries[parent_id]["child"] = bst(0, len(ids) - 1)

    root = add("Root Entry", 5)
    add_children(root, tree)

    # ministream (all our streams are < 4096 bytes)
    mini = bytearray()
    minifat = []
    for e in entries:
        if e["type"] != 2:
            continue
        data = e["data"]
        assert len(data) < 4096, f"stream {e['name']} needs regular sectors"
        n = max(1, ceil(len(data) / 64))
        e["start"] = len(mini) // 64
        e["size"] = len(data)
        mini += data + b"\x00" * (n * 64 - len(data))
        minifat += list(range(e["start"] + 1, e["start"] + n)) + [ENDOFCHAIN]
    entries[root]["size"] = len(mini)

    dir_bytes = bytearray()
    for e in entries:
        nm = e["name"].encode("utf-16-le") + b"\x00\x00"
        dir_bytes += struct.pack(
            "<64sHBBIII16sIQQIQ",
            nm.ljust(64, b"\x00"), len(nm), e["type"], 1,
            e["left"], e["right"], e["child"], b"\x00" * 16,
            0, 0, 0, e["start"], e["size"],
        )
    while len(dir_bytes) % 512:
        dir_bytes += struct.pack(
            "<64sHBBIII16sIQQIQ", b"\x00" * 64, 0, 0, 0,
            NOSTREAM, NOSTREAM, NOSTREAM, b"\x00" * 16, 0, 0, 0, 0, 0,
        )
    D = len(dir_bytes) // 512

    minifat_bytes = b"".join(struct.pack("<I", v) for v in minifat)
    minifat_bytes += struct.pack("<I", FREESECT) * ((-len(minifat_bytes) // 4) % 128)
    M = len(minifat_bytes) // 512 if minifat_bytes else 0
    mini += b"\x00" * ((-len(mini)) % 512)
    S = len(mini) // 512

    F = 1
    while True:
        total = F + D + M + S
        needed = ceil(total / 128)
        if needed == F:
            break
        F = needed
    total = F + D + M + S

    fat = [FATSECT] * F
    dir_first = F
    fat += [dir_first + i + 1 for i in range(D - 1)] + [ENDOFCHAIN]
    mf_first = F + D
    if M:
        fat += [mf_first + i + 1 for i in range(M - 1)] + [ENDOFCHAIN]
    ms_first = F + D + M
    if S:
        fat += [ms_first + i + 1 for i in range(S - 1)] + [ENDOFCHAIN]
    fat += [FREESECT] * (F * 128 - len(fat))
    entries[root]["start"] = ms_first if S else ENDOFCHAIN

    # re-serialize directory with final root start sector
    dir_bytes = bytearray()
    for e in entries:
        nm = e["name"].encode("utf-16-le") + b"\x00\x00"
        dir_bytes += struct.pack(
            "<64sHBBIII16sIQQIQ",
            nm.ljust(64, b"\x00"), len(nm), e["type"], 1,
            e["left"], e["right"], e["child"], b"\x00" * 16,
            0, 0, 0, e["start"], e["size"],
        )
    while len(dir_bytes) % 512:
        dir_bytes += struct.pack(
            "<64sHBBIII16sIQQIQ", b"\x00" * 64, 0, 0, 0,
            NOSTREAM, NOSTREAM, NOSTREAM, b"\x00" * 16, 0, 0, 0, 0, 0,
        )

    difat = [i for i in range(F)] + [FREESECT] * (109 - F)
    header = struct.pack(
        "<8s16sHHHHH6sIIIIIIIII109I",
        b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1", b"\x00" * 16,
        0x003E, 0x0003, 0xFFFE, 0x0009, 0x0006, b"\x00" * 6,
        0, F, dir_first, 0, 4096,
        mf_first if M else ENDOFCHAIN, M,
        ENDOFCHAIN, 0, *difat,
    )
    assert len(header) == 512
    fat_bytes = b"".join(struct.pack("<I", v) for v in fat)
    body = fat_bytes + bytes(dir_bytes) + minifat_bytes + bytes(mini)
    assert len(body) == total * 512
    return header + body


# ---------------- assembly ------------------------------------------------------


def build_vba_project(doc_modules, std_modules) -> bytes:
    """modules: list of (name, source_str, is_document)."""
    mods = doc_modules + std_modules
    vba_storage = {"dir": compress_container(build_dir_stream(doc_modules, std_modules)),
                   "_VBA_PROJECT": b"\xcc\x61\xff\xff\x00\x00\x00"}
    for name, src, _ in mods:
        vba_storage[name] = compress_container(src.replace("\n", "\r\n").encode(CP))
    tree = {
        "VBA": vba_storage,
        "PROJECT": build_project_stream(doc_modules, std_modules),
        "PROJECTwm": build_projectwm(mods),
    }
    return write_cfb(tree)


if __name__ == "__main__":
    # self-test: round-trip compression + olefile parse + olevba extraction
    doc = [("ThisWorkbook", "Attribute VB_Name = \"ThisWorkbook\"\nOption Explicit\n", True)]
    std = [("Modulo1", "Attribute VB_Name = \"Modulo1\"\nSub X()\nEnd Sub\n", False)]
    for n, s, _ in doc + std:
        rt = decompress_container(compress_container(s.replace("\n", "\r\n").encode(CP)))
        assert rt.decode(CP).rstrip(" ") == s.replace("\n", "\r\n"), f"roundtrip fail {n}"
    big = "x" * 10000  # force raw chunks + literal tail
    assert decompress_container(compress_container(big.encode())).rstrip(b" ") == big.encode()
    blob = build_vba_project(doc, std)
    import olefile

    ole = olefile.OleFileIO(bytes(blob))
    print("streams:", ole.listdir())
    src = decompress_container(ole.openstream(["VBA", "Modulo1"]).read())
    assert b"Sub X()" in src
    from oletools.olevba import VBA_Parser

    vp = VBA_Parser("test.bin", data=bytes(blob))
    macros = list(vp.extract_macros())
    print(f"olevba extracted {len(macros)} modules:")
    for _, _, name, code in macros:
        print(" -", name, "|", code.strip().splitlines()[:1])
    assert vp.detect_vba_macros()
    print("SELF-TEST OK")
