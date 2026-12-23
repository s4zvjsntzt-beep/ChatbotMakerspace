"""Erzeugt eine vbaProject.bin aus VBA-Quelltext (MS-OVBA / MS-CFB), ohne Excel."""
import struct, math


# ---------- MS-OVBA 2.4.1: Kompression ----------
def compress(data: bytes) -> bytes:
    out = bytearray(b"\x01")
    for start in range(0, len(data), 4096):
        chunk = data[start:start + 4096]
        body, pos = bytearray(), 0
        while pos < len(chunk):
            flag, tokens = 0, bytearray()
            for bit in range(8):
                if pos >= len(chunk):
                    break
                bits = max(math.ceil(math.log2(pos)) if pos > 1 else 0, 4)
                maxlen = (0xFFFF >> bits) + 3
                best, off = 0, 0
                for cand in range(pos - 1, -1, -1):
                    n = 0
                    while pos + n < len(chunk) and n < maxlen and chunk[cand + n] == chunk[pos + n]:
                        n += 1
                    if n > best:
                        best, off = n, pos - cand
                if best >= 3:
                    tokens += struct.pack("<H", ((off - 1) << (16 - bits)) | (best - 3))
                    flag |= 1 << bit
                    pos += best
                else:
                    tokens.append(chunk[pos])
                    pos += 1
            body.append(flag)
            body += tokens
        if len(body) > 4096:
            raw = chunk.ljust(4096, b"\0")
            out += struct.pack("<H", 0x3000 | 4095) + raw
        else:
            out += struct.pack("<H", 0xB000 | (len(body) + 2 - 3)) + body
    return bytes(out)


# ---------- MS-OVBA 2.4.3: Verschleierung der Schutzfelder ----------
def encrypt(project_id: str, data: bytes, seed: int) -> str:
    key = sum(project_id.encode("ascii")) & 0xFF
    ver_enc, key_enc = seed ^ 2, seed ^ key
    out = [seed, ver_enc, key_enc]
    unenc1, enc1, enc2 = key, key_enc, ver_enc
    ignored = (seed & 6) // 2
    for b in bytes([7] * ignored) + struct.pack("<I", len(data)) + data:
        e = b ^ ((enc2 + unenc1) & 0xFF)
        out.append(e)
        enc2, enc1, unenc1 = enc1, e, b
    return "".join(f"{x:02X}" for x in out)


# ---------- MS-CFB: Verbunddatei (Version 3, 512-Byte-Sektoren) ----------
FREE, END, FATSECT, NOSTREAM = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF


def cfb(tree: dict) -> bytes:
    entries = []  # [name, typ, child, left, right, start, size, data]

    def add(name, node):
        idx = len(entries)
        typ = 5 if idx == 0 else (1 if isinstance(node, dict) else 2)
        entries.append([name, typ, NOSTREAM, NOSTREAM, NOSTREAM, 0, 0, None if isinstance(node, dict) else node])
        if isinstance(node, dict):
            ids = [add(n, node[n]) for n in sorted(node, key=lambda s: (len(s), s.upper()))]

            def balance(lst):
                if not lst:
                    return NOSTREAM
                m = len(lst) // 2
                entries[lst[m]][3], entries[lst[m]][4] = balance(lst[:m]), balance(lst[m + 1:])
                return lst[m]
            entries[idx][2] = balance(ids)
        return idx

    add("Root Entry", tree)
    sectors, fat, mini, minifat = [], [], bytearray(), []

    def put(data, kind=None):
        start = len(sectors)
        n = (len(data) + 511) // 512
        for i in range(n):
            sectors.append(data[i * 512:(i + 1) * 512].ljust(512, b"\0"))
            fat.append(start + i + 1 if i < n - 1 else END)
        return start if n else END

    for e in entries:
        if e[7] is None:
            continue
        e[6] = len(e[7])
        if e[6] >= 4096:
            e[5] = put(e[7])
        elif e[6] == 0:
            e[5] = END
        else:
            e[5] = len(minifat)
            n = (e[6] + 63) // 64
            minifat += [e[5] + i + 1 for i in range(n - 1)] + [END]
            mini += e[7].ljust(n * 64, b"\0")
    entries[0][6] = len(mini)
    entries[0][5] = put(bytes(mini)) if mini else END
    n_minifat = (len(minifat) + 127) // 128
    minifat += [FREE] * (n_minifat * 128 - len(minifat))
    minifat_start = put(struct.pack(f"<{len(minifat)}I", *minifat))
    dirdata = bytearray()
    for name, typ, child, left, right, start, size, _ in entries:
        nm = name.encode("utf-16-le") + b"\0\0"
        dirdata += nm.ljust(64, b"\0") + struct.pack("<HBBIII", len(nm), typ, 1, left, right, child)
        dirdata += b"\0" * 36 + struct.pack("<IQ", start if typ != 1 else 0, size)
    while len(dirdata) % 512:
        dirdata += b"\0" * 64 + struct.pack("<HBBIII", 0, 0, 0, NOSTREAM, NOSTREAM, NOSTREAM) + b"\0" * 48
    dir_start = put(bytes(dirdata))
    n_fat = 1
    while n_fat * 128 < len(fat) + n_fat:
        n_fat += 1
    fat_start = len(fat)
    fat += [FATSECT] * n_fat
    fat += [FREE] * (n_fat * 128 - len(fat))
    fatdata = struct.pack(f"<{len(fat)}I", *fat)
    header = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1" + b"\0" * 16
    header += struct.pack("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6) + b"\0" * 6
    header += struct.pack("<IIIIIIIII", 0, n_fat, dir_start, 0, 4096, minifat_start, n_minifat, END, 0)
    header += struct.pack("<109I", *([fat_start + i for i in range(n_fat)] + [FREE] * (109 - n_fat)))
    return header + b"".join(sectors) + fatdata


# ---------- Projekt ----------
WB, WS = "{00020819-0000-0000-C000-000000000046}", "{00020820-0000-0000-C000-000000000046}"


def build(sheets, std_modules, workbook_code=""):
    """sheets: Codenamen der Blätter; std_modules: {Name: Quelltext}"""
    def doc(name, guid, code=""):
        return (f'Attribute VB_Name = "{name}"\nAttribute VB_Base = "0{guid}"\nAttribute VB_GlobalNameSpace = False\n'
                "Attribute VB_Creatable = False\nAttribute VB_PredeclaredId = True\nAttribute VB_Exposed = True\n"
                "Attribute VB_TemplateDerived = False\nAttribute VB_Customizable = True\n" + code)
    mods = [("ThisWorkbook", True, doc("ThisWorkbook", WB, workbook_code))]
    mods += [(s, True, doc(s, WS)) for s in sheets]
    mods += [(n, False, f'Attribute VB_Name = "{n}"\n' + c) for n, c in std_modules.items()]
    enc = lambda s: s.replace("\r\n", "\n").replace("\n", "\r\n").encode("cp1252")

    def rec(i, data):
        return struct.pack("<HI", i, len(data)) + data

    def pair(i, j, s):
        return rec(i, s.encode("cp1252")) + rec(j, s.encode("utf-16-le"))
    d = rec(1, struct.pack("<I", 1)) + rec(2, struct.pack("<I", 0x409)) + rec(0x14, struct.pack("<I", 0x409))
    d += rec(3, struct.pack("<H", 1252)) + rec(4, b"VBAProject") + pair(5, 0x40, "") + rec(6, b"") + rec(0x3D, b"")
    d += rec(7, struct.pack("<I", 0)) + rec(8, struct.pack("<I", 0))
    d += struct.pack("<HIIH", 9, 4, 1361024421, 6) + pair(0xC, 0x3C, "")
    d += rec(0xF, struct.pack("<H", len(mods))) + rec(0x13, struct.pack("<H", 0xFFFF))
    streams = {}
    for name, isdoc, code in mods:
        d += rec(0x19, name.encode("cp1252")) + rec(0x47, name.encode("utf-16-le"))
        d += pair(0x1A, 0x32, name) + pair(0x1C, 0x48, "")
        d += rec(0x31, struct.pack("<I", 0)) + rec(0x1E, struct.pack("<I", 0)) + rec(0x2C, struct.pack("<H", 0xFFFF))
        d += rec(0x22 if isdoc else 0x21, b"") + rec(0x2B, b"")
        streams[name] = compress(enc(code))
    d += rec(0x10, b"")
    streams["dir"] = compress(d)
    streams["_VBA_PROJECT"] = b"\xCC\x61\xFF\xFF\x00\x00\x00"
    pid = "{5F0C7D11-3B62-4C0A-9E55-2A7B6B1F4E21}"
    lines = [f'ID="{pid}"']
    lines += [f"Document={n}/&H00000000" if dflag else f"Module={n}" for n, dflag, _ in mods]
    lines += ['Name="VBAProject"', 'HelpContextID="0"', 'VersionCompatible32="393222000"',
              f'CMG="{encrypt(pid, bytes(4), 0x4C)}"', f'DPB="{encrypt(pid, bytes(1), 0x98)}"',
              f'GC="{encrypt(pid, bytes([0xFF]), 0xE4)}"', "", "[Host Extender Info]",
              "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000", "", "[Workspace]"]
    lines += [f"{n}=0, 0, 0, 0, C" for n, _, _ in mods]
    wm = b"".join(n.encode("cp1252") + b"\0" + n.encode("utf-16-le") + b"\0\0" for n, _, _ in mods) + b"\0\0"
    return cfb({"VBA": streams, "PROJECT": enc("\n".join(lines) + "\n"), "PROJECTwm": wm})
