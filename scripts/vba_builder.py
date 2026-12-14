"""
vba_builder.py
Pure-Python MS-OVBA (vbaProject.bin) compiler.
Builds a specification-compliant OLE2 Compound File Binary containing
PROJECT, PROJECTwm, VBA/_VBA_PROJECT, VBA/dir, VBA/ThisWorkbook, and
VBA/modCatTracker with MS-OVBA 2.4.1 compressed source streams.
"""

import struct
from pathlib import Path

ENDOFCHAIN = 0xFFFFFFFE
FREESECT = 0xFFFFFFFF
FATSECT = 0xFFFFFFFD
NOSTREAM = 0xFFFFFFFF


def ovba_compress(data: bytes) -> bytes:
    """MS-OVBA 2.4.1.3.6 compression with true LZ77 copy tokens (compact & 100% spec-compliant)."""
    out = bytearray([0x01])  # SignatureByte = 0x01
    pos = 0
    n = len(data)
    while pos < n:
        chunk = data[pos : pos + 4096]
        pos += len(chunk)
        clen = len(chunk)

        cbody = bytearray()
        i = 0
        while i < clen:
            flag_pos = len(cbody)
            cbody.append(0)
            flag_byte = 0
            for bit in range(8):
                if i >= clen:
                    break
                # Compute bit_count per MS-OVBA 2.4.1.3.19.1 (CopyToken Help)
                diff = i
                bit_count = 4
                while (1 << bit_count) < diff:
                    bit_count += 1
                length_mask = 0xFFFF >> bit_count
                max_len = min(length_mask + 3, clen - i)
                max_off = 1 << bit_count

                best_len = 0
                best_off = 0
                if i > 0 and max_len >= 3:
                    search_start = max(0, i - max_off)
                    # Simple fast search for longest match >= 3
                    target3 = chunk[i : i + 3]
                    cand = chunk.find(target3, search_start, i)
                    while cand != -1:
                        ml = 3
                        while ml < max_len and chunk[cand + ml] == chunk[i + ml]:
                            ml += 1
                        if ml > best_len:
                            best_len = ml
                            best_off = i - cand
                            if best_len == max_len:
                                break
                        cand = chunk.find(target3, cand + 1, i)

                if best_len >= 3:
                    flag_byte |= 1 << bit
                    offset_bits = (best_off - 1) << (16 - bit_count)
                    length_bits = best_len - 3
                    token = offset_bits | length_bits
                    cbody.extend(struct.pack("<H", token))
                    i += best_len
                else:
                    cbody.append(chunk[i])
                    i += 1
            cbody[flag_pos] = flag_byte

        if len(cbody) <= 4096:
            header = (len(cbody) - 1) | 0xB000
            out.extend(struct.pack("<H", header))
            out.extend(cbody)
        else:
            raw = chunk.ljust(4096, b"\x00")
            header = (4096 - 1) | 0x3000
            out.extend(struct.pack("<H", header))
            out.extend(raw)
    return bytes(out)


def _rec(rec_id: int, payload: bytes) -> bytes:
    return struct.pack("<HI", rec_id, len(payload)) + payload


def build_dir_stream(modules: list) -> bytes:
    """
    Build uncompressed VBA/dir stream per MS-OVBA 2.3.4.2.
    modules: list of dicts {name, stream_name, mod_type ('doc'|'std'), text_offset}
    """
    b = bytearray()

    # PROJECTINFORMATION
    b += _rec(0x0001, struct.pack("<I", 0x00000001))  # SYSKIND Win32
    b += _rec(0x0002, struct.pack("<I", 0x00000409))  # LCID en-US
    b += _rec(0x0014, struct.pack("<I", 0x00000409))  # LCIDINVOKE
    b += _rec(0x0003, struct.pack("<H", 1252))        # CODEPAGE cp1252
    proj_name = b"VBAProject"
    b += _rec(0x0004, proj_name)                      # NAME
    b += _rec(0x0005, b"")                            # DOCSTRING (MBCS)
    b += _rec(0x0040, b"")                            # DOCSTRING (Unicode)
    b += _rec(0x0006, b"")                            # HELPFILEPATH1
    b += _rec(0x003D, b"")                            # HELPFILEPATH2
    b += _rec(0x0007, struct.pack("<I", 0))           # HELPCONTEXT
    b += _rec(0x0008, struct.pack("<I", 0))           # LIBFLAGS
    # PROJECTVERSION: Id=0x0009, Reserved=4 (size 4), VersionMajor (4), VersionMinor (2)
    b += struct.pack("<HIIH", 0x0009, 4, 0x00000001, 0x0000)
    b += _rec(0x000C, b"")                            # CONSTANTS (MBCS)
    b += _rec(0x003C, b"")                            # CONSTANTS (Unicode)

    # PROJECTREFERENCES (standard Excel 16 typelibs: stdole + Office)
    refs = [
        (
            "stdole",
            r"*\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\Windows\System32\stdole2.tlb#OLE Automation",
        ),
        (
            "Office",
            r"*\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#C:\Program Files\Common Files\Microsoft Shared\OFFICE16\MSO.DLL#Microsoft Office 16.0 Object Library",
        ),
    ]
    for rname, libid in refs:
        rn_mb = rname.encode("cp1252")
        rn_u = rname.encode("utf-16le")
        b += _rec(0x0016, rn_mb)
        b += _rec(0x003E, rn_u)
        lib_mb = libid.encode("cp1252")
        ref_reg = struct.pack("<I", len(lib_mb)) + lib_mb + struct.pack("<IH", 0, 0)
        b += _rec(0x000D, ref_reg)

    # PROJECTMODULES
    b += _rec(0x000F, struct.pack("<H", len(modules)))
    b += _rec(0x0013, struct.pack("<H", 0xFFFF))  # PROJECTCOOKIE

    for m in modules:
        nm_mb = m["name"].encode("cp1252")
        nm_u = m["name"].encode("utf-16le")
        st_mb = m["stream_name"].encode("cp1252")
        st_u = m["stream_name"].encode("utf-16le")

        b += _rec(0x0019, nm_mb)                                # MODULENAME
        b += _rec(0x0047, nm_u)                                 # MODULENAMEUNICODE
        b += _rec(0x001A, st_mb)                                # MODULESTREAMNAME
        b += _rec(0x0032, st_u)                                 # MODULESTREAMNAMEUNICODE
        b += _rec(0x001C, b"")                                  # MODULEDOCSTRING
        b += _rec(0x0048, b"")                                  # MODULEDOCSTRINGUNICODE
        b += _rec(0x0031, struct.pack("<I", m["text_offset"]))  # MODULEOFFSET
        b += _rec(0x001E, struct.pack("<I", 0))                 # MODULEHELPCONTEXT
        b += _rec(0x002C, struct.pack("<H", 0xFFFF))            # MODULECOOKIE
        if m["mod_type"] == "std":
            b += _rec(0x0021, b"")                              # MODULETYPE Procedural
        else:
            b += _rec(0x0022, b"")                              # MODULETYPE Document/Class
        b += struct.pack("<HI", 0x002B, 0)                      # Terminator

    b += struct.pack("<HI", 0x0010, 0)  # PROJECTMODULES Terminator
    return ovba_compress(bytes(b))


def build_vba_project_stream() -> bytes:
    """Minimal MS-OVBA 2.3.4.1 _VBA_PROJECT stream (forces Excel to compile source cleanly)."""
    # Reserved1 (0x61CC), Version (0xFFFF = version-independent -> Excel recompiles from source),
    # Reserved2 (0x00), Reserved3 (0x0000)
    return struct.pack("<HHBH", 0x61CC, 0xFFFF, 0x00, 0x0000)


def build_project_text(modules: list) -> bytes:
    lines = [
        'ID="{68E8D6B4-9C41-4A10-B102-44C5D39F7101}"',
    ]
    for m in modules:
        if m["mod_type"] == "doc":
            lines.append(f'Document={m["name"]}/&H00000000')
        else:
            lines.append(f'Module={m["name"]}')
    lines += [
        'Name="VBAProject"',
        'HelpContextID="0"',
        'VersionCompatible32="393222000"',
        "",
        "[Host Extender Info]",
        "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000",
        "",
        "[Workspace]",
    ]
    for m in modules:
        lines.append(f'{m["name"]}=0, 0, 0, 0, C')
    return ("\r\n".join(lines) + "\r\n").encode("cp1252")


def build_projectwm(modules: list) -> bytes:
    b = bytearray()
    for m in modules:
        b += m["name"].encode("cp1252") + b"\x00"
        b += m["name"].encode("utf-16le") + b"\x00\x00"
    b += b"\x00\x00"
    return bytes(b)


def write_cfb(entries: list, out_path: Path):
    """
    Minimal, rock-solid OLE2 Compound File Binary (v3, 512-byte sectors) writer.
    All streams are stored in regular FAT sectors (cutoff=0 -> no mini-stream complexity!).
    Wait: MS-CFB spec requires miniStreamCutoffSize = 4096 (0x1000). To comply strictly
    with Excel's CFB loader, we pad small streams or store them cleanly in the MiniStream!
    Let's implement the standard MiniStream cleanly so Excel loads it with 0 warnings.
    """
    SECTOR_SIZE = 512
    MINI_SIZE = 64
    CUTOFF = 4096

    # Build directory tree entries:
    # 0: Root Entry (storage, child -> 1)
    # 1: VBA (storage, left -> 2 (PROJECT), right -> 3 (PROJECTwm), child -> 4)
    # 2: PROJECT (stream)
    # 3: PROJECTwm (stream)
    # 4..: children of VBA storage (linked via right sibling chain)
    dir_items = []
    # Map name -> data for top-level and VBA children
    top_streams = [e for e in entries if not e["path"].startswith("VBA/")]
    vba_streams = [e for e in entries if e["path"].startswith("VBA/")]

    # Assign mini-stream vs regular FAT sectors
    mini_buf = bytearray()
    mini_fat = []
    reg_sectors = []
    fat = []

    def alloc_regular(raw: bytes):
        if len(raw) == 0:
            return ENDOFCHAIN, 0
        start = len(reg_sectors)
        n_sec = (len(raw) + SECTOR_SIZE - 1) // SECTOR_SIZE
        padded = raw.ljust(n_sec * SECTOR_SIZE, b"\x00")
        for i in range(n_sec):
            reg_sectors.append(padded[i * SECTOR_SIZE : (i + 1) * SECTOR_SIZE])
            fat.append(start + i + 1 if i + 1 < n_sec else ENDOFCHAIN)
        return start, len(raw)

    def alloc_mini(raw: bytes):
        if len(raw) == 0:
            return ENDOFCHAIN, 0
        start = len(mini_fat)
        n_ms = (len(raw) + MINI_SIZE - 1) // MINI_SIZE
        padded = raw.ljust(n_ms * MINI_SIZE, b"\x00")
        mini_buf.extend(padded)
        for i in range(n_ms):
            mini_fat.append(start + i + 1 if i + 1 < n_ms else ENDOFCHAIN)
        return start, len(raw)

    def alloc_stream(raw: bytes):
        if len(raw) < CUTOFF:
            return alloc_mini(raw)
        return alloc_regular(raw)

    # Prepare directory entry metadata
    def make_entry(name, obj_type, left=NOSTREAM, right=NOSTREAM, child=NOSTREAM, start=0, size=0, color=1):
        return {
            "name": name,
            "type": obj_type,  # 5=Root, 1=Storage, 2=Stream
            "color": color,    # 0=Red, 1=Black
            "left": left,
            "right": right,
            "child": child,
            "start": start,
            "size": size,
        }

    # Sort helper per MS-CFB 2.6.4 (length first, then uppercase lexicographical)
    def cfb_sort_key(name: str):
        return (len(name), name.upper())

    def build_bst(indices, names):
        """Build balanced red-black BST returning root index and setting left/right."""
        if not indices:
            return NOSTREAM
        ordered = sorted(indices, key=lambda idx: cfb_sort_key(names[idx]))
        mid = len(ordered) // 2
        root = ordered[mid]
        left_r = build_bst(ordered[:mid], names)
        right_r = build_bst(ordered[mid + 1 :], names)
        dir_items[root]["left"] = left_r
        dir_items[root]["right"] = right_r
        dir_items[root]["color"] = 1
        return root

    # Create entries list
    dir_items.append(make_entry("Root Entry", 5))  # 0
    dir_items.append(make_entry("VBA", 1))         # 1

    top_indices = [1]
    for e in top_streams:
        st, sz = alloc_stream(e["data"])
        idx = len(dir_items)
        dir_items.append(make_entry(e["path"], 2, start=st, size=sz))
        top_indices.append(idx)

    vba_indices = []
    for e in vba_streams:
        st, sz = alloc_stream(e["data"])
        idx = len(dir_items)
        short_name = e["path"].split("/", 1)[1]
        dir_items.append(make_entry(short_name, 2, start=st, size=sz))
        vba_indices.append(idx)

    names = [d["name"] for d in dir_items]
    dir_items[0]["child"] = build_bst(top_indices, names)
    dir_items[1]["child"] = build_bst(vba_indices, names)

    # Allocate MiniStream container in regular FAT sectors (attached to Root Entry)
    if mini_buf:
        ms_start, ms_size = alloc_regular(bytes(mini_buf))
        dir_items[0]["start"] = ms_start
        dir_items[0]["size"] = ms_size
    else:
        dir_items[0]["start"] = ENDOFCHAIN
        dir_items[0]["size"] = 0

    # Allocate MiniFAT sectors
    if mini_fat:
        mf_raw = b"".join(struct.pack("<I", x) for x in mini_fat)
        # Pad miniFAT sector with FREESECT
        rem = len(mf_raw) % SECTOR_SIZE
        if rem:
            mf_raw += struct.pack("<I", FREESECT) * ((SECTOR_SIZE - rem) // 4)
        minifat_start, _ = alloc_regular(mf_raw)
        num_minifat_sectors = len(mf_raw) // SECTOR_SIZE
    else:
        minifat_start = ENDOFCHAIN
        num_minifat_sectors = 0

    # Serialize Directory entries (128 bytes each, 4 per 512-byte sector)
    dir_raw = bytearray()
    for d in dir_items:
        nm_u = d["name"].encode("utf-16le") + b"\x00\x00"
        nm_len = len(nm_u)
        nm_field = nm_u.ljust(64, b"\x00")
        entry = struct.pack(
            "<64sHBBIII16sIQQII4s",
            nm_field,
            nm_len,
            d["type"],
            d["color"],
            d["left"],
            d["right"],
            d["child"],
            b"\x00" * 16,  # CLSID
            0,             # StateBits
            0,             # CreationTime
            0,             # ModifiedTime
            d["start"],
            d["size"],
            b"\x00" * 4,   # High 32 bits of size (0 for v3)
        )
        dir_raw.extend(entry)
    while len(dir_raw) % SECTOR_SIZE != 0:
        dir_raw.extend(b"\x00" * 128)
    dir_start, _ = alloc_regular(bytes(dir_raw))

    # Allocate FAT sectors themselves
    # Each FAT sector holds 128 entries (512 / 4).
    num_fat_sectors = 1
    while (len(fat) + num_fat_sectors) > num_fat_sectors * 128:
        num_fat_sectors += 1

    fat_sector_ids = []
    for _ in range(num_fat_sectors):
        sid = len(reg_sectors)
        fat_sector_ids.append(sid)
        fat.append(FATSECT)
        reg_sectors.append(b"")  # placeholder

    # Fill FAT sectors
    fat_padded = fat + [FREESECT] * (num_fat_sectors * 128 - len(fat))
    for idx, sid in enumerate(fat_sector_ids):
        chunk = fat_padded[idx * 128 : (idx + 1) * 128]
        reg_sectors[sid] = b"".join(struct.pack("<I", x) for x in chunk)

    # Build 512-byte CFB Header (exact MS-CFB 2.2 layout)
    difat = fat_sector_ids + [FREESECT] * (109 - len(fat_sector_ids))
    header = (
        b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"
        + b"\x00" * 16
        + struct.pack("<HHHHHH", 0x003E, 0x0003, 0xFFFE, 9, 6, 0)
        + b"\x00" * 4
        + struct.pack(
            "<IIIIIIII",
            0,                   # NumDirectorySectors (0 in v3)
            num_fat_sectors,
            dir_start,
            0,                   # TransactionSignatureNumber
            CUTOFF,
            minifat_start,
            num_minifat_sectors,
            ENDOFCHAIN,          # FirstDIFATSectorLocation
        )
        + struct.pack("<I", 0)   # NumDIFATSectors
        + b"".join(struct.pack("<I", x) for x in difat)
    )
    assert len(header) == 512, f"CFB header size mismatch: {len(header)}"

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with open(out_path, "wb") as f:
        f.write(header)
        for sec in reg_sectors:
            assert len(sec) == 512
            f.write(sec)


def compile_vba_project(vba_dir: Path, out_bin: Path, sheet_codenames=None):
    """Compile ThisWorkbook, Sheet1..Sheet6 (4 visible + Sheet5 _History + Sheet6 _Calc xlSheetVeryHidden), and modTracker."""
    if sheet_codenames is None:
        sheet_codenames = ["Sheet1", "Sheet2", "Sheet3", "Sheet4", "Sheet5", "Sheet6"]

    mod_src = (vba_dir / "modTracker.bas").read_text(encoding="utf-8")

    def clean_src(txt: str) -> bytes:
        txt = txt.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")
        return txt.encode("cp1252", errors="replace")

    wb_stream_src = (
        'Attribute VB_Name = "ThisWorkbook"\r\n'
        'Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"\r\n'
        "Attribute VB_GlobalNameSpace = False\r\n"
        "Attribute VB_Creatable = False\r\n"
        "Attribute VB_PredeclaredId = True\r\n"
        "Attribute VB_Exposed = True\r\n"
        "Attribute VB_TemplateDerived = False\r\n"
        "Attribute VB_Customizable = True\r\n"
        "Option Explicit\r\n\r\n"
        "Private Sub Workbook_Open()\r\n"
        "    On Error Resume Next\r\n"
        "    modTracker.InitTrackerWorkbook\r\n"
        "    On Error GoTo 0\r\n"
        "End Sub\r\n\r\n"
        "Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)\r\n"
        "    On Error Resume Next\r\n"
        "    modTracker.AutoSaveBeforeWorkbookSave\r\n"
        "    On Error GoTo 0\r\n"
        "End Sub\r\n\r\n"
        "Private Sub Workbook_BeforeClose(Cancel As Boolean)\r\n"
        "    On Error Resume Next\r\n"
        "    modTracker.CleanupAllFX\r\n"
        "    On Error GoTo 0\r\n"
        "End Sub\r\n"
    ).encode("cp1252")

    dash_events_body = (
        "Option Explicit\r\n\r\n"
        "Private Sub Worksheet_Change(ByVal Target As Range)\r\n"
        "    modTracker.HandleDashChange Me, Target\r\n"
        "End Sub\r\n\r\n"
        "Private Sub Worksheet_SelectionChange(ByVal Target As Range)\r\n"
        "    modTracker.HandleDashSelectionClick Me, Target\r\n"
        "End Sub\r\n\r\n"
        "Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)\r\n"
        "    modTracker.HandleDashDoubleClick Me, Target, Cancel\r\n"
        "End Sub\r\n"
    )

    stats_events_body = (
        "Option Explicit\r\n\r\n"
        "Private Sub Worksheet_Change(ByVal Target As Range)\r\n"
        "    modTracker.HandleStatsChange Me, Target\r\n"
        "End Sub\r\n"
    )

    modules = [
        {"name": "ThisWorkbook", "stream_name": "ThisWorkbook", "mod_type": "doc", "src": wb_stream_src},
    ]
    for sc in sheet_codenames:
        if sc == "Sheet2":
            extra = dash_events_body
        elif sc == "Sheet4":
            extra = stats_events_body
        else:
            extra = ""
        stub = (
            f'Attribute VB_Name = "{sc}"\r\n'
            'Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"\r\n'
            "Attribute VB_GlobalNameSpace = False\r\n"
            "Attribute VB_Creatable = False\r\n"
            "Attribute VB_PredeclaredId = True\r\n"
            "Attribute VB_Exposed = True\r\n"
            "Attribute VB_TemplateDerived = False\r\n"
            "Attribute VB_Customizable = True\r\n"
            + extra
        ).encode("cp1252")
        modules.append({"name": sc, "stream_name": sc, "mod_type": "doc", "src": stub})

    modules.append({"name": "modTracker", "stream_name": "modTracker", "mod_type": "std", "src": clean_src(mod_src)})

    for m in modules:
        m["text_offset"] = 0

    entries = [
        {"path": "PROJECT", "data": build_project_text(modules)},
        {"path": "PROJECTwm", "data": build_projectwm(modules)},
        {"path": "VBA/_VBA_PROJECT", "data": build_vba_project_stream()},
        {"path": "VBA/dir", "data": build_dir_stream(modules)},
    ]
    for m in modules:
        entries.append({"path": f"VBA/{m['stream_name']}", "data": ovba_compress(m["src"])})

    write_cfb(entries, out_bin)
    print(f"Compiled VBA project -> {out_bin} ({out_bin.stat().st_size} bytes)")


if __name__ == "__main__":
    root = Path(r"D:\Excel-tracker")
    compile_vba_project(root / "vba_scripts", root / "vba_scripts" / "vbaProject.bin")
