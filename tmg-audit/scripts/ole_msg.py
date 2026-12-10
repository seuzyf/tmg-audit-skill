# -*- coding: utf-8 -*-
"""纯 Python MS-CFB (OLE2) / Ole10Native / Outlook MSG (MAPI) 解析与构造模块。"""
from __future__ import annotations

import datetime as dt
import io
import math
import struct
from dataclasses import dataclass, field
from typing import Any

CFB_MAGIC = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"
FREESECT = 0xFFFFFFFF
ENDOFCHAIN = 0xFFFFFFFE
FATSECT = 0xFFFFFFFD
DIFSECT = 0xFFFFFFFC
NOSTREAM = 0xFFFFFFFF


def filetime_to_utc(ft_int: int) -> dt.datetime | None:
    """将 Windows FILETIME (100ns since 1601-01-01 UTC) 转为 UTC datetime。"""
    if not ft_int or ft_int <= 0:
        return None
    try:
        epoch = dt.datetime(1601, 1, 1, tzinfo=dt.timezone.utc)
        return epoch + dt.timedelta(microseconds=ft_int // 10)
    except Exception:
        return None


def datetime_to_filetime(value: dt.datetime) -> int:
    utc_val = value.astimezone(dt.timezone.utc)
    epoch = dt.datetime(1601, 1, 1, tzinfo=dt.timezone.utc)
    delta = utc_val - epoch
    return int(delta.total_seconds() * 10_000_000)


@dataclass
class DirEntry:
    entry_id: int
    name: str
    obj_type: int  # 1=storage, 2=stream, 5=root
    left_id: int
    right_id: int
    child_id: int
    start_sector: int
    size: int
    children: list[int] = field(default_factory=list)


class CFBFReader:
    """纯 Python MS-CFB v3/v4 复合文档读取器。"""

    def __init__(self, data: bytes) -> None:
        if len(data) < 512 or not data.startswith(CFB_MAGIC):
            raise ValueError("不是有效的 OLE2/CFB 复合文档")
        self.data = data
        major_ver, = struct.unpack_from("<H", data, 26)
        sector_shift, = struct.unpack_from("<H", data, 30)
        mini_shift, = struct.unpack_from("<H", data, 32)
        self.sector_size = 1 << sector_shift
        self.mini_sector_size = 1 << mini_shift
        if self.sector_size not in (512, 4096):
            raise ValueError(f"不支持的 CFB 扇区大小: {self.sector_size}")
        self.major_ver = major_ver
        self.num_dir_sectors, = struct.unpack_from("<I", data, 40)
        self.num_fat_sectors, = struct.unpack_from("<I", data, 44)
        self.first_dir_sector, = struct.unpack_from("<I", data, 48)
        self.mini_cutoff, = struct.unpack_from("<I", data, 56)
        self.first_minifat_sector, = struct.unpack_from("<I", data, 60)
        self.num_minifat_sectors, = struct.unpack_from("<I", data, 64)
        self.first_difat_sector, = struct.unpack_from("<I", data, 68)
        self.num_difat_sectors, = struct.unpack_from("<I", data, 72)

        self.fat = self._read_fat()
        self.entries = self._read_directory()
        self._build_tree()
        root_entry = self.entries[0] if self.entries else None
        if root_entry and root_entry.start_sector not in (ENDOFCHAIN, FREESECT) and root_entry.size > 0:
            self.mini_stream = self._read_regular_stream(root_entry.start_sector, root_entry.size)
        else:
            self.mini_stream = b""
        self.minifat = self._read_minifat()

    def _sector_offset(self, sector_id: int) -> int:
        return (sector_id + 1) * self.sector_size

    def _read_sector(self, sector_id: int) -> bytes:
        off = self._sector_offset(sector_id)
        if off < 0 or off >= len(self.data):
            raise ValueError(f"CFB 扇区越界: {sector_id}")
        return self.data[off : off + self.sector_size]

    def _read_fat(self) -> list[int]:
        difat_entries = list(struct.unpack_from("<109I", self.data, 76))
        fat_sectors = [s for s in difat_entries if s not in (FREESECT, ENDOFCHAIN)]
        cur_difat = self.first_difat_sector
        seen_difat: set[int] = set()
        entries_per_sec = self.sector_size // 4
        while cur_difat not in (ENDOFCHAIN, FREESECT) and len(seen_difat) < 4096:
            if cur_difat in seen_difat:
                break
            seen_difat.add(cur_difat)
            sec = self._read_sector(cur_difat)
            vals = struct.unpack_from(f"<{entries_per_sec}I", sec, 0)
            for s in vals[:-1]:
                if s not in (FREESECT, ENDOFCHAIN):
                    fat_sectors.append(s)
            cur_difat = vals[-1]

        fat: list[int] = []
        for s in fat_sectors:
            sec = self._read_sector(s)
            fat.extend(struct.unpack_from(f"<{entries_per_sec}I", sec, 0))
        return fat

    def _follow_chain(self, start: int, table: list[int], max_steps: int = 200000) -> list[int]:
        chain: list[int] = []
        cur = start
        seen: set[int] = set()
        while cur not in (ENDOFCHAIN, FREESECT) and len(chain) < max_steps:
            if cur in seen or cur >= len(table):
                break
            seen.add(cur)
            chain.append(cur)
            cur = table[cur]
        return chain

    def _read_regular_stream(self, start: int, size: int) -> bytes:
        chain = self._follow_chain(start, self.fat)
        buf = bytearray()
        for s in chain:
            buf.extend(self._read_sector(s))
        return bytes(buf[:size]) if size >= 0 else bytes(buf)

    def _read_minifat(self) -> list[int]:
        if self.first_minifat_sector in (ENDOFCHAIN, FREESECT) or self.num_minifat_sectors == 0:
            return []
        chain = self._follow_chain(self.first_minifat_sector, self.fat)
        minifat: list[int] = []
        entries_per_sec = self.sector_size // 4
        for s in chain:
            sec = self._read_sector(s)
            minifat.extend(struct.unpack_from(f"<{entries_per_sec}I", sec, 0))
        return minifat

    def _read_directory(self) -> list[DirEntry]:
        chain = self._follow_chain(self.first_dir_sector, self.fat)
        raw = b"".join(self._read_sector(s) for s in chain)
        entries: list[DirEntry] = []
        count = len(raw) // 128
        for idx in range(count):
            chunk = raw[idx * 128 : (idx + 1) * 128]
            name_len, = struct.unpack_from("<H", chunk, 64)
            obj_type = chunk[66]
            left_id, right_id, child_id = struct.unpack_from("<III", chunk, 68)
            start_sector, = struct.unpack_from("<I", chunk, 116)
            size_lo, size_hi = struct.unpack_from("<II", chunk, 120)
            size = size_lo if self.major_ver == 3 else (size_lo | (size_hi << 32))
            if obj_type == 0:
                entries.append(DirEntry(idx, "", 0, NOSTREAM, NOSTREAM, NOSTREAM, FREESECT, 0))
                continue
            name_bytes = chunk[: max(0, min(64, name_len - 2))]
            name = name_bytes.decode("utf-16-le", errors="replace")
            entries.append(DirEntry(idx, name, obj_type, left_id, right_id, child_id, start_sector, size))
        return entries

    def _collect_rb(self, entry_id: int, out: list[int], seen: set[int]) -> None:
        if entry_id == NOSTREAM or entry_id >= len(self.entries) or entry_id in seen:
            return
        seen.add(entry_id)
        ent = self.entries[entry_id]
        self._collect_rb(ent.left_id, out, seen)
        if ent.obj_type != 0:
            out.append(entry_id)
        self._collect_rb(ent.right_id, out, seen)

    def _build_tree(self) -> None:
        for ent in self.entries:
            if ent.obj_type in (1, 5) and ent.child_id != NOSTREAM:
                kids: list[int] = []
                self._collect_rb(ent.child_id, kids, set())
                ent.children = kids

    def _iter_paths(self, entry_id: int, prefix: tuple[str, ...]) -> list[tuple[tuple[str, ...], DirEntry]]:
        res: list[tuple[tuple[str, ...], DirEntry]] = []
        ent = self.entries[entry_id]
        for kid_id in ent.children:
            kid = self.entries[kid_id]
            path = prefix + (kid.name,)
            if kid.obj_type == 2:
                res.append((path, kid))
            elif kid.obj_type == 1:
                res.append((path, kid))
                res.extend(self._iter_paths(kid_id, path))
        return res

    def list_streams(self) -> list[tuple[tuple[str, ...], DirEntry]]:
        if not self.entries:
            return []
        return [(p, e) for p, e in self._iter_paths(0, ()) if e.obj_type == 2]

    def list_storages(self) -> list[tuple[tuple[str, ...], DirEntry]]:
        if not self.entries:
            return []
        return [(p, e) for p, e in self._iter_paths(0, ()) if e.obj_type == 1]

    def find_entry(self, path: tuple[str, ...]) -> DirEntry | None:
        if not self.entries:
            return None
        cur_id = 0
        for part in path:
            cur = self.entries[cur_id]
            matched = None
            for kid_id in cur.children:
                if self.entries[kid_id].name == part:
                    matched = kid_id
                    break
            if matched is None:
                return None
            cur_id = matched
        return self.entries[cur_id]

    def read_stream(self, entry_or_path: DirEntry | tuple[str, ...]) -> bytes:
        ent = self.find_entry(entry_or_path) if isinstance(entry_or_path, tuple) else entry_or_path
        if ent is None or ent.obj_type != 2:
            raise KeyError(f"流不存在: {entry_or_path}")
        if ent.size == 0:
            return b""
        if ent.size < self.mini_cutoff and self.mini_stream:
            chain = self._follow_chain(ent.start_sector, self.minifat)
            buf = bytearray()
            for s in chain:
                off = s * self.mini_sector_size
                buf.extend(self.mini_stream[off : off + self.mini_sector_size])
            return bytes(buf[: ent.size])
        return self._read_regular_stream(ent.start_sector, ent.size)

    def exists(self, path: tuple[str, ...] | str) -> bool:
        if isinstance(path, str):
            path = (path,)
        return self.find_entry(path) is not None


class CFBFWriter:
    """纯 Python MS-CFB v3 复合文档构建器（用于构造真实可打开的 .msg 与 OLE 嵌入样本）。"""

    def __init__(self) -> None:
        self.tree: dict[str, Any] = {}  # nested dict: storage -> dict, stream -> bytes

    def add_stream(self, path: str | tuple[str, ...], data: bytes) -> None:
        parts = tuple(p for p in (path.split("/") if isinstance(path, str) else path) if p)
        cur = self.tree
        for p in parts[:-1]:
            cur = cur.setdefault(p, {})
        cur[parts[-1]] = data

    def to_bytes(self) -> bytes:
        sector_size = 512
        entries: list[dict[str, Any]] = [
            {"name": "Root Entry", "type": 5, "children": [], "data": b""}
        ]

        def build_nodes(node_dict: dict[str, Any], parent_idx: int) -> None:
            # 按 CFB 规范排序（长度优先，再按大写字典序）
            names = sorted(node_dict.keys(), key=lambda s: (len(s), s.upper()))
            for name in names:
                val = node_dict[name]
                idx = len(entries)
                entries[parent_idx]["children"].append(idx)
                if isinstance(val, dict):
                    entries.append({"name": name, "type": 1, "children": [], "data": b""})
                    build_nodes(val, idx)
                else:
                    entries.append({"name": name, "type": 2, "children": [], "data": bytes(val)})

        build_nodes(self.tree, 0)

        # 构建平衡二叉搜索树（left/right/child）
        def link_bst(indices: list[int]) -> int:
            if not indices:
                return NOSTREAM
            mid = len(indices) // 2
            eid = indices[mid]
            entries[eid]["left"] = link_bst(indices[:mid])
            entries[eid]["right"] = link_bst(indices[mid + 1 :])
            return eid

        for ent in entries:
            ent["left"] = NOSTREAM
            ent["right"] = NOSTREAM

        for ent in entries:
            ent["child"] = link_bst(ent["children"])

        # 所有流统一放主 FAT（通过将小于 4096 的流按 512B 对齐直接存主 FAT，并设 mini_cutoff=0，兼容全部标准 CFB 读取器）
        # 注：若 mini_cutoff=4096 而流长度<4096，某些读取器预期走 MiniFAT；因此标准做法：>=4096 走主 FAT，<4096 走 MiniFAT！
        mini_buf = bytearray()
        minifat: list[int] = []
        fat: list[int] = []
        data_sectors: list[bytes] = []

        def alloc_regular(raw: bytes) -> int:
            if not raw:
                return ENDOFCHAIN
            start = len(data_sectors)
            num_secs = math.ceil(len(raw) / sector_size)
            padded = raw.ljust(num_secs * sector_size, b"\x00")
            for i in range(num_secs):
                sec_id = len(data_sectors)
                data_sectors.append(padded[i * sector_size : (i + 1) * sector_size])
                fat.append(sec_id + 1 if i + 1 < num_secs else ENDOFCHAIN)
            return start

        def alloc_mini(raw: bytes) -> int:
            if not raw:
                return ENDOFCHAIN
            start = len(minifat)
            num_secs = math.ceil(len(raw) / 64)
            padded = raw.ljust(num_secs * 64, b"\x00")
            for i in range(num_secs):
                msec_id = len(minifat)
                mini_buf.extend(padded[i * 64 : (i + 1) * 64])
                minifat.append(msec_id + 1 if i + 1 < num_secs else ENDOFCHAIN)
            return start

        for ent in entries[1:]:
            if ent["type"] != 2:
                ent["start"] = 0
                ent["size"] = 0
                continue
            raw = ent["data"]
            ent["size"] = len(raw)
            if len(raw) == 0:
                ent["start"] = ENDOFCHAIN
            elif len(raw) < 4096:
                ent["start"] = alloc_mini(raw)
            else:
                ent["start"] = alloc_regular(raw)

        # MiniStream 写入 Root Entry
        if mini_buf:
            entries[0]["start"] = alloc_regular(bytes(mini_buf))
            entries[0]["size"] = len(mini_buf)
        else:
            entries[0]["start"] = ENDOFCHAIN
            entries[0]["size"] = 0

        # MiniFAT
        if minifat:
            while len(minifat) % 128 != 0:
                minifat.append(FREESECT)
            mf_raw = struct.pack(f"<{len(minifat)}I", *minifat)
            first_minifat = alloc_regular(mf_raw)
            num_minifat = math.ceil(len(mf_raw) / sector_size)
        else:
            first_minifat = ENDOFCHAIN
            num_minifat = 0

        # Directory
        dir_raw = bytearray()
        for ent in entries:
            rec = bytearray(128)
            u16 = (ent["name"] + "\x00").encode("utf-16-le")[:64]
            rec[: len(u16)] = u16
            struct.pack_into("<H", rec, 64, len(u16))
            rec[66] = ent["type"]
            rec[67] = 1  # black
            struct.pack_into("<III", rec, 68, ent["left"], ent["right"], ent["child"])
            struct.pack_into("<II", rec, 116, ent["start"], ent["size"])
            dir_raw.extend(rec)
        while len(dir_raw) % sector_size != 0:
            dir_raw.extend(b"\x00" * 128)
        first_dir = alloc_regular(bytes(dir_raw))

        # 计算所需 FAT 扇区数（支持不超过 109 个 FAT 扇区，即 ~8MB，足够测试与常规文件；超出则补 DIFAT）
        num_fat = max(1, math.ceil((len(fat) + 16) / 128))
        while True:
            total_fat_entries = len(fat) + num_fat
            needed = math.ceil(total_fat_entries / 128)
            if needed <= num_fat:
                break
            num_fat = needed

        if num_fat > 109:
            raise ValueError("CFBFWriter 暂不支持超过 109 个 FAT 扇区")

        fat_sector_ids: list[int] = []
        for _ in range(num_fat):
            fat_sector_ids.append(len(data_sectors))
            data_sectors.append(b"\x00" * sector_size)
            fat.append(FATSECT)

        while len(fat) < num_fat * 128:
            fat.append(FREESECT)
        fat_bytes = struct.pack(f"<{len(fat)}I", *fat)
        for i, sec_id in enumerate(fat_sector_ids):
            data_sectors[sec_id] = fat_bytes[i * sector_size : (i + 1) * sector_size]

        # Header (512 bytes)
        header = bytearray(512)
        header[0:8] = CFB_MAGIC
        struct.pack_into("<HHHHHH", header, 24, 0x003E, 0x0003, 0xFFFE, 9, 6, 0)
        struct.pack_into(
            "<IIIIIIII",
            header,
            40,
            0,  # num dir sectors (v3 must be 0)
            num_fat,
            first_dir,
            0,
            4096,
            first_minifat,
            num_minifat,
            ENDOFCHAIN,
        )
        struct.pack_into("<I", header, 72, 0)
        difat = fat_sector_ids + [FREESECT] * (109 - len(fat_sector_ids))
        struct.pack_into("<109I", header, 76, *difat)

        return bytes(header) + b"".join(data_sectors)


def _read_cstr(buf: bytes, offset: int) -> tuple[str, int]:
    end = buf.find(b"\x00", offset)
    if end == -1:
        end = len(buf)
    raw = buf[offset:end]
    for enc in ("utf-8", "gb18030", "latin-1"):
        try:
            return raw.decode(enc), end + 1
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "replace"), end + 1


def parse_ole10native(stream_bytes: bytes) -> dict[str, Any]:
    """解析 OLE10Native 二进制流（兼容本地嵌入与外部链接）。"""
    if len(stream_bytes) < 6:
        raise ValueError("Ole10Native 流过短")
    declared_size, = struct.unpack_from("<I", stream_bytes, 0)
    body = stream_bytes[4 : 4 + declared_size] if declared_size <= len(stream_bytes) - 4 else stream_bytes[4:]
    if len(body) < 4:
        raise ValueError("Ole10Native 内容区无效")

    flags, = struct.unpack_from("<H", body, 0)
    pos = 2
    label, pos = _read_cstr(body, pos)
    orig_path, pos = _read_cstr(body, pos)
    is_link = False
    if pos + 2 <= len(body):
        # flags2: 0x0001/0x0002/0x0003 等变体；在 MS-OLEDS 中，后跟 2B flags2 + 2B unknown + 4B path_len + temp_path + 4B data_len + data
        # 若为 Link，通常 flags2==0x0001 且无内嵌 data_size 或有 link path
        flags2, = struct.unpack_from("<H", body, pos)
        pos += 2
        if pos + 2 <= len(body):
            pos += 2  # unknown2
        if pos + 4 <= len(body):
            temp_path_len, = struct.unpack_from("<I", body, pos)
            # 某些非标准构造将 unknown1+unknown2+temp_path_len 压成 8 字节全零后再直接写 temp_path 字符串
            if temp_path_len == 0 and pos + 4 < len(body) and body[pos + 4 : pos + 5] != b"\x00":
                pos += 4
                temp_path, pos = _read_cstr(body, pos)
            elif 0 < temp_path_len < len(body) - pos:
                pos += 4
                temp_path, _ = _read_cstr(body, pos)
                pos += temp_path_len
            else:
                temp_path, pos = _read_cstr(body, pos)
        else:
            temp_path = ""
        if flags2 == 1 and pos >= len(body):
            is_link = True
        if not is_link and pos + 4 <= len(body):
            data_size, = struct.unpack_from("<I", body, pos)
            pos += 4
            payload = body[pos : pos + data_size]
        else:
            payload = b""
            if not is_link:
                is_link = True
    else:
        temp_path = ""
        payload = b""
        is_link = True

    filename = label or orig_path or temp_path or "ole_embedded.bin"
    filename = filename.replace("\\", "/").split("/")[-1]
    return {
        "flags": flags,
        "label": label,
        "orig_path": orig_path,
        "temp_path": temp_path,
        "filename": filename,
        "is_link": is_link,
        "data": payload,
    }


def _decode_mapi_str(prop_type: int, raw: bytes) -> str:
    if prop_type == 0x001F:
        return raw.decode("utf-16-le", errors="replace").rstrip("\x00")
    for enc in ("utf-8", "gb18030", "latin-1"):
        try:
            return raw.decode(enc).rstrip("\x00")
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "replace").rstrip("\x00")


def _parse_mapi_properties(prop_bytes: bytes, header_skip: int) -> dict[int, tuple[int, bytes]]:
    """解析 __properties_version1.0 中的固定长度 MAPI 属性（如 FILETIME/LONG）。"""
    props: dict[int, tuple[int, bytes]] = {}
    if len(prop_bytes) <= header_skip:
        return props
    pos = header_skip
    while pos + 16 <= len(prop_bytes):
        prop_tag, _flags, val_lo, val_hi = struct.unpack_from("<IIII", prop_bytes, pos)
        prop_id = (prop_tag >> 16) & 0xFFFF
        prop_type = prop_tag & 0xFFFF
        props[prop_id] = (prop_type, struct.pack("<II", val_lo, val_hi))
        pos += 16
    return props


def _extract_msg_from_reader(reader: CFBFReader, base_prefix: tuple[str, ...] = ()) -> dict[str, Any]:
    """从 CFBFReader 指定前缀存储提取 MSG 邮件头、正文、时间戳与附件。"""
    streams: dict[str, bytes] = {}
    sub_storages: set[str] = set()
    plen = len(base_prefix)
    for path, entry in reader.list_streams():
        if path[:plen] == base_prefix and len(path) == plen + 1:
            streams[path[-1]] = reader.read_stream(entry)
    for path, _ in reader.list_storages():
        if path[:plen] == base_prefix and len(path) == plen + 1:
            sub_storages.add(path[-1])

    prop_raw = streams.get("__properties_version1.0", b"")
    fixed_props = _parse_mapi_properties(prop_raw, 32 if plen == 0 else 24)

    str_map: dict[int, str] = {}
    bin_map: dict[int, bytes] = {}
    for sname, sbytes in streams.items():
        if sname.startswith("__substg1.0_") and len(sname) >= 20:
            code = sname[12:20]
            try:
                pid = int(code[:4], 16)
                ptype = int(code[4:], 16)
            except ValueError:
                continue
            if ptype in (0x001F, 0x001E):
                str_map[pid] = _decode_mapi_str(ptype, sbytes)
            elif ptype == 0x0102:
                bin_map[pid] = sbytes

    # Transport headers (0x007D)
    transport_headers = str_map.get(0x007D, "")
    header_fields: dict[str, str] = {}
    if transport_headers:
        for line in transport_headers.splitlines():
            if ":" in line and not line[0].isspace():
                k, v = line.split(":", 1)
                header_fields[k.strip().lower()] = v.strip()

    # Recipients
    recip_emails: list[str] = []
    for st in sorted(sub_storages):
        if st.startswith("__recip_version1.0_"):
            rstreams = {
                path[-1]: reader.read_stream(entry)
                for path, entry in reader.list_streams()
                if path[: plen + 1] == base_prefix + (st,) and len(path) == plen + 2
            }
            for tag in ("39FE001F", "39FE001E", "3003001F", "3003001E", "3001001F", "3001001E"):
                key = f"__substg1.0_{tag}"
                if key in rstreams:
                    ptype = int(tag[4:], 16)
                    val = _decode_mapi_str(ptype, rstreams[key]).strip()
                    if val and val not in recip_emails:
                        recip_emails.append(val)
                    break

    sender_name = str_map.get(0x0C1A, "") or str_map.get(0x0042, "")
    sender_addr = str_map.get(0x5D01, "") or str_map.get(0x0C1F, "") or str_map.get(0x0065, "")
    if header_fields.get("from"):
        from_val = header_fields["from"]
    elif sender_name and sender_addr and sender_addr not in sender_name:
        from_val = f"{sender_name} <{sender_addr}>"
    else:
        from_val = sender_addr or sender_name

    to_val = header_fields.get("to") or str_map.get(0x0E04, "") or ", ".join(recip_emails)
    subject = header_fields.get("subject") or str_map.get(0x0037, "") or str_map.get(0x0E1D, "")
    msg_id = header_fields.get("message-id") or str_map.get(0x1035, "")

    date_val = header_fields.get("date", "")
    mapi_times: dict[str, str] = {}
    for pid, label in ((0x0039, "client_submit_utc"), (0x0E06, "delivery_utc")):
        if pid in fixed_props and fixed_props[pid][0] == 0x0040:
            ft_int, = struct.unpack_from("<Q", fixed_props[pid][1], 0)
            dt_utc = filetime_to_utc(ft_int)
            if dt_utc:
                mapi_times[label] = dt_utc.isoformat()
                if not date_val:
                    date_val = dt_utc.strftime("%a, %d %b %Y %H:%M:%S +0000")

    plain_body = str_map.get(0x1000, "")
    html_raw = bin_map.get(0x1013)
    html_body = ""
    if html_raw:
        for enc in ("utf-8", "gb18030", "latin-1"):
            try:
                html_body = html_raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue

    headers = {
        k: v
        for k, v in (
            ("From", from_val),
            ("To", to_val),
            ("Subject", subject),
            ("Date", date_val),
            ("Message-ID", msg_id),
        )
        if v
    }

    # Attachments
    attachments: list[dict[str, Any]] = []
    for st in sorted(sub_storages):
        if not st.startswith("__attach_version1.0_"):
            continue
        aprefix = base_prefix + (st,)
        astreams: dict[str, bytes] = {}
        has_embedded_msg = False
        for path, entry in reader.list_streams():
            if path[: len(aprefix)] == aprefix and len(path) == len(aprefix) + 1:
                astreams[path[-1]] = reader.read_stream(entry)
        for path, _ in reader.list_storages():
            if path[: len(aprefix) + 1] == aprefix + ("__substg1.0_3701000D",):
                has_embedded_msg = True

        aprops = _parse_mapi_properties(astreams.get("__properties_version1.0", b""), 8)
        attach_method = 0
        if 0x3705 in aprops:
            attach_method, = struct.unpack_from("<I", aprops[0x3705][1], 0)
        att_flags = 0
        if 0x3714 in aprops:
            att_flags, = struct.unpack_from("<I", aprops[0x3714][1], 0)

        astr: dict[int, str] = {}
        abin: dict[int, bytes] = {}
        for sname, sbytes in astreams.items():
            if sname.startswith("__substg1.0_") and len(sname) >= 20:
                code = sname[12:20]
                try:
                    pid = int(code[:4], 16)
                    ptype = int(code[4:], 16)
                except ValueError:
                    continue
                if ptype in (0x001F, 0x001E):
                    astr[pid] = _decode_mapi_str(ptype, sbytes)
                elif ptype == 0x0102:
                    abin[pid] = sbytes

        fname = (
            astr.get(0x3707)
            or astr.get(0x3704)
            or astr.get(0x3001)
            or ("embedded_message.msg" if has_embedded_msg else "attachment.bin")
        )
        content_id = astr.get(0x3712, "")
        is_inline_cid = bool(content_id) and (att_flags & 0x04 or attach_method == 6)

        if has_embedded_msg:
            nested = _extract_msg_from_reader(reader, aprefix + ("__substg1.0_3701000D",))
            if not fname.lower().endswith(".msg"):
                fname += ".msg"
            attachments.append(
                {
                    "filename": fname,
                    "kind": "embedded_msg",
                    "parsed_msg": nested,
                    "is_inline_cid": is_inline_cid,
                }
            )
        elif attach_method in (2, 3, 4):  # by reference / external link
            link_target = astr.get(0x3708) or astr.get(0x370D) or fname
            attachments.append(
                {
                    "filename": fname,
                    "kind": "external_link",
                    "link_target": link_target,
                    "is_inline_cid": False,
                }
            )
        elif 0x3701 in abin:
            attachments.append(
                {
                    "filename": fname,
                    "kind": "bytes",
                    "data": abin[0x3701],
                    "is_inline_cid": is_inline_cid,
                }
            )

    return {
        "headers": headers,
        "mapi_times": mapi_times,
        "plain_body": plain_body,
        "html_body": html_body,
        "attachments": attachments,
    }


def parse_ole_or_msg(data: bytes) -> dict[str, Any]:
    """统一解析 OLE2 复合文档（自动区分 Outlook MSG 与普通 OLE 嵌入容器）。"""
    reader = CFBFReader(data)
    top_names = {p[0] for p, _ in reader.list_streams() if len(p) == 1}
    top_dirs = {p[0] for p, _ in reader.list_storages() if len(p) == 1}
    is_msg = (
        "__properties_version1.0" in top_names
        or any(n.startswith("__substg1.0_") for n in top_names)
        or any(d.startswith("__attach_version1.0_") or d.startswith("__recip_version1.0_") for d in top_dirs)
    )
    if is_msg:
        return {"container_type": "msg", "msg": _extract_msg_from_reader(reader)}

    children: list[dict[str, Any]] = []
    legacy_office_marker = None
    for marker, fmt in (("WordDocument", "doc"), ("Workbook", "xls"), ("PowerPoint Document", "ppt")):
        if marker in top_names:
            legacy_office_marker = fmt
            break

    for path, entry in reader.list_streams():
        leaf = path[-1].lower()
        if leaf == "\x01ole10native":
            raw = reader.read_stream(entry)
            parsed = parse_ole10native(raw)
            children.append(
                {
                    "kind": "external_link" if parsed["is_link"] else "bytes",
                    "filename": parsed["filename"],
                    "link_target": parsed["orig_path"] or parsed["temp_path"],
                    "data": parsed["data"],
                    "stream_path": "/".join(path),
                }
            )
        elif leaf in {"package", "contents"}:
            raw = reader.read_stream(entry)
            children.append(
                {
                    "kind": "bytes",
                    "filename": path[-1],
                    "data": raw,
                    "stream_path": "/".join(path),
                }
            )

    return {
        "container_type": "ole",
        "legacy_office": legacy_office_marker,
        "children": children,
    }
