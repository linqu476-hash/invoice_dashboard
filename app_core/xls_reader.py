"""Minimal pure-Python reader for old Excel (.xls, BIFF8) files. Last-resort route of xls_convert.py: it needs no package, so it
still works where xlrd is missing or stops with an error on a file.

Reads what a shipping instruction / packing plan needs: sheet names and visibility, text, numbers, dates, booleans and the
saved result of formulas. It does NOT read formatting, merged cells or pictures. BIFF8 only (Excel 97-2003 and later)."""
import datetime as dt
import re
import struct

FREE, END = 0xFFFFFFFF, 0xFFFFFFFE


class XlsError(ValueError):
    pass


# ------------------------------------------------------------------ container (OLE2 / compound file)
def _stream(data, wanted=("Workbook", "Book")):
    if data[:8] != bytes.fromhex("D0CF11E0A1B11AE1"):
        raise XlsError("not an Excel 97-2003 file")
    ss = 1 << struct.unpack_from("<H", data, 0x1E)[0]
    mss = 1 << struct.unpack_from("<H", data, 0x20)[0]
    dir_sec, = struct.unpack_from("<I", data, 0x30)
    cutoff, = struct.unpack_from("<I", data, 0x38)
    mfat_sec, mfat_n = struct.unpack_from("<II", data, 0x3C)
    difat_sec, difat_n = struct.unpack_from("<II", data, 0x44)
    sector = lambda sid: data[(sid + 1) * ss:(sid + 2) * ss]
    fat_ids = [x for x in struct.unpack_from("<109I", data, 0x4C) if x != FREE]
    per = ss // 4
    for _ in range(difat_n):
        if difat_sec in (FREE, END):
            break
        vals = struct.unpack(f"<{per}I", sector(difat_sec))
        fat_ids += [x for x in vals[:-1] if x != FREE]
        difat_sec = vals[-1]
    fat = []
    for sid in fat_ids:
        fat += struct.unpack(f"<{per}I", sector(sid))

    def chain(start, table):
        out, seen = [], set()
        while start not in (FREE, END) and start < len(table) and start not in seen:
            seen.add(start)
            out.append(start)
            start = table[start]
        return out

    dirs = b"".join(sector(s) for s in chain(dir_sec, fat))
    entries = []
    for i in range(len(dirs) // 128):
        e = dirs[i * 128:(i + 1) * 128]
        nl, = struct.unpack_from("<H", e, 0x40)
        name = e[:max(nl - 2, 0)].decode("utf-16le", "replace")
        entries.append((name, e[0x42], struct.unpack_from("<I", e, 0x74)[0], struct.unpack_from("<Q", e, 0x78)[0]))
    root = next((e for e in entries if e[1] == 5), None)
    target = next((e for e in entries if e[1] == 2 and e[0] in wanted), None)
    if target is None:
        raise XlsError("no Workbook stream in the file")
    _, _, start, size = target
    if size < cutoff:
        if root is None:
            raise XlsError("mini stream missing")
        mini_data = b"".join(sector(s) for s in chain(root[2], fat))[:root[3]]
        mfat = []
        for s in chain(mfat_sec, fat):
            mfat += struct.unpack(f"<{per}I", sector(s))
        return b"".join(mini_data[s * mss:(s + 1) * mss] for s in chain(start, mfat))[:size]
    return b"".join(sector(s) for s in chain(start, fat))[:size]


# ------------------------------------------------------------------ BIFF8 records
def _records(buf, pos=0):
    while pos + 4 <= len(buf):
        rid, ln = struct.unpack_from("<HH", buf, pos)
        yield rid, buf[pos + 4:pos + 4 + ln], pos
        pos += 4 + ln


def _unicode(buf, pos, cch_size=2):
    """Unicode string with its own length (and flags) -> (text, end position). Used by LABEL / STRING / FORMAT / BOUNDSHEET."""
    cch = buf[pos] if cch_size == 1 else struct.unpack_from("<H", buf, pos)[0]
    pos += cch_size
    flags = buf[pos]
    pos += 1
    nruns = ext = 0
    if flags & 8:
        nruns, = struct.unpack_from("<H", buf, pos); pos += 2
    if flags & 4:
        ext, = struct.unpack_from("<I", buf, pos); pos += 4
    nb = cch * (2 if flags & 1 else 1)
    txt = buf[pos:pos + nb].decode("utf-16le" if flags & 1 else "cp1252", "replace")
    return txt, pos + nb + nruns * 4 + ext


def _sst(segs):
    """Shared strings. segs = SST record data followed by its CONTINUE records (a string can run over into the next one)."""
    si, pos = 0, 8
    uniq, = struct.unpack_from("<I", segs[0], 4)
    out = []
    for _ in range(uniq):
        if pos >= len(segs[si]):
            si += 1; pos = 0
            if si >= len(segs):
                break
        cch, flags = struct.unpack_from("<HB", segs[si], pos); pos += 3
        wide, nruns, ext = flags & 1, 0, 0
        if flags & 8:
            nruns, = struct.unpack_from("<H", segs[si], pos); pos += 2
        if flags & 4:
            ext, = struct.unpack_from("<I", segs[si], pos); pos += 4
        parts, remaining = [], cch
        while remaining > 0:
            avail = (len(segs[si]) - pos) // (2 if wide else 1)
            if avail <= 0:
                si += 1
                if si >= len(segs):
                    break
                wide = segs[si][0] & 1                   # a continued string starts its next record with a flags byte
                pos = 1
                continue
            n = min(avail, remaining)
            nb = n * (2 if wide else 1)
            parts.append(segs[si][pos:pos + nb].decode("utf-16le" if wide else "cp1252", "replace"))
            pos += nb; remaining -= n
        skip = nruns * 4 + ext                           # rich text runs / phonetic data: not needed
        while skip > 0 and si < len(segs):
            avail = len(segs[si]) - pos
            if avail <= 0:
                si += 1; pos = 0
                continue
            n = min(avail, skip); pos += n; skip -= n
        out.append("".join(parts))
    return out


def _rk(v):
    if v & 2:
        x = struct.unpack("<i", struct.pack("<I", v))[0] >> 2
    else:
        x = struct.unpack("<d", struct.pack("<Q", (v & 0xFFFFFFFC) << 32))[0]
    return x / 100 if v & 1 else x


_BUILTIN_DATE = set(range(14, 23)) | {45, 46, 47}
_DATE_TOKENS = re.compile(r"[dmyhs]", re.I)


def _is_date_format(fid, fmts):
    if fid in _BUILTIN_DATE:
        return True
    s = fmts.get(fid)
    if not s:
        return False
    s = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.|_.|\*.', "", s)    # quoted text, [Red] / [$-409], escaped characters
    return bool(_DATE_TOKENS.search(s))


def _serial(v, mode1904):
    try:
        base = dt.datetime(1904, 1, 1) if mode1904 else dt.datetime(1899, 12, 30)
        return base + dt.timedelta(days=v)
    except (OverflowError, ValueError):
        return v


def read_xls(data):
    """.xls bytes -> [(sheet name, visible, {(row, col): value})] with rows / columns counted from 1."""
    wb = _stream(data)
    recs = list(_records(wb))
    if not recs or recs[0][0] != 0x809:
        raise XlsError("not a BIFF workbook")
    if struct.unpack_from("<H", recs[0][1], 0)[0] != 0x0600:
        raise XlsError("only Excel 97-2003 (BIFF8) files are supported")
    sheets, sst_segs, fmts, xf_fmt, mode1904 = [], None, {}, [], False
    i = 0
    while i < len(recs):                                 # workbook globals: up to the first EOF
        rid, d, _ = recs[i]
        if rid == 0x85:                                  # BOUNDSHEET
            off, vis = struct.unpack_from("<IB", d, 0)
            name, _e = _unicode(d, 6, 1)
            sheets.append((name, vis == 0, off))
        elif rid == 0x22:
            mode1904 = bool(struct.unpack_from("<H", d, 0)[0])
        elif rid == 0x41E:                               # FORMAT
            fid, = struct.unpack_from("<H", d, 0)
            fmts[fid] = _unicode(d, 2)[0]
        elif rid == 0xE0:                                # XF
            xf_fmt.append(struct.unpack_from("<H", d, 2)[0])
        elif rid == 0xFC:                                # SST (+ CONTINUE)
            sst_segs = [d]
            while i + 1 < len(recs) and recs[i + 1][0] == 0x3C:
                i += 1
                sst_segs.append(recs[i][1])
        elif rid == 0x0A:
            break
        i += 1
    sst = _sst(sst_segs) if sst_segs else []
    date_xf = {k for k, f in enumerate(xf_fmt) if _is_date_format(f, fmts)}

    def val(v, xf):
        return _serial(v, mode1904) if xf in date_xf and isinstance(v, (int, float)) else v

    out = []
    for name, visible, off in sheets:
        cells, depth, pending = {}, 0, None
        for rid, d, _ in _records(wb, off):
            if rid == 0x809:
                depth += 1
                continue
            if rid == 0x0A:
                depth -= 1
                if depth <= 0:
                    break
                continue
            if depth != 1:
                continue
            if rid == 0xFD:                              # LABELSST
                r, c, xf, k = struct.unpack_from("<HHHI", d, 0)
                cells[(r + 1, c + 1)] = sst[k] if k < len(sst) else ""
            elif rid == 0x204:                           # LABEL
                r, c, xf = struct.unpack_from("<HHH", d, 0)
                cells[(r + 1, c + 1)] = _unicode(d, 6)[0]
            elif rid == 0x203:                           # NUMBER
                r, c, xf, x = struct.unpack_from("<HHHd", d, 0)
                cells[(r + 1, c + 1)] = val(x, xf)
            elif rid == 0x27E:                           # RK
                r, c, xf, k = struct.unpack_from("<HHHI", d, 0)
                cells[(r + 1, c + 1)] = val(_rk(k), xf)
            elif rid == 0xBD:                            # MULRK
                r, c0 = struct.unpack_from("<HH", d, 0)
                n = (len(d) - 6) // 6
                for j in range(n):
                    xf, k = struct.unpack_from("<HI", d, 4 + j * 6)
                    cells[(r + 1, c0 + j + 1)] = val(_rk(k), xf)
            elif rid == 0x205:                           # BOOLERR
                r, c, xf, v, err = struct.unpack_from("<HHHBB", d, 0)
                if not err:
                    cells[(r + 1, c + 1)] = bool(v)
            elif rid == 0x06:                            # FORMULA: the result Excel saved
                r, c, xf = struct.unpack_from("<HHH", d, 0)
                res = d[6:14]
                if res[6:8] == b"\xff\xff":
                    if res[0] == 0:
                        pending = (r + 1, c + 1)         # the text follows in a STRING record
                    elif res[0] == 1:
                        cells[(r + 1, c + 1)] = bool(res[2])
                else:
                    cells[(r + 1, c + 1)] = val(struct.unpack("<d", res)[0], xf)
            elif rid == 0x207 and pending:               # STRING (text result of the formula before it)
                cells[pending] = _unicode(d, 0)[0]
                pending = None
        out.append((name, visible, cells))
    if not out:
        raise XlsError("the workbook has no sheets")
    return out
