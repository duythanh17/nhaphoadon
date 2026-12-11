import collections, sqlite3, json, os, re, io, zipfile, imaplib, email, unicodedata, datetime
from email.header import decode_header
import xml.etree.ElementTree as ET
from pathlib import Path
from functools import lru_cache
import openpyxl
try:
    from rapidfuzz import fuzz
    def _sim(a, b):
        return 0.5 * fuzz.token_sort_ratio(a, b) + 0.5 * fuzz.token_set_ratio(a, b)
except ImportError:
    import difflib
    def _sim(a, b):
        return 100 * difflib.SequenceMatcher(None, a, b).ratio()

BASE = Path(__file__).parent
CFG = json.load(open(BASE / "config.json", encoding="utf-8"))
DB = sqlite3.connect(BASE / "data.db", check_same_thread=False)
DB.row_factory = sqlite3.Row
DB.executescript("""
create table if not exists invoices(key text primary key, mst, ncc, kh, so, ngay, tong real, exported int default 0, warn text default '');
create table if not exists lines(id integer primary key autoincrement, key text, stt int, ten text, dvt text,
  sl real, dgia real, tien real, tsuat text, ma_hang text default '', he_so real default 1, status text default 'new',
  tien_ck real default 0, loai int default 1);
create table if not exists new_items(ma text primary key, ten text, dvt text, thue real, gia_mua real);
create table if not exists new_partners(ma text primary key, ten text, mst text, diachi text, email text, sdt text, fax text, website text, stk text, nganhang text);
create table if not exists pending_links(msgid text primary key, sender text, subject text, ngay text, link text, code text, hidden int default 0);
create table if not exists seen_uid(k text primary key);
create table if not exists price_log(line_key text primary key, ma_hang text, ngay text, dgia real, dvt text, mst text, ncc text, so_hd text);
create table if not exists exported_files(path text primary key, created text);
create table if not exists kv(k text primary key, v text);
create table if not exists auto_log(run_at text, moi int, thu_link int, loi text, ghi_chu text);
create table if not exists gdt_check(run_at text, ym text, listed int, saved int, tu text, den text, missing text);
create table if not exists suppliers(mst text primary key, ma_ncc text);
create table if not exists meta(k text primary key, v int);
create table if not exists mapping(mst text, nname text, ma_hang text, he_so real default 1, primary key(mst, nname));
""")
for _sql in ("alter table invoices add column info text default ''", "alter table lines add column mhh text default ''", "alter table invoices add column warn text default ''",
             "alter table lines add column tien_ck real default 0", "alter table lines add column loai int default 1"):
    try: DB.execute(_sql)
    except sqlite3.OperationalError: pass

# ---------- chuẩn hóa & so khớp ----------
def norm(s):
    s = unicodedata.normalize("NFD", str(s or "").lower().replace("đ", "d"))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9.,]+", " ", s)).strip()

def nums(s):
    return set(re.findall(r"\d+(?:[.,]\d+)?", s))

def _read_rows(p, hr):
    if p.suffix.lower() == ".xls":
        import xlrd
        sh = xlrd.open_workbook(p).sheet_by_index(0)
        return [sh.row_values(i) for i in range(hr - 1, sh.nrows)]
    ws = openpyxl.load_workbook(p, read_only=True, data_only=True).active
    return [list(r) for r in ws.iter_rows(min_row=hr, values_only=True)]

@lru_cache(maxsize=1)
def _catalog_file():
    p = BASE / CFG["catalog_file"]
    if not p.exists():
        return []
    cols = CFG["catalog_cols"]
    rows = _read_rows(p, CFG.get("catalog_header_row", 1))
    head = [str(h).strip() if h is not None else "" for h in rows[0]]
    out = []
    for r in rows[1:]:
        d = dict(zip(head, r))
        ma = str(d.get(cols["ma"]) or "").strip()
        if not ma: continue
        ten = str(d.get(cols["ten"]) or "")
        alt = {}                                   # đơn vị quy đổi: 1 Dvt{i} = He_So{i} đơn vị gốc
        for i in range(4):
            u, h = d.get(f"Dvt{i}"), d.get(f"He_So{i}")
            if u and h:
                try: alt[norm(u)] = float(h)
                except (TypeError, ValueError): pass
        try: gia = float(d.get("Gia_Mua") or 0) or None
        except (TypeError, ValueError): gia = None
        out.append({"ma": ma, "ten": ten, "dvt": str(d.get(cols["dvt"]) or ""), "n": norm(ten), "alt": alt, "gia": gia, "nums": nums(norm(ten))})
    return out

def new_items_pending():
    """Hàng mới tạo trong app mà file danh mục 3tsoft chưa có."""
    have = {c["ma"] for c in _catalog_file()}
    return [dict(r) for r in DB.execute("select * from new_items order by rowid") if r["ma"] not in have]

def catalog():
    extra = [{"ma": r["ma"], "ten": r["ten"], "dvt": r["dvt"], "n": norm(r["ten"]), "alt": {}, "gia": r["gia_mua"], "nums": nums(norm(r["ten"]))} for r in new_items_pending()]
    return _catalog_file() + extra

def _by_ma():
    return {c["ma"]: c for c in catalog()}

def next_code():
    """Mã hàng mới = số lớn nhất hiện có + 1 (bỏ qua mã lẻ loi có số quá lớn so với dãy chung)."""
    pre = CFG.get("ma_hang_moi_tien_to")
    codes = {c["ma"] for c in catalog()}
    by = collections.defaultdict(list)
    for c in codes:
        m = re.fullmatch(r"([A-Za-z]+)(\d+)", c)
        if m: by[m[1]].append(int(m[2]))
    p = pre or (max(by, key=lambda k: len(by[k])) if by else "P")
    nums = sorted(by.get(p, [0]), reverse=True)
    while len(nums) > 1 and nums[0] - nums[1] > 1000:
        nums.pop(0)
    n = nums[0] + 1
    while f"{p}{n}" in codes: n += 1
    return f"{p}{n}"

def add_new_item(ma, ten, dvt, thue, gia_mua=None):
    ma, ten, dvt = (ma or "").strip(), (ten or "").strip(), (dvt or "").strip()
    if not ma or not ten or not dvt: return "Cần nhập đủ mã hàng, tên hàng và ĐVT"
    if ma.lower() in {c["ma"].lower() for c in catalog()}: return f"Mã {ma} đã tồn tại, hãy đổi mã khác"
    DB.execute("insert into new_items values(?,?,?,?,?)", (ma, ten, dvt, thue, gia_mua)); DB.commit()
    return ""

@lru_cache(maxsize=1)
def _catalog_modes():
    """Giá trị phổ biến nhất của các cột phân loại/tài khoản trong danh mục hiện có (để điền cho hàng mới)."""
    p = BASE / CFG["catalog_file"]
    if not p.exists(): return {}
    rows = _read_rows(p, 1); hr = CFG.get("catalog_header_row", 1)
    head = [str(h).strip() if h is not None else "" for h in rows[hr - 1]]
    out = {}
    for col in ("Loai_Vt", "Ma_Nh_Vt", "Tk_Vt", "Tk_Gv", "Tk_Dt", "Tk_Ck", "Tk_HBTL"):
        if col in head:
            i = head.index(col)
            vals = [_s(r[i]) for r in rows[hr:] if r[head.index(CFG["catalog_cols"]["ma"])] and _s(r[i])]
            if vals: out[col] = collections.Counter(vals).most_common(1)[0][0]
    return out

def _template(name):
    wb = openpyxl.load_workbook(BASE / name); ws = wb.active
    head = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
    sample = {h: ws.cell(2, i + 1).value for i, h in enumerate(head)}
    ws.delete_rows(2, ws.max_row)                                 # bỏ dòng ví dụ của mẫu
    return wb, ws, head, sample

def export_dmvt(path):
    """Danh mục vật tư mới, đúng mẫu DMVT của 3tsoft."""
    wb, ws, head, sm = _template("mau_DMVT.xlsx"); cm = _catalog_modes()
    dfl = {"LOẠI VẬT TƯ": cm.get("Loai_Vt", sm.get("LOẠI VẬT TƯ")), "MÃ NHÓM VẬT TƯ": cm.get("Ma_Nh_Vt", sm.get("MÃ NHÓM VẬT TƯ")),
           "TÀI KHOẢN VẬT TƯ": cm.get("Tk_Vt", sm.get("TÀI KHOẢN VẬT TƯ")), "TÀI KHOẢN GIÁ VỐN": cm.get("Tk_Gv", sm.get("TÀI KHOẢN GIÁ VỐN")),
           "TÀI KHOẢN DOANH THU": cm.get("Tk_Dt", sm.get("TÀI KHOẢN DOANH THU")), "TÀI KHOẢN CHIẾT KHẤU": cm.get("Tk_Ck", sm.get("TÀI KHOẢN CHIẾT KHẤU")),
           "TÀI KHOẢN HÀNG BÁN BỊ TRẢ LẠI": cm.get("Tk_HBTL", sm.get("TÀI KHOẢN HÀNG BÁN BỊ TRẢ LẠI"))}
    pend = new_items_pending()
    for it in pend:
        d = {"MÃ VẬT TƯ": it["ma"], "TÊN VẬT TƯ": it["ten"], "ĐƠN VỊ TÍNH": it["dvt"], "GIÁ MUA": it["gia_mua"] or None,
             "THUẾ SUẤT": it["thue"], **dfl}
        ws.append([d.get(h) for h in head])
    wb.save(path); track_file(path)
    return len(pend)

def export_dmdt(path):
    """Danh mục đối tượng (nhà cung cấp) mới, đúng mẫu DMDT của 3tsoft."""
    wb, ws, head, sm = _template("mau_DMDT.xlsx"); d0 = CFG.get("dmdt") or {}
    nhom = d0.get("nhom") or sm.get("NHÓM ĐỐI TƯỢNG"); loai = d0["loai"] if "loai" in d0 else sm.get("LOẠI KHÁCH HÀNG")
    pend = new_partners_pending()
    for p in pend:
        d = {"MÃ ĐỐI TƯỢNG": p["ma"], "TÊN ĐỐI TƯỢNG": p["ten"], "ĐỊA CHỈ": p["diachi"], "MÃ SỐ THUẾ": p["mst"],
             "WEBSITE": p["website"], "EMAIL": p["email"], "ĐIỆN THOẠI": p["sdt"], "FAX": p["fax"],
             "TÀI KHOẢN NGÂN HÀNG": p["stk"], "TÊN NGÂN HÀNG": p["nganhang"], "NHÓM ĐỐI TƯỢNG": nhom, "LOẠI KHÁCH HÀNG": loai}
        ws.append([d.get(h) or None for h in head])
    wb.save(path); track_file(path)
    return len(pend)

# ---------- giá nhập gần nhất ----------
def fmt_vnd(x):
    s = f"{int(x):,}" if x == int(x) else f"{x:,.2f}".rstrip("0").rstrip(".")
    return s.replace(",", "X").replace(".", ",").replace("X", ".")

def log_price(inv, l, ma):
    """Ghi nhớ giá nhập của một dòng hàng vào mã hàng (mỗi dòng hóa đơn chỉ một bản ghi, sửa mã thì cập nhật)."""
    DB.execute("insert or replace into price_log values(?,?,?,?,?,?,?,?)",
               (f'{inv["key"]}#{l["stt"]}', ma, str(inv["ngay"])[:10], l["dgia"], l["dvt"], inv["mst"], inv["ncc"], str(inv["so"]).lstrip("0")))
    DB.commit()

def sync_price_log():
    """Bổ sung vào price_log các dòng đã có mã hàng từ trước (không ghi đè)."""
    DB.execute("insert or ignore into price_log select i.key || '#' || l.stt, l.ma_hang, substr(i.ngay, 1, 10), l.dgia, l.dvt, i.mst, i.ncc, ltrim(i.so, '0') "
               "from lines l join invoices i on i.key = l.key where l.ma_hang != '' and l.loai = 1 and l.dgia > 0")
    DB.commit()

def last_price_map(mst=None):
    """{mã hàng: (đơn giá, ĐVT, ngày hóa đơn, nhà cung cấp)} — giá của hóa đơn có ngày mới nhất."""
    sql = "select ma_hang ma, dgia, dvt, ngay, ncc from price_log where dgia > 0" + (" and mst = ?" if mst else "") + " order by ngay asc, rowid asc"
    return {r["ma"]: (r["dgia"], r["dvt"], r["ngay"], r["ncc"]) for r in DB.execute(sql, (mst,) if mst else ())}

def price_history(ma, limit=5):
    return [dict(r) for r in DB.execute("select dgia, dvt, ngay, ncc from price_log where ma_hang = ? order by ngay desc, rowid desc limit ?", (ma, limit))]

def price_text(ma, pmap, by_ma):
    p = pmap.get(ma)
    if p: return f"{fmt_vnd(p[0])}đ/{p[1]} ({_ngay(p[2])}, {p[3][:25]})"
    c = by_ma.get(ma)
    if c and c.get("gia"): return f"{fmt_vnd(c['gia'])}đ/{c['dvt']} (giá mua khai báo trong 3tsoft)"
    return "chưa có giá"

def price_delta(dgia, dvt, ma, pmap, by_ma):
    """% chênh giữa giá trên hóa đơn và giá gần nhất của mã đó (chỉ so khi cùng ĐVT). None nếu không so được."""
    p = pmap.get(ma); base, unit = (p[0], p[1]) if p else (None, None)
    if base is None and by_ma.get(ma) and by_ma[ma].get("gia"): base, unit = by_ma[ma]["gia"], by_ma[ma]["dvt"]
    if not base or norm(unit) != norm(dvt): return None
    return (dgia - base) / base * 100

def rate_of(ts):
    return _rate(ts)

def _unit(ma, dvt):
    """(khớp_đơn_vị?, hệ_số) giữa ĐVT trên hóa đơn và ĐVT của mã trong 3tsoft"""
    c = _by_ma().get(ma)
    nd = norm(dvt)
    if not c or not nd or nd == norm(c["dvt"]): return True, 1.0
    if nd in c["alt"]: return True, c["alt"][nd]
    return False, 1.0

def _code_key(mhh):
    return "#" + str(mhh).strip().lower()

def suggest(mst, ten, dvt="", mhh="", top=3):
    """Trả về (trạng thái, ma_hang, he_so, [(ma, điểm), ...]). Ưu tiên nhận theo mã hàng của NCC, rồi theo tên."""
    nn = norm(ten)
    for k in ([_code_key(mhh)] if (mhh or "").strip() else []) + [nn]:
        m = DB.execute("select ma_hang, he_so from mapping where mst=? and nname=?", (mst, k)).fetchone()
        if m:
            return "ok", m["ma_hang"], m["he_so"], [(m["ma_hang"], 100.0)]
    scored = []
    nn_n = nums(nn)
    for c in catalog():
        s = _sim(nn, c["n"])
        cn = c["nums"]
        if nn_n != cn and (nn_n or cn):
            s = min(s - 15, 80)          # khác quy cách (500ml, 25kg...) -> luôn hỏi lại
        scored.append((c["ma"], round(s, 1)))
    scored.sort(key=lambda x: -x[1])
    best = scored[:top]
    if not best: return "new", "", 1.0, []
    same_unit, he = _unit(best[0][0], dvt); he = 1.0
    if best[0][1] >= CFG["auto_threshold"] and same_unit:
        return "ok", best[0][0], he, best
    if best[0][1] >= CFG["ask_threshold"]:
        return "ask", "", he, best       # tên gần giống nhưng khác ĐVT -> hỏi lại
    return "new", "", 1.0, best

def learn(mst, ten, ma, he_so, mhh=""):
    DB.execute("insert or replace into mapping values(?,?,?,?)", (mst, norm(ten), ma, he_so))
    if (mhh or "").strip():                                  # nhớ cả theo mã của NCC lẫn theo tên
        DB.execute("insert or replace into mapping values(?,?,?,?)", (mst, _code_key(mhh), ma, he_so))
    DB.commit()

# ---------- đọc XML hóa đơn (TT78) ----------
def _ln(t): return t.split("}")[-1]
def _find(el, name):
    if el is None: return None
    for e in el.iter():
        if _ln(e.tag) == name: return e
def _txt(el, name):
    e = _find(el, name)
    return (e.text or "").strip() if e is not None else ""
def _num(s):
    try: return float(s)
    except (TypeError, ValueError): return 0.0

def parse_xml(data: bytes):
    root = ET.fromstring(data)
    nb = _find(root, "NBan")
    if nb is None:
        raise ValueError("Không phải file hóa đơn")
    inv = dict(mst=_txt(nb, "MST"), ncc=_txt(nb, "Ten"), kh=_txt(root, "KHHDon"),
               so=_txt(root, "SHDon"), ngay=_txt(root, "NLap"), tong=_num(_txt(root, "TgTTTBSo")), lines=[], warn=[])
    inv["info"] = json.dumps({"dchi": _txt(nb, "DChi"), "sdt": _txt(nb, "SDThoai"), "email": _txt(nb, "DCTDTu"), "stk": _txt(nb, "STKNHang"),
                              "nh": _txt(nb, "TNHang"), "fax": _txt(nb, "Fax"), "web": _txt(nb, "Website")}, ensure_ascii=False)
    L = inv["lines"]
    for h in root.iter():
        if _ln(h.tag) != "HHDVu": continue
        tc = _txt(h, "TChat") or "1"
        if tc == "4": continue                                   # dòng ghi chú
        sl, dg, tt, ck = _num(_txt(h, "SLuong")), _num(_txt(h, "DGia")), round(_num(_txt(h, "ThTien"))), round(_num(_txt(h, "STCKhau")))
        if ck and abs(tt + ck - sl * dg) <= 1: tt += ck          # ThTien đã trừ chiết khấu -> đưa về tiền gốc
        loai = {"2": 2, "3": 3}.get(tc, 1)                       # 1 hàng, 2 khuyến mại, 3 chiết khấu
        L.append(dict(mhh=_txt(h, "MHHDVu"), ten=_txt(h, "THHDVu"), dvt=_txt(h, "DVTinh"), sl=sl, dgia=dg, tien=abs(tt) if loai == 3 else tt,
                      tsuat=_txt(h, "TSuat"), ck=ck if loai == 1 else 0, loai=loai))
    net = (sum(l["tien"] - l["ck"] for l in L if l["loai"] == 1) + sum(l["tien"] for l in L if l["loai"] == 2)
           - sum(l["tien"] for l in L if l["loai"] == 3))
    expected, ckt = _num(_txt(root, "TgTCThue")), _num(_txt(root, "TTCKTMai"))
    over = net - expected
    if expected and abs(over) > 1:
        if over > 0 and ckt and abs(over - ckt) <= 1:            # chiết khấu cả hóa đơn chưa nằm trong các dòng
            L.append(dict(ten="Chiết khấu cả hóa đơn", dvt="", sl=0, dgia=0, tien=round(over), tsuat="", ck=0, loai=3))
        else:
            inv["warn"].append(f"Tổng tiền các dòng lệch {over:,.0f}đ so với tổng trên hóa đơn — hãy kiểm tra")
    inv["warn"] = "; ".join(inv["warn"])
    inv["key"] = f'{inv["mst"]}|{inv["kh"]}|{inv["so"].lstrip("0")}'
    return inv

def save_invoice(inv):
    if DB.execute("select 1 from invoices where key=?", (inv["key"],)).fetchone():
        return False                                                # chặn trùng
    DB.execute("insert into invoices(key,mst,ncc,kh,so,ngay,tong,warn,info) values(?,?,?,?,?,?,?,?,?)",
               (inv["key"], inv["mst"], inv["ncc"], inv["kh"], inv["so"], inv["ngay"], inv["tong"], inv["warn"], inv.get("info", "")))
    for i, l in enumerate(inv["lines"], 1):
        if l["loai"] in (1, 2): st, ma, he, _ = suggest(inv["mst"], l["ten"], l["dvt"], l.get("mhh", ""))
        else: st, ma, he = "ok", "", 1.0                            # dòng chiết khấu không cần mã hàng
        DB.execute("insert into lines(key,stt,ten,dvt,sl,dgia,tien,tsuat,ma_hang,he_so,status,tien_ck,loai,mhh) values(?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                   (inv["key"], i, l["ten"], l["dvt"], l["sl"], l["dgia"], l["tien"], l["tsuat"], ma, 1.0, st, l["ck"], l["loai"], l.get("mhh", "")))
    DB.commit()
    return True

# ---------- nhập file XML / ZIP (từ cổng thuế, tải tay, ...) ----------
def known_keys():
    return [r["key"] for r in DB.execute("select key from invoices")]

def import_files(items):
    """items: [(tên file, bytes)]. Nhận .xml và .zip (trong zip có .xml)."""
    new, errs = 0, []
    for name, data in items:
        if name.lower().endswith(".zip") or data[:2] == b"PK":
            try:
                z = zipfile.ZipFile(io.BytesIO(data))
                blobs = [(n, z.read(n)) for n in z.namelist() if n.lower().endswith(".xml")]
            except zipfile.BadZipFile:
                errs.append(f"{name}: zip lỗi"); continue
            if not blobs: errs.append(f"{name}: zip không có file XML")
        else:
            blobs = [(name, data)]
        for n, b in blobs:
            try:
                inv = parse_xml(b)
                if save_invoice(inv): new += 1; archive_xml(inv, b)
            except Exception as e:
                errs.append(f"{n}: {e}")
    return new, errs

def import_folder(folder):
    items = [(p.name, p.read_bytes()) for p in sorted(Path(folder).glob("*")) if p.suffix.lower() in (".xml", ".zip")]
    return import_files(items)

# ---------- lấy email ----------
def _decode(s):
    return "".join(t.decode(e or "utf-8", "ignore") if isinstance(t, bytes) else t for t, e in decode_header(s))

def _body_html(msg):
    out = []
    for p in msg.walk():
        if p.get_content_type() in ("text/html", "text/plain") and not p.get_filename():
            try: out.append(p.get_payload(decode=True).decode(p.get_content_charset() or "utf-8", "ignore"))
            except Exception: pass
    return "\n".join(out)

def _collect_link(msg):
    """Thư hóa đơn không đính kèm XML: ghi lại link 'Xem hóa đơn' và mã tra cứu để bạn mở/tải."""
    html = _body_html(msg)
    if not html: return
    anchors = re.findall(r'<a\b[^>]*href=["\']([^"\']+)["\'][^>]*>(.*?)</a>', html, flags=re.I | re.S)
    link = next((h for h, t in anchors if "xem" in (n := norm(re.sub(r"<[^>]+>", " ", t))) and "hoa don" in n), "")
    if not link:
        link = next((h for h, _ in anchors if re.search(r"tra.?cuu|invoice|hoadon", h, re.I)), "")
    plain = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", html))
    m = re.search(r"m[ãa]\s*(?:s[ốo]\s*)?(?:tra\s*c[ứu]u|b[ìi]\s*m[ậa]t)?\s*[:：]\s*([A-Za-z0-9]{6,})", plain, re.I)
    code = m.group(1) if m else ""
    if not link and not code: return
    mid = msg.get("Message-ID") or f'{msg.get("From")}|{msg.get("Subject")}|{msg.get("Date")}'
    DB.execute("insert or ignore into pending_links(msgid,sender,subject,ngay,link,code) values(?,?,?,?,?,?)",
               (mid, _decode(msg.get("From", "")), _decode(msg.get("Subject", "")), msg.get("Date", ""), link, code))
    DB.commit()

def out_dir():
    """Thư mục lưu các file xuất (DMDT, DMVT, phiếu nhập). Chọn trong app, mặc định là thư mục app."""
    f = BASE / "export_dir.txt"
    p = Path(f.read_text(encoding="utf-8").strip()) if f.exists() and f.read_text(encoding="utf-8").strip() else BASE
    p.mkdir(parents=True, exist_ok=True)
    return p

_MON = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
def _imap_date(d):
    return f"{d.day:02d}-{_MON[d.month - 1]}-{d.year}"          # tên tháng tiếng Anh, không phụ thuộc ngôn ngữ Windows

def mail_user():
    f = BASE / "mail_user.txt"
    return f.read_text(encoding="utf-8").strip() if f.exists() else CFG["email"]["user"]

def mail_password(u):
    """Mật khẩu ứng dụng: biến môi trường MAIL_PASS, hoặc Windows Credential Manager, hoặc config.json."""
    pw = os.environ.get("MAIL_PASS")
    if not pw:
        try:
            import keyring
            pw = keyring.get_password("hddt_mail", u)
        except Exception:
            pw = None
    return (pw or CFG["email"].get("password", "")).replace(" ", "")

def _mail_connect():
    u = mail_user()
    M = imaplib.IMAP4_SSL(CFG["email"]["host"])
    M.login(u, mail_password(u))
    return M

def test_mail():
    """Kiểm tra đăng nhập. Trả về số thư trong hộp thư đến."""
    M = _mail_connect()
    typ, cnt = M.select(CFG["email"].get("folder", "INBOX"), readonly=True)
    M.logout()
    return int(cnt[0])

def fetch_mail(rescan=False, since=None, before=None):
    """Chỉ ĐỌC thư (không xóa, không đánh dấu đã đọc). Thư đã xử lý được nhớ để lần sau bỏ qua."""
    c = CFG["email"]
    M = _mail_connect()
    M.select(c.get("folder", "INBOX"), readonly=True)
    vv = ((M.response("UIDVALIDITY")[1] or [b"0"])[0] or b"0").decode()
    if rescan: DB.execute("delete from seen_uid"); DB.commit()
    d1 = since or (datetime.date.today() - datetime.timedelta(days=c.get("days", 30)))
    crit = ["SINCE", _imap_date(d1)]
    if before: crit += ["BEFORE", _imap_date(before + datetime.timedelta(days=1))]     # BEFORE không gồm ngày đó nên cộng thêm 1
    _, ids = M.uid("search", None, *crit)
    new, errs = 0, []
    for i in ids[0].split():
        tag = f"{vv}:{i.decode()}"
        if DB.execute("select 1 from seen_uid where k=?", (tag,)).fetchone(): continue
        _, d = M.uid("fetch", i, "(BODY.PEEK[])")
        if not d or not isinstance(d[0], tuple): continue
        msg = email.message_from_bytes(d[0][1])
        got = False
        for part in msg.walk():
            fn = part.get_filename()
            if not fn: continue
            fn = _decode(fn)
            blobs = []
            data = part.get_payload(decode=True) or b""
            if fn.lower().endswith(".xml"):
                blobs.append((fn, data))
            elif fn.lower().endswith(".zip"):
                try:
                    z = zipfile.ZipFile(io.BytesIO(data))
                    blobs += [(n, z.read(n)) for n in z.namelist() if n.lower().endswith(".xml")]
                except zipfile.BadZipFile:
                    errs.append(f"{fn}: zip lỗi")
            got = got or bool(blobs)
            for name, b in blobs:
                try:
                    inv = parse_xml(b)
                    if save_invoice(inv):
                        new += 1
                        archive_xml(inv, b)
                except Exception as e:
                    errs.append(f"{name}: {e}")
        if not got:
            try: _collect_link(msg)
            except Exception as e: errs.append(f"Thư '{msg.get('Subject', '')[:40]}': {e}")
        DB.execute("insert or ignore into seen_uid values(?)", (tag,)); DB.commit()
    M.logout()
    return new, errs

# ---------- xuất Excel đúng mẫu phiếu nhập PNMH của 3tsoft ----------
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

def _s(v):
    return str(int(v)) if isinstance(v, float) and v == int(v) else str(v or "").strip()

@lru_cache(maxsize=1)
def _partner_file():
    """(theo MST, tập mã, theo tên, [(mã, tên, MST)]) đọc từ danh mục đối tượng xuất từ 3tsoft (nếu có cấu hình).
    File của 3tsoft có 2 dòng tiêu đề: 'Đối tượng (Mã, Tên, Địa chỉ) | Mã số thuế | Mã nhóm ...'."""
    empty = ({}, set(), {}, [])
    f = CFG.get("doituong_file") or ""
    p = BASE / f if f else None
    if not p or not p.exists(): return empty
    rows = _read_rows(p, 1)
    pre = (CFG.get("dmdt") or {}).get("tien_to", "")
    for hi, r in enumerate(rows[:20]):
        hd = [norm(x).replace(" ", "") for x in r]
        if "masothue" in hd or "mst" in hd: break
    else:
        return empty
    ti = hd.index("masothue") if "masothue" in hd else hd.index("mst")
    mi = next((i for i, h in enumerate(hd) if h in ("madoituong", "madt", "makh", "ma")), None)
    if mi is None: mi = next((i for i, h in enumerate(hd) if h == "doituong"), 0)
    ni, start = mi + 1, hi + 1
    nxt = [norm(x).replace(" ", "") for x in rows[hi + 1]] if hi + 1 < len(rows) else []
    if "ten" in nxt:
        ni, start = nxt.index("ten"), hi + 2
        if "ma" in nxt: mi = nxt.index("ma")
    by, codes, by_name, names = {}, set(), {}, []
    def put(d, key, ma):                                   # trùng thì ưu tiên mã nhà cung cấp (tiền tố cấu hình)
        if key not in d or (pre and ma.startswith(pre) and not d[key].startswith(pre)): d[key] = ma
    for r in rows[start:]:
        ma = _s(r[mi]) if mi < len(r) else ""
        if not ma: continue
        ten = _s(r[ni]) if ni < len(r) else ""
        t = re.sub(r"\s", "", _s(r[ti])) if ti < len(r) else ""
        codes.add(ma); names.append((ma, ten, t))
        if ten: put(by_name, norm(ten), ma)
        if t: put(by, t, ma); put(by, t.split("-")[0], ma)
    return by, codes, by_name, names

def partner_candidates(ten, top=3):
    """Các đối tượng đang có trong 3tsoft có tên gần giống nhất (để chọn thay vì tạo trùng)."""
    nt = norm(ten)
    sc = [(ma, t, mst, round(_sim(nt, norm(t)), 1)) for ma, t, mst in _partner_file()[3]]
    return sorted(sc, key=lambda x: -x[3])[:top]

def ma_ncc(mst, ten=""):
    mst = (mst or "").strip()
    r = DB.execute("select ma_ncc from suppliers where mst=?", (mst,)).fetchone()
    if r and r["ma_ncc"]: return r["ma_ncc"]
    by, _, by_name, _n = _partner_file()
    m = by.get(mst) or by.get(mst.split("-")[0]) or (by_name.get(norm(ten)) if ten else None)
    if m: return m
    r = DB.execute("select ma from new_partners where mst=?", (mst,)).fetchone()
    return r["ma"] if r else ""

def new_partners_pending():
    by, codes, *_ = _partner_file()
    return [dict(r) for r in DB.execute("select * from new_partners order by rowid") if r["ma"] not in codes and r["mst"] not in by]

def next_partner_code():
    d = CFG.get("dmdt") or {}
    pre, w = d.get("tien_to", "CC"), d.get("do_dai_so", 3)
    codes = set(_partner_file()[1]) | {r[0] for r in DB.execute("select ma from new_partners")} | {r[0] for r in DB.execute("select ma_ncc from suppliers")}
    n = max([int(m[1]) for c in codes if (m := re.fullmatch(re.escape(pre) + r"(\d+)", c or ""))] or [0])
    return f"{pre}{str(n + 1).zfill(w)}"

def add_new_partner(ma, ten, mst, info):
    ma, ten, mst = (ma or "").strip(), (ten or "").strip(), (mst or "").strip()
    if not ma or not ten or not mst: return "Cần nhập đủ mã đối tượng, tên và mã số thuế"
    used = set(_partner_file()[1]) | {r[0] for r in DB.execute("select ma from new_partners")} | {r[0] for r in DB.execute("select ma_ncc from suppliers")}
    if ma.lower() in {u.lower() for u in used if u}: return f"Mã {ma} đã có, hãy đổi mã khác"
    if ma_ncc(mst): return f"MST {mst} đã có đối tượng {ma_ncc(mst)}"
    DB.execute("insert into new_partners values(?,?,?,?,?,?,?,?,?,?)",
               (ma, ten, mst, info.get("diachi", ""), info.get("email", ""), info.get("sdt", ""), info.get("fax", ""),
                info.get("website", ""), info.get("stk", ""), info.get("nganhang", "")))
    DB.execute("insert or replace into suppliers values(?,?)", (mst, ma)); DB.commit()
    return ""

def set_ma_ncc(mst, code):
    DB.execute("insert or replace into suppliers values(?,?)", (mst, code.strip())); DB.commit()

def _next_so_ct():
    e = CFG["export"]
    r = DB.execute("select v from meta where k='so_ct'").fetchone()
    n = r["v"] if r else e["so_chung_tu_bat_dau"]
    DB.execute("insert or replace into meta values('so_ct',?)", (n + 1,))
    return e["tien_to_chung_tu"] + str(n).zfill(e["do_dai_so_chung_tu"])

def _ngay(s):
    try: return datetime.datetime.strptime(s[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
    except ValueError: return s

def _rate(ts):
    m = re.search(r"\d+(?:[.,]\d+)?", ts or "")
    return float(m.group().replace(",", ".")) if m else 0.0

def split_by_vat(lines):
    """Mỗi mức thuế suất của hàng hóa = 1 phiếu nhập."""
    groups = {}
    for l in lines:
        if l["loai"] == 1: groups.setdefault(_rate(l["tsuat"]), []).append(l)
    if not groups:
        for l in lines:
            if l["loai"] == 2: groups.setdefault(_rate(l["tsuat"]), []).append(l)
    else:
        first = next(iter(groups))
        groups[first] += [l for l in lines if l["loai"] == 2]      # hàng khuyến mại: nhập giá 0 vào phiếu đầu
    return groups

def _spread(amount, weights):
    """Chia amount theo tỷ lệ weights (dict), phần dư dồn vào phần tử cuối."""
    tot, out, given, keys = sum(weights.values()), {}, 0, list(weights)
    for i, k in enumerate(keys):
        out[k] = round(amount * weights[k] / tot) if i < len(keys) - 1 and tot else amount - given
        given += out[k]
    return out

def hoa_hong(lines, groups):
    """Gom chiết khấu và khuyến mại của hóa đơn theo từng phiếu. Trả về ({rate: số tiền}, {rate: [ghi chú]})."""
    hh = {r: 0 for r in groups}; notes = {r: [] for r in groups}
    first = next(iter(groups))
    gross = {r: sum(l["tien"] for l in g if l["loai"] == 1) for r, g in groups.items()}
    for l in lines:
        r = _rate(l["tsuat"])
        if l["loai"] == 1 and l["tien_ck"]:
            hh[r] += l["tien_ck"]; notes[r].append(f'CK dòng {l["ten"]}: {l["tien_ck"]:,.0f}')
        elif l["loai"] == 3:
            parts = {r: l["tien"]} if r in groups else _spread(l["tien"], gross)
            for rr, v in parts.items(): hh[rr] += v; notes[rr].append(f'{l["ten"]}: {v:,.0f}')
        elif l["loai"] == 2 and l["tien"]:      # KM có giá trị trên HĐ nhưng nhập giá 0 -> trừ vào hoa hồng cho cân
            hh[first] -= l["tien"]
            notes[first].append(f'KM {l["ten"]} nhập giá 0 (giá trị trên HĐ {l["tien"]:,.0f}): -{l["tien"]:,.0f}')
    return hh, notes

def export_excel(keys, path):
    e = CFG["export"]
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Sheet1"
    top = {"A": "NGÀY GHI SỔ", "B": "SỐ CHỨNG TỪ", "C": "HÓA ĐƠN", "F": "BỘ PHẬN", "G": "HỢP ĐỒNG", "H": "ĐỐI TƯỢNG",
           "I": "DIỄN GIẢI", "J": "MÃ NHẬP XUẤT", "K": "KHO NHẬP", "L": "MÃ VẬT TƯ", "M": "ĐƠN VỊ TÍNH",
           "N": "MÃ TIỀN TỆ", "O": "TỶ GIÁ", "P": "SỐ LƯỢNG", "Q": "ĐƠN GIÁ", "S": "THÀNH TIỀN", "U": "THUẾ GTGT",
           "X": "THUẾ NHẬP KHẨU", "Y": "CHI PHÍ"}
    sub = {"C": "NGÀY", "D": "SỐ", "E": "KÝ HIỆU", "Q": "NGUYÊN TỆ", "R": "THÀNH TIỀN", "S": "NGUYÊN TỆ",
           "T": "THÀNH TIỀN", "U": "%", "V": "NGUYÊN TỆ", "W": "THÀNH TIỀN", "Y": "NGUYÊN TỆ", "Z": "THÀNH TIỀN"}
    for c, v in top.items(): ws[c + "1"] = v
    for c, v in sub.items(): ws[c + "2"] = v
    for rng in ["C1:E1", "Q1:R1", "S1:T1", "U1:W1", "Y1:Z1"]: ws.merge_cells(rng)
    for c in "ABFGHIJKLMNOPX": ws.merge_cells(f"{c}1:{c}2")
    thin = Side(style="thin"); fill = PatternFill("solid", fgColor="DDEBF7")
    for row in ws.iter_rows(min_row=1, max_row=2, max_col=26):
        for c in row:
            c.font = Font(bold=True); c.fill = fill; c.border = Border(thin, thin, thin, thin)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    today = datetime.date.today()
    for k in keys:
        inv = DB.execute("select * from invoices where key=?", (k,)).fetchone()
        lines = [dict(l) for l in DB.execute("select * from lines where key=? order by stt", (k,))]
        groups = split_by_vat(lines)
        if not groups: continue
        for l in lines:                                     # nhớ giá nhập vào từng mã hàng
            if l["loai"] == 1 and l["ma_hang"]: log_price(inv, l, l["ma_hang"])
        hh, notes = hoa_hong(lines, groups)
        for rate, grp in groups.items():
            so_ct = _next_so_ct()
            dien_giai = f'Mua hàng {inv["ncc"]} HĐ {inv["so"]}' + (f" (VAT {rate:g}%)" if len(groups) > 1 else "")
            gross = sum(l["tien"] for l in grp if l["loai"] == 1)
            ck = hh[rate]                                   # tổng chiết khấu của phiếu -> 1 dòng "Chiết khấu" âm
            thue_goods = round(gross * rate / 100)
            thue = _spread(thue_goods, {i: l["tien"] for i, l in enumerate(grp) if l["loai"] == 1})
            thue_ck = round((gross - ck) * rate / 100) - thue_goods      # thuế sau chiết khấu: tổng phiếu khớp hóa đơn
            for i, l in enumerate(grp):
                km = l["loai"] == 2
                dg, tien, th = (0, 0, 0) if km else (round(l["dgia"], 2), l["tien"], thue[i])
                ws.append([today, so_ct, _ngay(inv["ngay"]), inv["so"].lstrip("0").zfill(7), inv["kh"], None, None,
                           ma_ncc(inv["mst"], inv["ncc"]), dien_giai, e["ma_nhap_xuat"], e["kho_nhap"], l["ma_hang"],
                           l["dvt"], e["ma_tien_te"], 1, l["sl"], dg, dg,
                           tien, tien, rate, th, th, None, None, None])
                ws.cell(ws.max_row, 1).number_format = "dd/mm/yyyy"
            if ck and e.get("ma_hang_chiet_khau"):
                mck = e["ma_hang_chiet_khau"]
                ws.append([today, so_ct, _ngay(inv["ngay"]), inv["so"].lstrip("0").zfill(7), inv["kh"], None, None,
                           ma_ncc(inv["mst"], inv["ncc"]), dien_giai, e["ma_nhap_xuat"], e["kho_nhap"], mck,
                           _by_ma().get(mck, {}).get("dvt", ""), e["ma_tien_te"], 1, 1, -ck, -ck,
                           -ck, -ck, rate, thue_ck, thue_ck, None, None, None])
                ws.cell(ws.max_row, 1).number_format = "dd/mm/yyyy"
        DB.execute("update invoices set exported=1 where key=?", (k,))
    DB.commit()
    for i, w in zip("ABCDEHILM", [12, 12, 12, 10, 10, 12, 34, 14, 8]): ws.column_dimensions[i].width = w
    wb.save(path); track_file(path)


# ---------- tên file, nhóm file theo người bán + ngày, tự xóa file cũ ----------
_STOP = {"cong", "ty", "tnhh", "cp", "co", "phan", "mtv", "tm", "dv", "sx", "thuong", "mai", "dich", "vu", "san", "xuat", "xnk",
         "va", "bi", "khau", "nhap", "dau", "tu"}

def short_name(ncc, n=None):
    """2-3 chữ cuối của tên công ty (bỏ chữ chung chung như TNHH, THƯƠNG MẠI, SẢN XUẤT ở đầu cụm)."""
    n = n or CFG.get("so_chu_ten_file", 3)
    words = [w for w in re.sub(r"[&,.;:()/\\\-]+", " ", str(ncc)).split() if w]
    last = words[-n:] if len(words) >= n else words
    if len(last) > 2 and norm(last[0]) in _STOP: last = last[1:]
    name = re.sub(r'[\\/:*?"<>|]+', "", " ".join(last)).strip()
    return name or "hoadon"

def _unique(p):
    p = Path(p); q, i = p, 2
    while q.exists():
        q = p.with_name(f"{p.stem}_{i}{p.suffix}"); i += 1
    return q

def track_file(path):
    DB.execute("insert or replace into exported_files values(?,?)", (str(path), datetime.datetime.now().isoformat(timespec="seconds")))
    DB.commit()

def cleanup_exports(days=None):
    """Chỉ xóa các file DO APP TẠO RA (đã ghi nhớ đường dẫn) và cũ hơn số ngày quy định. Không đụng file khác trong thư mục."""
    days = days or CFG.get("giu_file_ngay", 30)
    cutoff = (datetime.datetime.now() - datetime.timedelta(days=days)).isoformat(timespec="seconds")
    n = 0
    for r in DB.execute("select path from exported_files where created < ?", (cutoff,)).fetchall():
        try:
            if Path(r["path"]).exists(): Path(r["path"]).unlink(); n += 1
        except OSError:
            continue
        DB.execute("delete from exported_files where path = ?", (r["path"],))
    DB.commit()
    return n

def export_grouped(keys, folder, gop=False):
    """Mỗi file = một người bán + một ngày hóa đơn, đặt tên '<2-3 chữ cuối tên công ty>_<dd-mm-yyyy>.xlsx'.
    gop=True: gộp tất cả vào một file. Trả về [(đường dẫn, [khóa hóa đơn])]."""
    folder = Path(folder); folder.mkdir(parents=True, exist_ok=True)
    if gop:
        p = _unique(folder / f"phieunhap_{datetime.datetime.now():%Y%m%d_%H%M}.xlsx"); export_excel(keys, p); return [(p, list(keys))]
    groups = collections.OrderedDict()
    for k in keys:
        r = DB.execute("select mst, ngay from invoices where key=?", (k,)).fetchone()
        groups.setdefault((r["mst"], str(r["ngay"])[:10]), []).append(k)
    out = []
    for (mst, ngay), ks in groups.items():
        ncc = DB.execute("select ncc from invoices where key=?", (ks[0],)).fetchone()["ncc"]
        p = _unique(folder / f"{short_name(ncc)}_{_ngay(ngay).replace('/', '-')}.xlsx")
        export_excel(ks, p); out.append((p, ks))
    return out


# ---------- lưu hóa đơn gốc, nhật ký, lịch tuần ----------
def kv_get(k, default=None):
    r = DB.execute("select v from kv where k=?", (k,)).fetchone()
    return r["v"] if r else default

def kv_set(k, v):
    DB.execute("insert or replace into kv values(?,?)", (k, str(v))); DB.commit()

def archive_xml(inv, data):
    """Lưu XML gốc: <thư mục>/<yyyy-mm>/<yyyy-mm-dd>_<tên công ty rút gọn>_<số HĐ>.xml (ngày trước, công ty sau, xếp theo ngày)."""
    base = Path(CFG.get("thu_muc_luu_hoa_don") or (BASE / "hoadon_xml"))
    ngay = str(inv["ngay"])[:10] or "0000-00-00"
    d = base / ngay[:7]; d.mkdir(parents=True, exist_ok=True)
    p = _unique(d / f'{ngay}_{short_name(inv["ncc"])}_{str(inv["so"]).lstrip("0")}.xml')
    p.write_bytes(data)
    return p

def week_of_month(d):
    return (d.day - 1) // 7 + 1                     # tuần 3 = ngày 15 đến 21

def gdt_due(today=None):
    """Đã đến hạn đối chiếu cổng thuế tháng này mà chưa làm? (từ tuần 3 trở đi)"""
    t = today or datetime.date.today()
    return week_of_month(t) >= 3 and not kv_get(f"gdt_done_{t:%Y-%m}")
