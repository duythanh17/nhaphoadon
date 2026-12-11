"""Mở Edge/Chrome cho BẠN thao tác trên cổng thuế. App KHÔNG gửi yêu cầu nào tới cổng thuế.
App chỉ: (1) đọc danh sách hóa đơn mà trang web hiển thị cho bạn, (2) lưu các file XML do chính bạn bấm tải,
(3) đối chiếu và báo còn thiếu hóa đơn nào."""
import argparse, io, json, os, sys, time, zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

OUT = Path(__file__).parent / "inbox" / "gdt"
PORTAL = "https://hoadondientu.gdt.gov.vn/"

def log(*a): print(*a, flush=True)

def key_of(it):
    return f'{it.get("nbmst")}|{it.get("khhdon")}|{str(it.get("shdon")).lstrip("0")}'

def xml_key(data):
    """Khóa hóa đơn (MST|ký hiệu|số) đọc từ nội dung file XML hoặc ZIP."""
    try:
        if data[:2] == b"PK":
            z = zipfile.ZipFile(io.BytesIO(data))
            data = next(z.read(n) for n in z.namelist() if n.lower().endswith(".xml"))
        root = ET.fromstring(data)
        tag = lambda e: e.tag.split("}")[-1]
        first = lambda el, t: next(((e.text or "").strip() for e in el.iter() if tag(e) == t), "")
        nb = next(e for e in root.iter() if tag(e) == "NBan")
        return f'{first(nb, "MST")}|{first(root, "KHHDon")}|{first(root, "SHDon").lstrip("0")}'
    except Exception:
        return None

def on_list(j, S):
    """Danh sách hóa đơn mà trang web vừa hiển thị cho bạn."""
    items = j.get("datas") or []
    S["lists"] += 1
    new = []
    for it in items:
        k = key_of(it)
        if k in S["items"]: continue
        S["items"][k] = it
        d = str(it.get("tdlap") or "")[:10]
        if d: S["dmin"], S["dmax"] = min(S["dmin"] or d, d), max(S["dmax"], d)
        if k in S["known"]: S["skipped"] += 1
        elif k not in S["got"]: S["need"].add(k); new.append(it)
    log(f"Danh sách trên màn hình: {len(items)} hóa đơn" + (f" (tổng {j['total']})" if j.get("total") else "")
        + f" — cần tải XML cho {len(S['need'])} hóa đơn chưa có trong app.")
    if new:
        log("Bấm nút tải XML ở từng dòng sau (app tự lưu): " + "; ".join(f'HĐ {i.get("shdon")} – {i.get("nbten", "")}' for i in new[:40]))

def register_file(path, S):
    p = Path(path)
    k = xml_key(p.read_bytes())
    if k:                                                 # đặt tên theo hóa đơn để file sau không đè file trước
        p = p.replace(p.with_name(k.replace("|", "_") + (p.suffix or ".zip")))
        S["got"].add(k); S["need"].discard(k); S["saved"] += 1
        so = k.split("|")[-1]
        log(f"Đã lưu HĐ {so}. Còn thiếu {len(S['need'])} hóa đơn.")
    else:
        p = p.replace(p.with_name(p.name.replace("_tmp_", "file_", 1)))
        log(f"Đã lưu file {p.name} (không đọc được dạng hóa đơn XML).")

def autofill(page, user, pw):
    """Điền sẵn tên đăng nhập + mật khẩu. KHÔNG bấm đăng nhập: captcha do bạn nhập."""
    try:
        page.get_by_text("Đăng nhập", exact=True).first.click(timeout=15000)
    except Exception:
        pass
    try:
        pwd = page.locator("input[type=password]:visible").first
        pwd.wait_for(timeout=15000)
        pwd.locator("xpath=preceding::input[not(@type='hidden') and not(@type='password')][1]").fill(user)
        pwd.fill(pw)
        log("Đã điền sẵn tên đăng nhập và mật khẩu.")
    except Exception as e:
        log(f"Không tự điền được ({type(e).__name__}) — bạn nhập tay.")

def main():
    try: sys.stdout.reconfigure(encoding="utf-8")
    except Exception: pass
    ap = argparse.ArgumentParser(); ap.add_argument("--known", default=""); a = ap.parse_args()
    known = set(Path(a.known).read_text(encoding="utf-8").split("\n")) if a.known and Path(a.known).exists() else set()
    user, pw = os.environ.get("GDT_USER", ""), os.environ.get("GDT_PASS", "")
    OUT.mkdir(parents=True, exist_ok=True)
    S = {"known": known, "items": {}, "need": set(), "got": set(), "skipped": 0, "lists": 0, "saved": 0, "queue": [], "dmin": "", "dmax": ""}
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        browser = None
        for ch in ("msedge", "chrome"):
            try: browser = p.chromium.launch(channel=ch, headless=False); break
            except Exception: continue
        if not browser:
            log("LỖI: không mở được Microsoft Edge hoặc Google Chrome"); sys.exit(1)
        ctx = browser.new_context(accept_downloads=True); page = ctx.new_page()

        def on_resp(r):                                    # chỉ ĐỌC dữ liệu trang web đã nhận, không gửi gì thêm
            if "/invoices/purchase" not in r.url or r.status != 200: return
            try:
                j = r.json()
                if isinstance(j, dict) and "datas" in j: S["queue"].append(j)
            except Exception:
                pass
        def on_dl(d):                                      # file do chính bạn bấm tải
            try:
                path = OUT / f"_tmp_{int(time.time() * 1000)}_{d.suggested_filename}"   # cổng đặt mọi file là invoice.zip
                d.save_as(path); S["queue"].append(("file", path))
            except Exception as e:
                log(f"Không lưu được file tải: {e}")
        ctx.on("response", on_resp)
        ctx.on("page", lambda pg: pg.on("download", on_dl)); page.on("download", on_dl)

        page.goto(PORTAL)
        if user and pw: autofill(page, user, pw)
        log("BƯỚC 1: đăng nhập cổng thuế (nhập captcha).")
        log("BƯỚC 2: vào Hóa đơn mua vào, chọn ngày, nhập captcha, bấm Tìm kiếm.")
        log("BƯỚC 3: bấm nút tải XML ở từng hóa đơn — app tự lưu và báo còn thiếu hóa đơn nào.")
        log("BƯỚC 4: xong thì ĐÓNG cửa sổ trình duyệt để app nhập hóa đơn vào danh sách.")
        t0 = beat = time.time()
        while time.time() - t0 < 3600:
            live = [pg for pg in ctx.pages if not pg.is_closed()]
            if not live: break
            try: live[0].wait_for_timeout(700)
            except Exception: break
            while S["queue"]:
                ev = S["queue"].pop(0)
                try:
                    if isinstance(ev, tuple): register_file(ev[1], S)
                    else: on_list(ev, S)
                except Exception as e:
                    log(f"Lỗi khi xử lý: {type(e).__name__}: {e}")
            if time.time() - beat > 60:
                beat = time.time()
                log(f"Đang chờ... còn thiếu {len(S['need'])} hóa đơn." if S["lists"] else "Đang chờ bạn vào Hóa đơn mua vào và bấm Tìm kiếm...")
        try: browser.close()
        except Exception: pass
    missing = [f'Chưa có XML: HĐ {S["items"][k].get("shdon")} ({S["items"][k].get("nbten", "")})' for k in sorted(S["need"])]
    res = {"listed": len(S["items"]), "downloaded": S["saved"], "skipped": S["skipped"], "errors": missing[:40], "tu": S["dmin"], "den": S["dmax"]}
    log("RESULT " + json.dumps(res, ensure_ascii=False))

if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        log(f"LỖI: {type(e).__name__}: {e}")
        sys.exit(3)
