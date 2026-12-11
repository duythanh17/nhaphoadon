"""Chạy mỗi tuần (Windows Task Scheduler): quét email thư mới, nhập hóa đơn, ghi nhật ký.
Tuần thứ 3 của tháng (ngày 15–21) nhắc đối chiếu với cổng thuế (cổng cần bạn tự đăng nhập + captcha nên không chạy ngầm được).
Thư đã quét được nhớ (bảng seen_uid) nên không quét lại."""
import datetime, sys
from core import *

def _notify(title, text):
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, text, title, 0x40 | 0x1000)       # hộp thoại thông báo trên Windows
    except Exception:
        print(f"[{title}] {text}")

def run(today=None, notify=True):
    today = today or datetime.date.today()
    last = kv_get("last_auto_run")
    # lùi 3 ngày cho chắc; thư đã quét sẽ tự bị bỏ qua nên không bị trùng
    since = (datetime.date.fromisoformat(last) - datetime.timedelta(days=3)) if last else today - datetime.timedelta(days=CFG["email"].get("days", 30))
    new, errs, fatal = 0, [], ""
    try:
        new, errs = fetch_mail(False, since, today)
        kv_set("last_auto_run", today.isoformat())                              # chỉ ghi nhận khi quét thành công
    except Exception as e:
        fatal = f"{type(e).__name__}: {e}"
    links = DB.execute("select count(*) from pending_links where hidden=0").fetchone()[0]
    due = gdt_due(today) and week_of_month(today) == 3
    lines = []
    if fatal: lines.append(f"Không quét được email: {fatal}")
    else: lines.append(f"Đã quét email từ {since:%d/%m/%Y}: {new} hóa đơn mới" + (f", {links} thư hóa đơn gửi bằng link chưa có XML" if links else "") + ".")
    if errs: lines.append(f"{len(errs)} cảnh báo khi đọc thư (xem trong ứng dụng).")
    if due: lines.append("📌 Tuần này cần ĐỐI CHIẾU với cổng thuế: mở ứng dụng → Cổng thuế → Lấy từ cổng thuế.")
    DB.execute("insert into auto_log values(?,?,?,?,?)", (datetime.datetime.now().isoformat(timespec="seconds"), new, links, fatal or "; ".join(errs[:5]), " | ".join(lines)))
    DB.commit()
    msg = "\n".join(lines)
    if notify and (new or fatal or due): _notify("Hóa đơn → 3tsoft", msg + "\n\nMở ứng dụng để xác nhận mã hàng và xuất phiếu nhập." if new else msg)
    print(msg)
    return msg

if __name__ == "__main__":
    run()
