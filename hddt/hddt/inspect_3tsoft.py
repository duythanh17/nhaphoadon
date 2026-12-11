"""Dò các ô và nút trên màn hình 3tsoft để chuẩn bị cho việc tự động bấm nhập Excel.
Cách dùng: mở 3tsoft → Trợ giúp → 4. Cập nhật dữ liệu từ Excel (để cửa sổ đó MỞ) → chạy file này.
Kết quả ghi vào inspect_3tsoft.txt — bạn gửi file đó cho người hỗ trợ. File này KHÔNG bấm gì, chỉ đọc cấu trúc cửa sổ."""
import sys
from pathlib import Path

def dump(w, f, depth=0, maxdepth=8):
    try:
        info = w.element_info
        f.write("  " * depth + f"{w.friendly_class_name()} | '{w.window_text()}' | {w.rectangle()} | "
                f"class={getattr(info, 'class_name', '')} | id={getattr(info, 'control_id', '')}\n")
    except Exception as e:
        f.write("  " * depth + f"(không đọc được: {e})\n")
    if depth < maxdepth:
        try:
            for c in w.children(): dump(c, f, depth + 1, maxdepth)
        except Exception:
            pass

def main():
    try:
        from pywinauto import Desktop
    except ImportError:
        print("Chưa cài pywinauto. Chạy: py -m pip install pywinauto"); sys.exit(1)
    out = Path(__file__).parent / "inspect_3tsoft.txt"
    found = 0
    with open(out, "w", encoding="utf-8") as f:
        for backend in ("win32", "uia"):
            f.write(f"\n######## backend = {backend}\n")
            try:
                wins = Desktop(backend=backend).windows()
            except Exception as e:
                f.write(f"lỗi: {e}\n"); continue
            for w in wins:
                try: title = w.window_text()
                except Exception: continue
                if "3tsoft" in title.lower() or "nhân phúc" in title.lower() or "cập nhật" in title.lower():
                    found += 1
                    f.write(f"\n==== CỬA SỔ: '{title}' ====\n")
                    dump(w, f)
    print(f"Đã ghi {out} ({found} cửa sổ). Hãy gửi file này." if found else
          "Không thấy cửa sổ 3tsoft. Hãy mở 3tsoft và hộp thoại 'Cập nhật dữ liệu từ Excel' rồi chạy lại.")

if __name__ == "__main__":
    main()
