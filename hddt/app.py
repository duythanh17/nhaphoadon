import subprocess, sys
import streamlit as st
from core import *

st.set_page_config(page_title="Hóa đơn → 3tsoft", layout="wide")
st.title("Hóa đơn điện tử → Phiếu nhập kho 3tsoft")
cat = catalog()
sync_price_log()
by_ma = {c["ma"]: c for c in cat}
pm_all = last_price_map()
def _lab(c):
    t = f'{c["ma"]} | {c["ten"]} | {c["dvt"]}'
    p = pm_all.get(c["ma"])
    if p: return t + f' | Giá cuối: {fmt_vnd(p[0])}đ/{p[1]} ({p[2][8:10]}/{p[2][5:7]})'
    return t + (f' | Giá 3tsoft: {fmt_vnd(c["gia"])}đ' if c.get("gia") else "")
labels = {c["ma"]: _lab(c) for c in cat}
if not cat:
    st.warning("Chưa có danh mục hàng. Xuất danh mục từ 3tsoft, đặt cạnh app và sửa 'catalog_file' trong config.json.")

_n_old = cleanup_exports()
if _n_old: st.toast(f"Đã tự xóa {_n_old} file xuất cũ hơn {CFG.get('giu_file_ngay', 30)} ngày")
if st.session_state.get("flash"):
    st.success(st.session_state.pop("flash"))
if st.session_state.get("last_export"):
    with st.container(border=True):
        st.success("✅ Đã lưu file phiếu nhập. Dán đường dẫn vào ô chọn file của 3tsoft:")
        for _p in st.session_state["last_export"]: st.code(_p, language=None)
        b1, b2 = st.columns(2)
        if b1.button("📂 Mở thư mục chứa file"):
            try: os.startfile(str(out_dir()))
            except Exception: st.info(f"Thư mục: {out_dir()}")
        if b2.button("Đóng thông báo"):
            st.session_state.pop("last_export"); st.rerun()
        st.caption(f"File do app tạo sẽ tự xóa sau {CFG.get('giu_file_ngay', 30)} ngày.")
if gdt_due():
    st.warning("📌 Đã đến kỳ đối chiếu với cổng thuế tháng này (từ tuần 3). Mở mục 🏛 Cổng thuế ở thanh bên → Lấy từ cổng thuế, tìm kiếm cả tháng để dò hóa đơn còn sót.")
st.session_state.setdefault("open_keys", set())

# ---------- cổng thuế (phương án phụ) ----------
def gdt_creds():
    f = BASE / "gdt_user.txt"
    u = f.read_text(encoding="utf-8").strip() if f.exists() else ""
    p = ""
    if u:
        try:
            import keyring
            p = keyring.get_password("hddt_gdt", u) or ""
        except Exception:
            pass
    return u, p

def run_gdt():
    (BASE / "inbox").mkdir(exist_ok=True)
    kf = BASE / "inbox" / "known_keys.txt"
    kf.write_text("\n".join(known_keys()), encoding="utf-8")
    u, p = gdt_creds()
    box = st.status("Đang mở cổng thuế — làm theo các bước bên dưới, xong thì đóng cửa sổ trình duyệt", expanded=True)
    proc = subprocess.Popen([sys.executable, str(BASE / "gdt_fetch.py"), "--known", str(kf)], stdout=subprocess.PIPE,
                            stderr=subprocess.STDOUT, text=True, encoding="utf-8",
                            env={**os.environ, "PYTHONIOENCODING": "utf-8", "GDT_USER": u, "GDT_PASS": p})
    res = None
    for line in proc.stdout:
        line = line.rstrip()
        if line.startswith("RESULT "): res = json.loads(line[7:])
        elif line: box.write(line)
    proc.wait()
    new, errs = import_folder(BASE / "inbox" / "gdt")
    if res is None:
        box.update(label="Không chạy được — xem thông báo lỗi ở trên", state="error"); return
    ym = datetime.date.today().strftime("%Y-%m")
    DB.execute("insert into gdt_check values(?,?,?,?,?,?,?)", (datetime.datetime.now().isoformat(timespec="seconds"), ym, res["listed"],
               res["downloaded"], res.get("tu", ""), res.get("den", ""), json.dumps(res["errors"], ensure_ascii=False))); DB.commit()
    if res["listed"]: kv_set(f"gdt_done_{ym}", "1")                       # đã đối chiếu tháng này
    box.update(label=f"Xong: danh sách có {res['listed']} hóa đơn, bạn đã tải {res['downloaded']} XML, đã có sẵn {res['skipped']}, còn thiếu {len(res['errors'])}; thêm vào app {new}", state="complete")
    for e in res["errors"] + errs: st.caption(f"⚠ {e}")

# ---------- thanh bên ----------
with st.sidebar:
    st.markdown("### 📧 Email (ưu tiên)")
    _t = datetime.date.today()
    rng = st.date_input("Quét thư từ ngày – đến ngày", (_t - datetime.timedelta(days=CFG["email"].get("days", 30)), _t), format="DD/MM/YYYY")
    rescan = st.checkbox("Quét lại cả thư đã đọc", value=False, help="Mặc định chỉ xử lý thư mới kể từ lần lấy trước")
    if st.button("📥 Lấy hóa đơn từ email", use_container_width=True, type="primary"):
        try:
            with st.spinner("Đang đọc email..."):
                n, errs = fetch_mail(rescan, *(rng if len(rng) == 2 else (rng[0], None)))
            st.success(f"Thêm {n} hóa đơn mới")
            for e in errs: st.caption(f"⚠ {e}")
        except Exception as e:
            st.error(f"Lỗi email: {e}")
    with st.expander("⚙️ Tài khoản email nhận hóa đơn"):
        mu = st.text_input("Địa chỉ Gmail", value=mail_user())
        mp = st.text_input("Mật khẩu ứng dụng (16 ký tự)", type="password", placeholder="đã lưu" if mail_password(mail_user()) else "")
        b1, b2 = st.columns(2)
        if b1.button("Lưu", key="mail_save") and mu:
            try:
                import keyring
                if mp: keyring.set_password("hddt_mail", mu.strip(), mp.strip())
                (BASE / "mail_user.txt").write_text(mu.strip(), encoding="utf-8")
                st.success("Đã lưu (mật khẩu nằm trong Windows Credential Manager)")
            except Exception as e:
                st.error(f"Không lưu được mật khẩu an toàn: {e}")
        if b2.button("Kiểm tra", key="mail_test"):
            try: st.success(f"Đăng nhập được. Hộp thư đến có {test_mail()} thư.")
            except Exception as e: st.error(f"Không đăng nhập được: {e}")
        st.caption("App chỉ ĐỌC thư, không xóa hay đánh dấu đã đọc.")
    up = st.file_uploader("Hoặc tải file XML / ZIP lên", type=["xml", "zip"], accept_multiple_files=True)
    if up and st.button("Nhập file đã chọn", use_container_width=True):
        n, errs = import_files([(f.name, f.read()) for f in up])
        st.success(f"Thêm {n} hóa đơn mới")
        for e in errs: st.caption(f"⚠ {e}")

    st.divider()
    st.markdown("### ⏰ Tự động hằng tuần")
    st.caption(f"Lần quét tự động gần nhất: {kv_get('last_auto_run', 'chưa có')}. Cài lịch: bấm đúp `cai_lich_tuan.bat`.")
    if st.button("▶ Chạy ngay như lịch tuần", use_container_width=True):
        import auto_weekly
        with st.spinner("Đang quét email..."): st.info(auto_weekly.run(notify=False))
    with st.expander("Nhật ký quét & đối chiếu cổng thuế"):
        for r in DB.execute("select * from auto_log order by rowid desc limit 5"):
            st.caption(f"{r['run_at'][:16].replace('T', ' ')} — {r['ghi_chu']}")
        for r in DB.execute("select * from gdt_check order by rowid desc limit 3"):
            miss = json.loads(r["missing"] or "[]")
            st.markdown(f"**Đối chiếu {r['run_at'][:10]}**: danh sách {r['tu'] or '?'} → {r['den'] or '?'}, {r['listed']} hóa đơn, còn thiếu {len(miss)}")
            for m in miss[:15]: st.caption("• " + m)

    st.divider()
    st.markdown("### 🔄 Cập nhật vào 3tsoft")
    _dir = st.text_input("Thư mục lưu file xuất", value=str(out_dir()), help="Ví dụ thư mục bạn hay mở khi nhập Excel vào 3tsoft")
    if _dir.strip() and Path(_dir.strip()) != out_dir():
        try:
            Path(_dir.strip()).mkdir(parents=True, exist_ok=True)
            (BASE / "export_dir.txt").write_text(_dir.strip(), encoding="utf-8"); st.rerun()
        except Exception as e:
            st.error(f"Không dùng được thư mục này: {e}")
    pd_, pi_ = new_partners_pending(), new_items_pending()
    if not pd_ and not pi_:
        st.caption("Không có đối tượng hoặc hàng mới cần thêm vào 3tsoft.")
    else:
        st.warning(f"Chưa có trong 3tsoft: {len(pd_)} đối tượng, {len(pi_)} vật tư. Nhập vào 3tsoft theo thứ tự: ① đối tượng ② vật tư ③ phiếu nhập.")
        if st.button("📋 Xuất file DMDT + DMVT mới", use_container_width=True):
            if pd_: export_dmdt(out_dir() / "DMDT_moi.xlsx")
            if pi_: export_dmvt(out_dir() / "DMVT_moi.xlsx")
            for nm in (["DMDT_moi.xlsx"] if pd_ else []) + (["DMVT_moi.xlsx"] if pi_ else []):
                st.caption("Đường dẫn file (bấm biểu tượng bên phải để sao chép, dán vào ô File name của 3tsoft):")
                st.code(str(out_dir() / nm), language=None)
                st.download_button(f"Tải {nm}", open(out_dir() / nm, "rb").read(), file_name=nm, key=f"dl_{nm}")
        st.caption("Nhập xong vào 3tsoft: xuất lại danh mục đối tượng / vật tư và thay file trong thư mục app để app nhận ra.")
    with st.expander("📘 Cách nhập file vào 3tsoft"):
        st.markdown("""
Trong 3tsoft: menu **Trợ giúp → 4. Cập nhật dữ liệu từ Excel**.

**① Đối tượng và ② Vật tư** — thẻ *Danh mục và số dư đầu kỳ*:
- *Tên tệp danh sách đối tượng* → chọn `DMDT_moi.xlsx`
- *Tên tệp danh sách vật tư, hàng hoá* → chọn `DMVT_moi.xlsx`
- Bấm **Chấp nhận**.

**③ Phiếu nhập kho** — thẻ *Chứng từ phát sinh*:
- *Tên tệp chứng từ nhập mua hàng* → chọn file `phieunhap_...xlsx`
- Bấm **Chấp nhận**.

Làm đúng thứ tự ①②③. Lần đầu nên thử trên bản sao dữ liệu.""")

    st.divider()
    with st.expander("🏛 Cổng thuế (khi thiếu hóa đơn)"):
        st.caption("Bấm nút → đăng nhập → Hóa đơn mua vào → Tìm kiếm → bấm tải XML từng hóa đơn (app tự lưu, báo còn thiếu cái nào) → đóng cửa sổ trình duyệt.")
        if st.button("🏛 Lấy từ cổng thuế", use_container_width=True):
            run_gdt()
        _u, _p = gdt_creds()
        u_in = st.text_input("Tên đăng nhập (thường là MST)", value=_u)
        p_in = st.text_input("Mật khẩu", type="password", placeholder="đã lưu" if _p else "")
        c1, c2 = st.columns(2)
        if c1.button("Lưu") and u_in:
            try:
                import keyring
                if p_in: keyring.set_password("hddt_gdt", u_in, p_in)
                (BASE / "gdt_user.txt").write_text(u_in, encoding="utf-8")
                st.success("Đã lưu (mật khẩu nằm trong Windows Credential Manager)")
            except Exception as e:
                st.error(f"Không lưu được mật khẩu an toàn: {e}")
        if c2.button("Xóa"):
            try:
                import keyring; keyring.delete_password("hddt_gdt", _u)
            except Exception: pass
            (BASE / "gdt_user.txt").unlink(missing_ok=True); st.rerun()
    with st.expander("🔎 Tra cứu giá nhập gần nhất"):
        q = st.text_input("Tên hoặc mã hàng", key="q_price")
        if q.strip():
            nq = norm(q)
            for c in [c for c in cat if nq in c["n"] or q.strip().lower() in c["ma"].lower()][:8]:
                st.markdown(f'**{c["ma"]}** · {c["ten"]} · {price_text(c["ma"], pm_all, by_ma)}')
                for h in price_history(c["ma"]):
                    st.caption(f'   {_ngay(h["ngay"])} · {fmt_vnd(h["dgia"])}đ/{h["dvt"]} · {h["ncc"][:30]}')
    st.caption(f"Đã học: {DB.execute('select count(*) from mapping').fetchone()[0]} cách gọi tên hàng")

# ---------- thư chỉ có link / mã tra cứu ----------
links = DB.execute("select rowid as rid, * from pending_links where hidden=0 order by rowid desc").fetchall()
if links:
    with st.expander(f"📧 {len(links)} thư hóa đơn gửi bằng link (chưa có file XML) — bấm mở, tải XML rồi kéo vào ô tải file"):
        for r in links:
            c1, c2, c3 = st.columns([6, 1, 1])
            c1.markdown(f'**{r["sender"][:50]}** · {r["subject"][:60]}' + (f' · mã tra cứu `{r["code"]}`' if r["code"] else ""))
            if r["link"]: c2.link_button("Mở", r["link"])
            if c3.button("Ẩn", key=f'hl{r["rid"]}'):
                DB.execute("update pending_links set hidden=1 where rowid=?", (r["rid"],)); DB.commit(); st.rerun()

# ---------- danh sách hóa đơn ----------
all_inv = DB.execute("select * from invoices where exported=0 order by ngay").fetchall()
invs = all_inv
if all_inv:
    fc1, fc2 = st.columns([2, 3])
    if fc1.checkbox("Chỉ nhập hóa đơn lập trong khoảng ngày", value=False):
        try: dmin, dmax = datetime.date.fromisoformat(all_inv[0]["ngay"][:10]), datetime.date.fromisoformat(all_inv[-1]["ngay"][:10])
        except ValueError: dmin = dmax = datetime.date.today()
        fr = fc2.date_input("Ngày lập hóa đơn: từ ngày – đến ngày", (dmin, dmax), format="DD/MM/YYYY")
        if len(fr) == 2:
            invs = [i for i in all_inv if fr[0].isoformat() <= i["ngay"][:10] <= fr[1].isoformat()]
            st.caption(f"Đang hiện {len(invs)}/{len(all_inv)} hóa đơn chưa nhập. Chỉ các hóa đơn này được xuất phiếu nhập.")
ready, not_ready = [], []
for inv in invs:
    lines = DB.execute("select * from lines where key=? order by stt", (inv["key"],)).fetchall()
    goods = [l for l in lines if l["loai"] in (1, 2)]          # hàng mua + hàng khuyến mại đều cần mã hàng
    bad = sum(1 for l in goods if l["status"] != "ok" or not l["ma_hang"])
    ncc = ma_ncc(inv["mst"], inv["ncc"])
    pm_sup = last_price_map(inv["mst"])
    why = ([] if ncc else ["chưa có mã đối tượng (người bán)"]) + ([f"{bad} dòng hàng chưa chọn mã hàng"] if bad else []) + ([] if goods else ["không có dòng hàng"])
    if why: not_ready.append((inv, why))
    else: ready.append(inv["key"])
    icon = "🔴" if any(l["status"] == "new" for l in goods) else "🟡" if (bad or not ncc or inv["warn"]) else "🟢"
    with st.expander(f'{icon} {inv["ncc"]} | HĐ {inv["so"]} | {inv["ngay"]} | {inv["tong"]:,.0f}đ | cần xác nhận: {bad}',
                     expanded=inv["key"] in st.session_state["open_keys"]):
        if why: st.warning("Chưa xuất được vì: " + "; ".join(why))
        else: st.success("✅ Đủ thông tin, sẵn sàng xuất phiếu nhập")
        if inv["warn"]: st.warning(inv["warn"])
        groups = split_by_vat([dict(l) for l in lines])
        if len(groups) > 1:
            st.info("Hóa đơn có nhiều mức VAT → tách thành %d phiếu nhập (VAT %s)" % (len(groups), ", ".join(f"{r:g}%" for r in groups)))
        extra = [l for l in lines if l["loai"] == 3 or l["tien_ck"]]
        if extra:
            st.caption("💸 Gom thành 1 dòng 'Chiết khấu' (số âm) trong phiếu, không chia theo mặt hàng: " + "; ".join(
                f'CK {l["ten"]} ' + (f'{l["tien"]:,.0f}đ' if l["loai"] == 3 else f'{l["tien_ck"]:,.0f}đ') for l in extra))

        # --- đối tượng (người bán) ---
        if ncc:
            st.caption(f'👤 Đối tượng trong 3tsoft: **{ncc}**')
        else:
            info = json.loads(inv["info"] or "{}")
            with st.expander(f'➕ Người bán chưa có trong 3tsoft — tạo đối tượng mới: {inv["ncc"]}', expanded=True):
                with st.form(f'np{inv["key"]}'):
                    c1, c2 = st.columns([1, 4])
                    pm = c1.text_input("Mã đối tượng", value=next_partner_code())
                    pt = c2.text_input("Tên đối tượng", value=inv["ncc"])
                    c3, c4 = st.columns([1, 4])
                    pmst = c3.text_input("Mã số thuế", value=inv["mst"])
                    pdc = c4.text_input("Địa chỉ", value=info.get("dchi", ""))
                    c5, c6, c7, c8 = st.columns(4)
                    pem = c5.text_input("Email", value=info.get("email", "")); psd = c6.text_input("Điện thoại", value=info.get("sdt", ""))
                    pst = c7.text_input("Số tài khoản", value=info.get("stk", "")); pnh = c8.text_input("Ngân hàng", value=info.get("nh", ""))
                    if st.form_submit_button("Tạo đối tượng mới"):
                        err = add_new_partner(pm, pt, pmst, {"diachi": pdc, "email": pem, "sdt": psd, "stk": pst, "nganhang": pnh,
                                                             "fax": info.get("fax", ""), "website": info.get("web", "")})
                        if err: st.error(err)
                        else:
                            st.session_state["open_keys"].add(inv["key"]); st.session_state["flash"] = f"✅ Đã tạo đối tượng {pm} — {pt}"; st.rerun()
                cands_p = [x for x in partner_candidates(inv["ncc"]) if x[3] >= 60]
                if cands_p:
                    st.caption("Đối tượng gần giống đang có trong 3tsoft — nếu đúng là người bán này, bấm dùng thay vì tạo mới:")
                    for ma_, ten_, mst_, sc_ in cands_p:
                        pc1, pc2 = st.columns([6, 1])
                        pc1.caption(f"• {ma_} · {ten_} · MST {mst_ or '(chưa có)'} ({sc_:.0f}%)")
                        if pc2.button("Dùng", key=f'up{inv["key"]}{ma_}'):
                            set_ma_ncc(inv["mst"], ma_); st.rerun()
                st.caption("Nếu người bán đã có sẵn trong 3tsoft, nhập mã có sẵn ở ô 'Mã đối tượng' bên dưới thay vì tạo mới.")

        # --- xác nhận mã hàng ---
        with st.form(inv["key"]):
            code = st.text_input(f'Mã đối tượng có sẵn trong 3tsoft — MST {inv["mst"]}', value=ncc, key=f'n{inv["key"]}_{ncc}')
            picks = {}
            for l in goods:
                cands = suggest(inv["mst"], l["ten"], l["dvt"], l["mhh"])[3]
                sug = [m for m, _ in cands]
                opts = [""] + list(dict.fromkeys(([l["ma_hang"]] if l["ma_hang"] else []) + sug + list(labels)))
                idx = opts.index(l["ma_hang"]) if l["ma_hang"] in opts else 0
                c1, c2 = st.columns([3, 4])
                c1.markdown(f'{"🟢" if l["status"]=="ok" else "🟡" if l["status"]=="ask" else "🔴"} **{l["ten"]}**  \n' +
                            (f'🎁 Khuyến mại: SL {l["sl"]:g} {l["dvt"]} → nhập giá 0đ' if l["loai"] == 2 else
                             f'SL {l["sl"]:g} {l["dvt"]} × {l["dgia"]:,.0f} · VAT {l["tsuat"]}'))
                if l["loai"] == 1:                                     # đối chiếu tên và giá nhập gần nhất
                    note = []
                    if l["ma_hang"]:
                        d = price_delta(l["dgia"], l["dvt"], l["ma_hang"], pm_all, by_ma)
                        note.append("💰 Giá nhập gần nhất: " + price_text(l["ma_hang"], pm_all, by_ma) + (f" → lần này {d:+.0f}%" + (" ⚠" if abs(d) >= 25 else "") if d is not None else ""))
                        if l["ma_hang"] in pm_sup and pm_sup[l["ma_hang"]] != pm_all.get(l["ma_hang"]):
                            note.append("· riêng người bán này: " + price_text(l["ma_hang"], pm_sup, by_ma))
                    else:
                        for m_, sc in cands[:3]:
                            d = price_delta(l["dgia"], l["dvt"], m_, pm_all, by_ma)
                            note.append(f'↳ {m_} · {by_ma[m_]["ten"] if m_ in by_ma else ""} ({sc:.0f}%) · {price_text(m_, pm_all, by_ma)}'
                                        + (f" → lệch {d:+.0f}%" if d is not None else ""))
                    if note: c1.caption("  \n".join(note))
                picks[l["id"]] = (l, c2.selectbox("Mã hàng 3tsoft", opts, index=idx, key=f'm{l["id"]}_{l["ma_hang"]}',
                                  format_func=lambda x: labels.get(x, "— chưa chọn —"), label_visibility="collapsed"))
            if st.form_submit_button("💾 Lưu xác nhận & ghi nhớ"):
                saved = 0
                if code.strip(): set_ma_ncc(inv["mst"], code)
                for lid, (l, ma) in picks.items():
                    if ma:
                        learn(inv["mst"], l["ten"], ma, 1.0, l["mhh"])
                        DB.execute("update lines set ma_hang=?, status='ok' where id=?", (ma, lid))
                        log_price(inv, l, ma)                       # nhớ giá nhập vào mã hàng
                        saved += 1
                DB.commit()
                miss = sum(1 for _, (l, ma) in picks.items() if not ma)
                st.session_state["open_keys"].add(inv["key"])
                st.session_state["flash"] = (f"✅ Đã lưu {saved} dòng hàng của HĐ {inv['so']} ({inv['ncc'][:35]}) và ghi nhớ giá nhập."
                                             + (f" Còn {miss} dòng chưa chọn mã hàng." if miss else "") if saved or not miss else
                                             f"⚠ HĐ {inv['so']}: chưa chọn mã hàng nào nên chưa có gì để lưu.")
                st.rerun()

        # --- hàng mới ---
        for l in goods:
            if l["status"] == "ok" and l["ma_hang"]: continue
            with st.expander(f'➕ Tạo hàng mới: {l["ten"]}'):
                st.caption(f'Giá trên hóa đơn: {fmt_vnd(l["dgia"])}đ/{l["dvt"]}. Hàng gần giống đang có trong 3tsoft (kiểm tra kỹ tên và giá trước khi tạo mới):')
                for m_, sc in suggest(inv["mst"], l["ten"], l["dvt"], l["mhh"], top=5)[3]:
                    d = price_delta(l["dgia"], l["dvt"], m_, pm_all, by_ma)
                    st.caption(f'• {m_} · {by_ma[m_]["ten"] if m_ in by_ma else ""} · {by_ma[m_]["dvt"] if m_ in by_ma else ""} ({sc:.0f}%) · {price_text(m_, pm_all, by_ma)}'
                               + (f" → lệch {d:+.0f}%" if d is not None else ""))
                with st.form(f'new{l["id"]}'):
                    c1, c2, c3, c4 = st.columns([1, 3, 1, 1])
                    nm = c1.text_input("Mã hàng mới", value=next_code(), key=f'nc{l["id"]}')
                    nt = c2.text_input("Tên hàng", value=l["ten"], key=f'nt{l["id"]}')
                    nd = c3.text_input("ĐVT", value=l["dvt"], key=f'nd{l["id"]}')
                    nv = c4.number_input("VAT %", value=float(rate_of(l["tsuat"])), key=f'nv{l["id"]}')
                    if st.form_submit_button("Tạo & dùng cho dòng này"):
                        err = add_new_item(nm, nt, nd, nv, l["dgia"])
                        if err: st.error(err)
                        else:
                            learn(inv["mst"], l["ten"], nm.strip(), 1.0, l["mhh"])
                            DB.execute("update lines set ma_hang=?, status='ok' where id=?", (nm.strip(), l["id"]))
                            DB.commit(); log_price(inv, l, nm.strip())
                            st.session_state["open_keys"].add(inv["key"]); st.session_state["flash"] = f"✅ Đã tạo hàng mới {nm.strip()} — {nt} và ghi nhớ giá {fmt_vnd(l['dgia'])}đ"
                            st.rerun()

st.divider()
st.subheader(f"Sẵn sàng lưu phiếu nhập: {len(ready)} hóa đơn" + (" (trong khoảng ngày đã chọn)" if invs is not all_inv else ""))
if not_ready:
    with st.expander(f"⚠ {len(not_ready)} hóa đơn chưa sẵn sàng — xem lý do"):
        for i_, w_ in not_ready:
            st.markdown(f'- **{i_["ncc"][:40]}** · HĐ {i_["so"]} · {i_["ngay"]}: ' + "; ".join(w_))
if (new_partners_pending() or new_items_pending()) and ready:
    st.info("Nhớ nhập đối tượng và vật tư mới vào 3tsoft (mục 🔄 bên trái) TRƯỚC khi nhập phiếu nhập này.")
if ready:
    gop = st.checkbox("Gộp tất cả vào 1 file", value=False, help="Mặc định mỗi file là một người bán và một ngày hóa đơn, đặt tên theo công ty + ngày")
    if st.button("💾 Lưu file phiếu nhập (đúng mẫu 3tsoft)", type="primary"):
        res = export_grouped(ready, out_dir(), gop)
        st.session_state["last_export"] = [str(p) for p, _ in res]
        st.session_state["flash"] = f"✅ Đã lưu {len(res)} file ({sum(len(k) for _, k in res)} hóa đơn) vào {out_dir()}"
        st.rerun()
elif invs:
    st.caption("Chưa có hóa đơn nào đủ thông tin để lưu. Xem lý do ở mục cảnh báo phía trên.")
