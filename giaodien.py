import streamlit as st
import os
import io
import re

_VAULT_NONE_TN = "-- Không chèn phiếu --"
_VAULT_NONE_TL = "-- Không chèn giấy tự luận --"
_SRC_VAULT = "📂 Lấy từ kho phiếu mẫu"
_SRC_UPLOAD = "💻 Tải từ máy tính"

_PHIEU_FRIENDLY_RULES = [
    (r"^mau1b(?:\b|_)", "Mẫu 1b — Phiếu A5 EQM (12-3-4) + TL", 1.5, "tn"),
    (r"^mau1(?:\b|_)", "Mẫu 1 — Phiếu A5 EQM (12-3-4)", 1.0, "tn"),
    (r"^mau2(?:\b|_)", "Mẫu 2 — Phiếu A4 EQM (40-8-6)", 2.0, "tn"),
    (r"^mau3(?:\b|_)", "Mẫu 3 — TNMaker A4 (40-8-6)", 3.0, "tn"),
    (r"^mau4(?:\b|_)", "Mẫu 4 — QM 2025 A4 (40-8-6)", 4.0, "tn"),
    (r"^mau5(?:\b|_)", "Mẫu 5 — TNMaker Có Phách A4", 5.0, "tn"),
    (r"^mau6(?:\b|_)", "Mẫu 6 — QM 2025 Có Phách A4", 6.0, "tn"),
    (r"^mau7b(?:\b|_)", "Mẫu 7b — Phiếu nhỏ 20c TN + TL (EQM)", 7.5, "tn"),
    (r"^mau7(?:\b|_)", "Mẫu 7 — Phiếu nhỏ 20c TN (EQM)", 7.0, "tn"),
    (r"^mau8(?:\b|_)", "Mẫu 8 — Phiếu A5 40c TN (EQM)", 8.0, "tn"),
    (r"^mau_tl|matsau|tuluan", "Giấy tự luận A4 EQM (Mặt sau)", 0.5, "tl"),
]


def _get_phieu_vault_dir():
    base = os.path.dirname(os.path.abspath(__file__))
    for p in (
        os.path.join(base, "PHIEU_TRALOI_TN_TL_PNG"),
        os.path.join(os.getcwd(), "PHIEU_TRALOI_TN_TL_PNG"),
    ):
        if os.path.isdir(p):
            return p
    return os.path.join(base, "PHIEU_TRALOI_TN_TL_PNG")


def _scan_phieu_vault():
    """Quét thư mục PHIEU_TRALOI_TN_TL_PNG -> trả về (tn_map, tl_map) dạng {nhãn hiển thị: đường dẫn file}."""
    vault_dir = _get_phieu_vault_dir()
    tn_items, tl_items = [], []
    if os.path.isdir(vault_dir):
        for fn in sorted(os.listdir(vault_dir)):
            if not fn.lower().endswith((".png", ".jpg", ".jpeg")):
                continue
            full_p = os.path.join(vault_dir, fn)
            if not os.path.isfile(full_p):
                continue
            low = fn.lower()
            # Ẩn các biến thể không tiêu đề (1c, 7c...) khỏi danh sách chọn; app tự đổi theo ô tick Tiêu đề
            if re.match(r"^mau\d+c(?:\b|_)", low):
                continue
            matched = False
            for pat, lbl, order, kind in _PHIEU_FRIENDLY_RULES:
                if re.search(pat, low):
                    if kind == "tl":
                        tl_items.append((order, lbl, full_p))
                    else:
                        tn_items.append((order, lbl, full_p))
                    matched = True
                    break
            if not matched:
                lbl_raw = os.path.splitext(fn)[0]
                tn_items.append((99.0, lbl_raw, full_p))
                tl_items.append((99.0, lbl_raw, full_p))

    tn_items.sort(key=lambda x: (x[0], x[1]))
    tl_items.sort(key=lambda x: (x[0], x[1]))

    tn_map = {_VAULT_NONE_TN: None}
    for _, lbl, fp in tn_items:
        key = lbl if lbl not in tn_map else f"{lbl} ({os.path.basename(fp)})"
        tn_map[key] = fp

    tl_map = {_VAULT_NONE_TL: None}
    for _, lbl, fp in tl_items:
        key = lbl if lbl not in tl_map else f"{lbl} ({os.path.basename(fp)})"
        tl_map[key] = fp

    return tn_map, tl_map


def _resolve_vault_tn_path(path_str, co_header):
    """Nếu chọn mẫu có tự luận (1b, 7b...) mà tắt Tiêu đề Sở/Trường -> tự nạp bản ẩn (1c, 7c...) full trang."""
    if not path_str or co_header:
        return path_str, False
    folder = os.path.dirname(path_str)
    base_low = os.path.basename(path_str).lower()
    m = re.match(r"^mau(\d+)b(?:\b|_)", base_low)
    if not m or not os.path.isdir(folder):
        return path_str, False
    pat_c = re.compile(rf"^mau{m.group(1)}c(?:\b|_)", re.IGNORECASE)
    for fn in sorted(os.listdir(folder)):
        if fn.lower().endswith((".png", ".jpg", ".jpeg")) and pat_c.match(fn):
            cand = os.path.join(folder, fn)
            if os.path.isfile(cand):
                return cand, True
    return path_str, False


def _load_vault_image_bytes(path_str):
    if path_str and os.path.isfile(path_str):
        with open(path_str, "rb") as f:
            return io.BytesIO(f.read())
    return None

# --- LƯU Ý: KHÔNG ĐƯỢC TỰ Ý THAY ĐỔI GIAO DIỆN NÀY NẾU KHÔNG CÓ YÊU CẦU ---

def khoi_tao_session_state():
    """Khởi tạo trạng thái nhớ TOÀN BỘ UI cho tài khoản đăng nhập."""
    if "show_guide" not in st.session_state:
        st.session_state["show_guide"] = False

    defaults = {
        'header_so': '', 'header_truong': '', 'header_to': '', 
        'header_kythi': '', 'header_namhoc': '', 'header_mon': '', 'header_thoigian': '',
        'footer_gt1': 'Giám thị 1', 'footer_gt2': 'Giám thị 2',
        
        # --- BỘ NHỚ CẤU HÌNH (THÊM MỚI) ---
        'ui_loai_mon': "Môn KHTN/KHXH (Toán, Hóa...)", 'ui_so_de': 4,
        'ui_che_do_ma': "Bắt đầu từ...", 'ui_ma_bat_dau': 101, 'ui_kieu_ngau_nhien': "3 chữ số (VD: 142)",
        'ui_co_header': True, 'ui_co_footer': True, 'ui_tron_nhom': False,
        'ui_tron_mcq': True, 'ui_tron_ds': True,
        'ui_diem_p1': 0.0, 'ui_diem_p2': 0.0, 'ui_diem_p3': 0.0, 'ui_diem_p4': 0.0,
        'ui_nguon_phieu_tn': _SRC_VAULT, 'ui_kho_phieu_tn': _VAULT_NONE_TN,
        'ui_nguon_giay_tl': _SRC_VAULT, 'ui_kho_giay_tl': _VAULT_NONE_TL,
        'ui_gui_eqm': False, 'ui_ten_bai_eqm': '', 'ui_mau_giay_eqm': "Mẫu mặc định (Tự động theo số câu)", 'ui_email_nhan_eqm': '',
        'ui_excel_mode': "Dọc nối tiếp (Mã | Câu | Đáp án)"
    }
    for key, val in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = val

def hien_thi_sidebar(supabase=None):
    khoi_tao_session_state()
    config = {}

    with st.sidebar:
        # --- CÔNG TẮC HƯỚNG DẪN ---
        st.toggle("📖 Bật/Tắt Cẩm nang Hướng dẫn", key="show_guide")
        st.divider()

        # --- 1. CẤU HÌNH ---
        st.header("1. CẤU HÌNH")
        
        loai_mon_input = st.radio(
            "Chọn Môn Thi:",
            options=["Môn KHTN/KHXH (Toán, Hóa...)", "Môn Tiếng Anh", "Môn Đánh Giá Năng Lực"],
            key="ui_loai_mon"
        )
        
        if "KHTN" in loai_mon_input:
            config['loai_mon'] = 'MON_KHAC'
        elif "Tiếng Anh" in loai_mon_input:
            config['loai_mon'] = 'ENG'
        else:
            config['loai_mon'] = 'DGNL'

        c1, c2 = st.columns(2)
        with c1:
            config['so_luong_de'] = st.number_input("Số đề:", min_value=1, max_value=99, key="ui_so_de")
        
        che_do_ma = st.radio("Cách sinh Mã đề:", ["Bắt đầu từ...", "Ngẫu nhiên"], key="ui_che_do_ma")
        if che_do_ma == "Bắt đầu từ...":
            config['ma_de_start'] = st.number_input("Mã bắt đầu:", min_value=1, step=1, key="ui_ma_bat_dau")
            config['kieu_ma_de'] = 'SEQUENTIAL'
        else:
            kieu_ngau_nhien = st.selectbox("Độ dài mã:", ["3 chữ số (VD: 142)", "4 chữ số (VD: 7924)"], key="ui_kieu_ngau_nhien")
            config['kieu_ma_de'] = 'RANDOM_4' if "4 chữ số" in kieu_ngau_nhien else 'RANDOM_3'

        st.divider()

        # --- 2. TRÌNH BÀY ĐỀ THI ---
        st.header("2. TRÌNH BÀY ĐỀ THI")
        
        config['co_header'] = st.checkbox("Gắn Tiêu Đề (Sở/Trường...)", key="ui_co_header")
        if config['co_header']:
            st.caption("✨ *Hệ thống tự động thêm chữ 'Sở GD và ĐT', 'Trường', 'Tổ', 'Năm học'. Bạn chỉ cần nhập tên ngắn gọn!*")
            
            so_in = st.text_input("Tên Sở (chỉ nhập tên tỉnh/Tp) hoặc Ủy Ban :", key="header_so", placeholder="VD: TP HỒ CHÍ MINH hoặc Ủy Ban...")
            truong_in = st.text_input("Tên Trường :", key="header_truong", placeholder="VD: THPT/THCS TRẦN ...")
            to_in = st.text_input("Tổ Chuyên Môn (Chỉ nhập tên):", key="header_to", placeholder="VD: TOÁN - TIN")
            kythi_in = st.text_input("Kỳ Thi:", key="header_kythi", placeholder="VD: KIỂM TRA GIỮA HỌC KỲ I")
            namhoc_in = st.text_input("Năm học (Chỉ cần nhập số):", key="header_namhoc", placeholder="VD: 2025 - 2026")
            mon_in = st.text_input("Môn Thi (Chỉ nhập tên môn):", key="header_mon", placeholder="VD: TOÁN 12")
            thoigian_in = st.text_input("Thời gian (Chỉ nhập số phút):", key="header_thoigian", placeholder="VD: 90")
            
            # --- BỘ LỌC CHỐNG LẶP TỪ THÔNG MINH ---
            val_so = f"SỞ GD VÀ ĐT {so_in}" if so_in else ""
            if val_so: val_so = val_so.replace("SỞ GD VÀ ĐT SỞ GD VÀ ĐT", "SỞ GD VÀ ĐT").replace("SỞ GD VÀ ĐT SỞ GD", "SỞ GD VÀ ĐT").replace("SỞ GD VÀ ĐT SỞ", "SỞ GD VÀ ĐT").replace("SỞ GD VÀ ĐT Ủy Ban", "Ủy Ban").replace("SỞ GD VÀ ĐT ỦY BAN", "ỦY BAN")
                
            val_truong = f"TRƯỜNG {truong_in}" if truong_in else ""
            if val_truong: 
                # [ĐÃ SỬA] Bắt thêm lỗi lặp chữ "THPT THPT"
                val_truong = val_truong.replace("TRƯỜNG THPT TRƯỜNG THPT", "TRƯỜNG THPT").replace("TRƯỜNG THPT TRƯỜNG", "TRƯỜNG THPT").replace("THPT THPT", "THPT").replace("THPT THCS", "THCS")
                
            val_to = f"TỔ {to_in}" if to_in else ""
            if val_to: val_to = val_to.replace("TỔ TỔ", "TỔ")
                
            val_namhoc = f"NĂM HỌC: {namhoc_in}" if namhoc_in else ""
            if val_namhoc: val_namhoc = val_namhoc.replace("NĂM HỌC: NĂM HỌC:", "NĂM HỌC:").replace("NĂM HỌC: NĂM HỌC", "NĂM HỌC:")
                
            # [ĐÃ SỬA] KHÔNG bọc chữ MÔN nữa vì xuat_file_word.py đã có sẵn chữ "Môn: " rồi!
            val_mon = mon_in if mon_in else ""
            if val_mon: val_mon = val_mon.replace("MÔN MÔN", "MÔN")

            # --- ĐỐI CHIẾU CHÌA KHÓA CHÍNH XÁC 100% VỚI XUAT_FILE_WORD.PY ---
            config['header_data'] = {
                'so': val_so,
                'truong': val_truong,
                'to_chuyen_mon': val_to,    # Chìa khóa chính xác
                'ky_thi': kythi_in,         # Chìa khóa chính xác
                'nam_hoc': val_namhoc,      # Chìa khóa chính xác
                'mon': val_mon, 
                'thoi_gian': thoigian_in    # Chìa khóa chính xác
            }

        # --- FOOTER ---
        config['co_footer'] = st.checkbox("Gắn Tiêu Đề Kết Thúc (Chữ ký)", key="ui_co_footer")
        if config['co_footer']:
            c_f1, c_f2 = st.columns(2)
            gt1_in = c_f1.text_input("Chức danh 1:", key='footer_gt1', placeholder="VD: Giám thị 1")
            gt2_in = c_f2.text_input("Chức danh 2:", key='footer_gt2', placeholder="VD: Giám thị 2")
            config['footer_data'] = {
                'gt1': gt1_in,
                'gt2': gt2_in
            }

        st.divider()
        
        # --- CHÈN ẢNH PHIẾU ---
        st.header("3. CHÈN PHIẾU LÀM BÀI")
        with st.expander("Chọn từ Kho mẫu / Tải lên từ máy"):
            tn_vault_map, tl_vault_map = _scan_phieu_vault()

            # 3.1 Phiếu Tô TN (Trang 1)
            if st.session_state.get("ui_nguon_phieu_tn") not in (_SRC_VAULT, _SRC_UPLOAD):
                st.session_state["ui_nguon_phieu_tn"] = _SRC_VAULT
            nguon_tn = st.radio(
                "Phiếu Tô (Trang 1):",
                options=[_SRC_VAULT, _SRC_UPLOAD],
                horizontal=True,
                key="ui_nguon_phieu_tn",
            )
            if nguon_tn == _SRC_VAULT:
                if len(tn_vault_map) <= 1:
                    st.warning("Chưa thấy ảnh trong thư mục PHIEU_TRALOI_TN_TL_PNG.")
                    config['img_phieu_to'] = None
                else:
                    if st.session_state.get("ui_kho_phieu_tn") not in tn_vault_map:
                        st.session_state["ui_kho_phieu_tn"] = _VAULT_NONE_TN
                    chon_tn = st.selectbox(
                        "Chọn mẫu phiếu tô TN:",
                        list(tn_vault_map.keys()),
                        key="ui_kho_phieu_tn",
                    )
                    raw_tn_path = tn_vault_map.get(chon_tn)
                    resolved_tn_path, used_no_hdr = _resolve_vault_tn_path(raw_tn_path, config.get('co_header', True))
                    config['img_phieu_to'] = _load_vault_image_bytes(resolved_tn_path)
                    if used_no_hdr:
                        st.caption("📐 Tự động dùng bản full trang không tiêu đề (giữ nguyên tỷ lệ OMR).")
            else:
                config['img_phieu_to'] = st.file_uploader("Tải ảnh Phiếu Tô (Trang 1):", type=['png', 'jpg', 'jpeg'], key="img1")

            st.markdown("---")

            # 3.2 Giấy Tự Luận (Trang 2)
            if st.session_state.get("ui_nguon_giay_tl") not in (_SRC_VAULT, _SRC_UPLOAD):
                st.session_state["ui_nguon_giay_tl"] = _SRC_VAULT
            nguon_tl = st.radio(
                "Giấy Tự Luận (Trang 2):",
                options=[_SRC_VAULT, _SRC_UPLOAD],
                horizontal=True,
                key="ui_nguon_giay_tl",
            )
            if nguon_tl == _SRC_VAULT:
                if len(tl_vault_map) <= 1:
                    st.warning("Chưa thấy ảnh giấy tự luận trong thư mục PHIEU_TRALOI_TN_TL_PNG.")
                    config['img_tu_luan'] = None
                else:
                    if st.session_state.get("ui_kho_giay_tl") not in tl_vault_map:
                        st.session_state["ui_kho_giay_tl"] = _VAULT_NONE_TL
                    chon_tl = st.selectbox(
                        "Chọn mẫu giấy tự luận:",
                        list(tl_vault_map.keys()),
                        key="ui_kho_giay_tl",
                    )
                    config['img_tu_luan'] = _load_vault_image_bytes(tl_vault_map.get(chon_tl))
            else:
                config['img_tu_luan'] = st.file_uploader("Tải ảnh Giấy Tự Luận (Trang 2):", type=['png', 'jpg', 'jpeg'], key="img2")

            st.markdown("---")
            config['file_quy_uoc'] = st.file_uploader("File Quy ước môn (.docx):", type=['docx'], key="doc_quyuoc")

        st.divider()

        # --- CÀI ĐẶT TRỘN ---
        st.header("4. CÀI ĐẶT TRỘN")
        config['tron_nhom'] = st.checkbox("Trộn nhóm (Cluster)", help="Hoán vị vị trí các nhóm câu hỏi", key="ui_tron_nhom")
        
        c_t1, c_t2 = st.columns(2)
        config['tron_mcq'] = c_t1.checkbox("Đảo A,B,C,D", key="ui_tron_mcq")
        
        disable_ds = (config['loai_mon'] != 'MON_KHAC') 
        config['tron_ds'] = c_t2.checkbox("Đảo Đ/S", disabled=disable_ds, key="ui_tron_ds")

        # --- ĐIỂM SỐ ---
        st.divider()
        st.header("5. THANG ĐIỂM")
        with st.expander("Nhập tổng điểm từng phần", expanded=True):
            if config['loai_mon'] == 'MON_KHAC':
                d1, d2 = st.columns(2)
                config['diem_p1'] = d1.number_input("P.I: TN", min_value=0.0, step=0.1, format="%.2f", key="ui_diem_p1")
                config['diem_p2'] = d2.number_input("P.II: Đ/S", min_value=0.0, step=0.1, format="%.2f", key="ui_diem_p2")
                config['diem_p3'] = d1.number_input("P.III: TLN", min_value=0.0, step=0.1, format="%.2f", key="ui_diem_p3")
                config['diem_p4'] = d2.number_input("P.IV: TL", min_value=0.0, step=0.1, format="%.2f", key="ui_diem_p4")
            else:
                d1, d2 = st.columns(2)
                config['diem_p1'] = d1.number_input("Trắc nghiệm (P.I)", min_value=0.0, step=0.1, format="%.2f", key="ui_diem_p1")
                config['diem_p4'] = d2.number_input("Tự luận (nếu có)", min_value=0.0, step=0.1, format="%.2f", key="ui_diem_p4")
                config['diem_p2'] = 0.0
                config['diem_p3'] = 0.0

        # --- THIẾT LẬP CHẤM BÀI APP EQM ---
        st.divider()
        st.subheader("📱 Thiết lập chấm bài app EQM")
        st.caption("🔐 Mặc định: Trộn xong tự lưu kín vào **Kho 10 bài gần nhất** (chưa đẩy lên EQM). Thi xong mới phát hành để chống lộ đáp án.")
        config['ten_bai_eqm'] = st.text_input(
            "Tên bài kiểm tra (EQM):",
            key="ui_ten_bai_eqm",
            placeholder="VD: Kiểm tra GK1 - Toán 12"
        )
        mau_giay_opts = {
            "Mẫu mặc định (Tự động theo số câu)": "auto",
            "Mẫu 1 — Phiếu A5 EQM (12-3-4)": "1",
            "Mẫu 2 — Phiếu A4 EQM (40-8-6)": "2",
            "Mẫu 3 — TNMaker A4 (40-8-6)": "3",
            "Mẫu 4 — QM 2025 A4 (40-8-6)": "4",
            "Mẫu 5 — TNMaker Có Phách A4": "5",
            "Mẫu 6 — QM 2025 Có Phách A4": "6",
            "Mẫu 7 — Phiếu nhỏ 20c TN (EQM)": "7",
            "Mẫu 8 — Phiếu A5 40c TN (EQM)": "8",
        }
        legacy_mau_map = {
            "Mẫu 1 — Phiếu A5 EQM (10-3-4)": "Mẫu 1 — Phiếu A5 EQM (12-3-4)",
            "Mẫu 3 — TNMaker A4 (CV 1239)": "Mẫu 3 — TNMaker A4 (40-8-6)",
            "Mẫu 4 — QM 2025 A4 (CV 1239)": "Mẫu 4 — QM 2025 A4 (40-8-6)",
            "Mẫu 5 — TNMaker Có Phách TL A4 (CV 1239)": "Mẫu 5 — TNMaker Có Phách A4",
            "Mẫu 6 — QM 2025 Có Phách TL A4 (CV 1239)": "Mẫu 6 — QM 2025 Có Phách A4",
        }
        cur_mau = st.session_state.get("ui_mau_giay_eqm")
        if cur_mau in legacy_mau_map:
            st.session_state["ui_mau_giay_eqm"] = legacy_mau_map[cur_mau]
        elif cur_mau not in mau_giay_opts:
            st.session_state["ui_mau_giay_eqm"] = "Mẫu mặc định (Tự động theo số câu)"
        chon_mau = st.selectbox("Mẫu phiếu giấy chấm (EQM):", list(mau_giay_opts.keys()), key="ui_mau_giay_eqm")
        config['mau_giay_eqm'] = mau_giay_opts[chon_mau]
        config['mau_giay_eqm_label'] = chon_mau

        config['email_nhan_eqm'] = st.text_area(
            "Danh sách Email nhận mặc định (Tổ bộ môn):",
            key="ui_email_nhan_eqm",
            height=72,
            placeholder="Để trống = gửi cho mình. Nhập nhiều email cách nhau bằng dấu phẩy hoặc xuống dòng."
        )
        config['gui_eqm'] = st.checkbox(
            "⚡ Gửi ngay sang EQM sau khi trộn (chỉ dùng cho KT thường xuyên)",
            key="ui_gui_eqm"
        )

        # --- XUẤT EXCEL ---
        st.divider()
        st.header("6. XUẤT ĐÁP ÁN EXCEL")
        
        if config['loai_mon'] == 'MON_KHAC':
            excel_opts = {
                "Dọc nối tiếp (Mã | Câu | Đáp án)": 1,
                "Dọc song song (Câu | Mã 101 | Mã 102)": 2,
                "Ngang nối tiếp (Dải ruy-băng)": 3,
                "Ngang song song (Mã | 1 | 2 | 3)": 4
            }
            chon_ex = st.selectbox("Chọn định dạng Excel:", list(excel_opts.keys()), key="ui_excel_mode")
            config['excel_mode'] = excel_opts[chon_ex]
        else:
            st.info("Môn Tiếng Anh & ĐGNL được thiết lập mặc định xuất Excel kiểu: Dọc nối tiếp (Mã | Câu | Đáp án) để tránh lệch dữ liệu do xóc tự do.")
            config['excel_mode'] = 1
            
        # --- 7. ĐỒNG BỘ ĐÁM MÂY TỔNG ---
        st.divider()
        st.header("7. ĐỒNG BỘ ĐÁM MÂY")
        st.caption("Lưu lại toàn bộ các tùy chọn từ Mục 1 đến Mục 6 để lần sau đăng nhập không phải chọn lại.")
        
        if st.button("💾 LƯU MỌI CÀI ĐẶT LÀM MẶC ĐỊNH", use_container_width=True, type="primary"):
            if supabase and "email" in st.session_state:
                keys_to_save = [
                    'header_so', 'header_truong', 'header_to', 'header_kythi', 'header_namhoc', 'header_mon', 'header_thoigian',
                    'footer_gt1', 'footer_gt2', 'ui_loai_mon', 'ui_so_de', 'ui_che_do_ma', 'ui_ma_bat_dau', 'ui_kieu_ngau_nhien',
                    'ui_co_header', 'ui_co_footer', 'ui_tron_nhom', 'ui_tron_mcq', 'ui_tron_ds',
                    'ui_nguon_phieu_tn', 'ui_kho_phieu_tn', 'ui_nguon_giay_tl', 'ui_kho_giay_tl',
                    'ui_diem_p1', 'ui_diem_p2', 'ui_diem_p3', 'ui_diem_p4', 'ui_gui_eqm', 'ui_mau_giay_eqm', 'ui_email_nhan_eqm', 'ui_excel_mode'
                ]
                du_lieu_luu = {k: st.session_state[k] for k in keys_to_save if k in st.session_state}
                try:
                    supabase.table("users_data").update({"cau_hinh_mac_dinh": du_lieu_luu}).eq("email", st.session_state["email"]).execute()
                    st.success("✅ Đã lưu TOÀN BỘ cấu hình lên Đám mây!")
                except Exception as e:
                    st.error(f"Lỗi lưu Đám mây: {e}")
    return config

def hien_thi_man_hinh_chinh(config):
    st.title("📂 TẢI ĐỀ GỐC & XỬ LÝ")
    
    mon_lbl = "KHTN/KHXH"
    if config['loai_mon'] == 'ENG': mon_lbl = "Tiếng Anh"
    elif config['loai_mon'] == 'DGNL': mon_lbl = "Đánh Giá Năng Lực"
    
    st.info(f"Đang làm việc với: **{mon_lbl}** | Tạo: **{config['so_luong_de']} đề**")
    
    return {'file_de_goc': st.file_uploader("Kéo thả file đề gốc (.docx) vào đây:", type=['docx'])}