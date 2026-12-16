import streamlit as st
import pandas as pd
import os
import shutil
import time
import io  # Thư viện xử lý RAM
from supabase import create_client, Client   # <--- BẠN DÁN VÀO ĐÂY NHÉ
from datetime import date, timedelta
import giaodien
import xuly_degoc
import xuly_degoc_av 
import thuat_toan_tron
import thuat_toan_tron_av 
import xuat_file_word      
import xuat_file_word_av   
from copy import deepcopy
from streamlit_cookies_controller import CookieController

# [SỬA TÊN TAB TRÌNH DUYỆT]
st.set_page_config(page_title="App trộn đề chuyên nghiệp", page_icon="🛠", layout="wide")

def reset_trang_thai_xu_ly():
    keys = ['proc_res', 'stats', 'errs', 'confirm_tron_eqm', 'last_mix_zip', 'last_eqm_info']
    for k in keys:
        if k in st.session_state: del st.session_state[k]

def cleanup_folder(folder_path):
    if os.path.exists(folder_path):
        try:
            for f in os.listdir(folder_path):
                p = os.path.join(folder_path, f)
                if os.path.isfile(p): os.remove(p)
                elif os.path.isdir(p): shutil.rmtree(p)
        except PermissionError:
            return False, f"⚠️ Đang có file trong thư mục '{folder_path}' bị mở. Vui lòng đóng tất cả các file Word liên quan và thử lại!"
        except Exception as e:
            return False, f"Lỗi xóa thư mục: {e}"
    try:
        os.makedirs(folder_path, exist_ok=True)
        return True, ""
    except Exception as e:
        return False, f"Không thể tạo thư mục: {e}"
# ==========================================================
# HỆ THỐNG ĐĂNG NHẬP VÀ QUẢN LÝ NGƯỜI DÙNG
# ==========================================================
def check_auth(supabase: Client):
    if "logged_in" not in st.session_state: st.session_state["logged_in"] = False
    if "show_guide" not in st.session_state: st.session_state["show_guide"] = False

    # --- KHỞI TẠO BỘ QUẢN LÝ COOKIE ---
    from streamlit_cookies_controller import CookieController
    cookies = CookieController()
    auto_email = cookies.get("auto_email")

    # --- TỰ ĐỘNG ĐĂNG NHẬP (BỎ QUA FORM) NẾU CÓ COOKIE ---
    if not st.session_state["logged_in"] and auto_email:
        try:
            res = supabase.table("users_data").select("ngay_het_han, cau_hinh_mac_dinh").eq("email", auto_email).execute()
            if len(res.data) > 0:
                han_dung = date.fromisoformat(res.data[0]["ngay_het_han"])
                if date.today() <= han_dung:
                    st.session_state["logged_in"] = True
                    st.session_state["email"] = auto_email
                    st.session_state["han_dung"] = han_dung
                    
                    # KÉO CẤU HÌNH ĐÃ LƯU VỀ APP
                    cau_hinh = res.data[0].get("cau_hinh_mac_dinh")
                    if cau_hinh:
                        for k, v in cau_hinh.items():
                            st.session_state[k] = v
        except Exception:
            pass 

    # --- CHIA MẶT TIỀN 3 CỘT (CỘT GIỮA RỘNG) ---
    col_trai, col_giua, col_phai = st.columns([0.1, 3.5, 1.1])
    
    with col_trai:
        st.write("") 

    # CỘT GIỮA: LOGO & BẢNG HƯỚNG DẪN MỞ RỘNG
    with col_giua:
        try:
            st.image("logo_app.png", use_container_width=True)
        except:
            st.markdown("<h2 style='text-align: center; color: #1E88E5;'>EASY MIX TEST</h2>", unsafe_allow_html=True)
            
        # [TÍNH NĂNG MỚI] - CHỈ HIỆN TÊN TÁC GIẢ KHI ĐÃ ĐĂNG NHẬP, TRÊN 1 DÒNG
        if st.session_state["logged_in"]:
            st.markdown(
                """
                <link href="https://fonts.googleapis.com/css2?family=Dancing+Script:wght@700&display=swap" rel="stylesheet">
                <div style="text-align: center; margin-bottom: 20px;">
                    <p style="font-family: 'Dancing Script', cursive; font-size: 30px; 
                              background: -webkit-linear-gradient(45deg, #0077b6, #d90429); 
                              -webkit-background-clip: text; -webkit-text-fill-color: transparent; 
                              margin: 0; font-weight: bold; line-height: 1.2;">
                        Developed by Công Thành
                    </p>
                </div>
                """, unsafe_allow_html=True
            )
        
        if st.session_state.get("show_guide"):
            with st.container(height=650, border=True):
                st.markdown("<h4 style='text-align:center;'>📖 CẨM NANG SỬ DỤNG EASY MIX TEST</h4>", unsafe_allow_html=True)
                
                import os
                found_any = False
                
                # Quét tự động từ trang 1 đến trang 10 với đúng tên file và đuôi .png của bạn
                for i in range(1, 11):
                    file_name = f"duongdan_sudung_Page{i}.png"
                    if os.path.exists(file_name):
                        try:
                            # In sát nhau không khoảng cách
                            st.image(file_name, use_container_width=True)
                            found_any = True
                        except Exception:
                            pass
                
                if not found_any:
                    st.info("⏳ Đang chờ hệ thống cập nhật ảnh hướng dẫn (duongdan_sudung_Page1.png)...")

    # CỘT PHẢI: ĐĂNG NHẬP
    with col_phai:
        if not st.session_state["logged_in"]:
            st.info("Vui lòng đăng nhập để sử dụng")
            tab1, tab2, tab3 = st.tabs(["🔐 Đăng nhập", "📝 Đăng ký", "🔑 Quên mật khẩu"])
            
            with tab1:
                with st.form("login_form"):
                    # [ĐÃ SỬA] Thêm autocomplete="username" để ép Chrome lưu Email
                    email = st.text_input("Email của bạn", value=auto_email if auto_email else "", autocomplete="username")
                    
                    # [ĐÃ SỬA] Thêm autocomplete="current-password" để ép Chrome lưu Mật khẩu
                    password = st.text_input("Mật khẩu", type="password", autocomplete="current-password")
                    
                    remember = st.checkbox("Lưu đăng nhập (Lần sau tự động vào)", value=True)
                    submit_login = st.form_submit_button("Đăng nhập", use_container_width=True)
                    
                    if submit_login:
                        try:
                            user = supabase.auth.sign_in_with_password({"email": email, "password": password})
                            res = supabase.table("users_data").select("ngay_het_han, cau_hinh_mac_dinh").eq("email", email).execute()
                            if len(res.data) > 0:
                                han_dung = date.fromisoformat(res.data[0]["ngay_het_han"])
                                if date.today() <= han_dung:
                                    st.session_state["logged_in"] = True
                                    st.session_state["email"] = email
                                    st.session_state["han_dung"] = han_dung
                                    
                                    cau_hinh = res.data[0].get("cau_hinh_mac_dinh")
                                    if cau_hinh:
                                        for k, v in cau_hinh.items():
                                            st.session_state[k] = v
                                    
                                    if remember: cookies.set("auto_email", email, max_age=31536000)
                                    else: cookies.remove("auto_email")
                                        
                                    st.rerun() 
                                else:
                                    st.error(f"⚠️ Tài khoản hết hạn: {han_dung.strftime('%d/%m/%Y')}.")
                                    st.stop()
                            else:
                                st.error("Không tìm thấy gói cước.")
                        except Exception as e:
                            st.error("❌ Sai email hoặc mật khẩu!")

            with tab2:
                with st.form("register_form"):
                    # [ĐÃ SỬA] Đăng ký cũng cần lưu autofill
                    reg_email = st.text_input("Nhập Email", autocomplete="username")
                    reg_password = st.text_input("Mật khẩu (>6 ký tự)", type="password", autocomplete="new-password")
                    reg_confirm = st.text_input("Nhập lại", type="password", autocomplete="new-password")
                    
                    submit_reg = st.form_submit_button("Đăng ký", use_container_width=True)
                    if submit_reg:
                        if reg_password != reg_confirm: st.error("❌ Mật khẩu không khớp!")
                        else:
                            try:
                                new_user = supabase.auth.sign_up({"email": reg_email, "password": reg_password})
                                ngay_het_han = date.today() + timedelta(days=60)
                                supabase.table("users_data").insert({"email": reg_email, "ngay_het_han": str(ngay_het_han)}).execute()
                                st.success("🎉 Đăng ký thành công!")
                            except Exception:
                                st.error("Lỗi đăng ký (Email đã tồn tại).")
            with tab3:
                with st.form("reset_form"):
                    reset_email = st.text_input("Nhập Email tài khoản của bạn")
                    submit_reset = st.form_submit_button("Gửi link khôi phục mật khẩu", use_container_width=True)
                    if submit_reset:
                        try:
                            # Lệnh gọi Đám mây tự động gửi mail
                            supabase.auth.reset_password_email(reset_email)
                            st.success("✅ Đã gửi link khôi phục! Vui lòng kiểm tra Hộp thư đến (hoặc Thư rác/Spam) của bạn.")
                        except Exception as e:
                            st.error("❌ Không tìm thấy Email này trên hệ thống!")                    
            return False
        else:
            st.success(f"👤 {st.session_state['email']}")
            st.warning(f"⏳ Hạn dùng: {st.session_state['han_dung'].strftime('%d/%m/%Y')}")
            if st.button("🚪 Đăng xuất", use_container_width=True):
                st.session_state["logged_in"] = False
                cookies.remove("auto_email")
                st.rerun()
            return True
# ==========================================================
# BẢNG ĐIỀU KHIỂN DÀNH RIÊNG CHO GIÁM ĐỐC (ADMIN)
# ==========================================================
def hien_thi_trang_admin(supabase: Client):
    st.markdown("<h2 style='text-align: center; color: #D32F2F;'>👑 PHÒNG GIÁM ĐỐC - QUẢN TRỊ HỆ THỐNG</h2>", unsafe_allow_html=True)
    st.divider()
    
    # Lấy dữ liệu từ sổ cái Supabase
    try:
        res = supabase.table("users_data").select("*").execute()
        if len(res.data) == 0:
            st.info("Chưa có khách hàng nào đăng ký.")
            return
            
        df = pd.DataFrame(res.data)
        
        # Thống kê nhanh
        st.markdown("### 📊 Thống kê khách hàng")
        st.metric("Tổng số tài khoản trên hệ thống", len(df))
        
        # Hiển thị bảng danh sách
        st.markdown("### 📋 Danh sách chi tiết")
        st.dataframe(df[['email', 'ngay_het_han', 'created_at']], use_container_width=True)
        
        st.divider()
        st.markdown("### ⚙️ Cấp quyền / Gia hạn tài khoản")
        with st.form("gia_han_form"):
            col1, col2 = st.columns(2)
            with col1:
                selected_email = st.selectbox("1. Chọn Email khách hàng cần gia hạn:", df['email'].tolist())
            with col2:
                new_date = st.date_input("2. Chọn ngày hết hạn mới:")
                
            submit_gia_han = st.form_submit_button("Cập nhật gia hạn", type="primary", use_container_width=True)
            if submit_gia_han:
                supabase.table("users_data").update({"ngay_het_han": str(new_date)}).eq("email", selected_email).execute()
                st.success(f"🎉 Đã gia hạn thành công cho khách hàng: {selected_email} đến ngày {new_date.strftime('%d/%m/%Y')}")
                time.sleep(2)
                st.rerun()
    except Exception as e:
        st.error(f"Lỗi truy xuất dữ liệu: {e}")        
EQM_SUPABASE_URL = "https://vsepmijfdtpldxzpvbfj.supabase.co"
EQM_SUPABASE_KEY = "sb_publishable_JAdXtrs5eEDZEZu1VM7whw_i2Dh-K6Y"

def tach_danh_sach_email_eqm(raw_input, default_email):
    import re
    raw = str(raw_input or "").strip()
    if not raw:
        em = str(default_email or "").strip().lower()
        return ([em] if em and "@" in em else []), []
    parts = [p.strip().lower() for p in re.split(r"[,;\s\n]+", raw) if p.strip()]
    valid, invalid, seen = [], [], set()
    for p in parts:
        if "@" in p and "." in p.split("@")[-1]:
            if p not in seen:
                seen.add(p)
                valid.append(p)
        else:
            invalid.append(p)
    return valid, invalid

def tao_ma_dong_bo_eqm():
    import random
    alphabet = "23456789ABCDEFGHJKLMNPQRSTUVWXYZ"
    return "".join(random.choices(alphabet, k=4)) + "-" + "".join(random.choices(alphabet, k=4))

def _derive_vault_keys(owner_email, secret_seed):
    import hashlib
    base = f"{secret_seed}|{str(owner_email or '').strip().lower()}".encode("utf-8")
    return hashlib.sha256(b"EQM_ENC|" + base).digest(), hashlib.sha256(b"EQM_MAC|" + base).digest()

def _xor_keystream(data, enc_key, nonce):
    import hashlib
    out = bytearray(len(data))
    block_idx, pos = 0, 0
    while pos < len(data):
        ks = hashlib.sha256(enc_key + nonce + block_idx.to_bytes(4, "big")).digest()
        chunk = data[pos:pos + 32]
        for i, b in enumerate(chunk):
            out[pos + i] = b ^ ks[i]
        pos += len(chunk)
        block_idx += 1
    return bytes(out)

def vault_encrypt_payload(payload, owner_email, secret_seed):
    import base64, hashlib, hmac, json, zlib
    enc_key, mac_key = _derive_vault_keys(owner_email, secret_seed)
    raw = zlib.compress(json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8"), 6)
    nonce = os.urandom(16)
    ct = _xor_keystream(raw, enc_key, nonce)
    tag = hmac.new(mac_key, nonce + ct, hashlib.sha256).digest()
    return "EQM1:" + base64.b64encode(nonce + tag + ct).decode("ascii")

def vault_decrypt_payload(token, owner_email, secret_seed):
    import base64, hashlib, hmac, json, zlib
    if not isinstance(token, str) or not token.startswith("EQM1:"):
        raise ValueError("Định dạng dữ liệu mã hóa không hợp lệ.")
    blob = base64.b64decode(token[5:])
    if len(blob) < 49:
        raise ValueError("Dữ liệu mã hóa bị hỏng.")
    nonce, tag, ct = blob[:16], blob[16:48], blob[48:]
    enc_key, mac_key = _derive_vault_keys(owner_email, secret_seed)
    exp_tag = hmac.new(mac_key, nonce + ct, hashlib.sha256).digest()
    if not hmac.compare_digest(tag, exp_tag):
        raise ValueError("Không giải mã được dữ liệu bài thi.")
    raw = _xor_keystream(ct, enc_key, nonce)
    return json.loads(zlib.decompress(raw).decode("utf-8"))

def tai_kho_10_de(supabase: Client, owner_email):
    try:
        res = supabase.table("users_data").select("kho_de_eqm").eq("email", owner_email).execute()
        if res.data and isinstance(res.data[0].get("kho_de_eqm"), list):
            return res.data[0]["kho_de_eqm"]
    except Exception:
        pass
    return []

def luu_vao_kho_10_de(supabase: Client, owner_email, secret_seed, sync_code, exam_name, mau_giay_label, payload, published=False, recipients=None):
    from datetime import datetime
    try:
        kho = tai_kho_10_de(supabase, owner_email)
        token = vault_encrypt_payload(payload, owner_email, secret_seed)
        now_str = datetime.now().strftime("%d/%m/%Y %H:%M")
        entry = {
            "sync_code": sync_code,
            "exam_name": str(exam_name or "Bài kiểm tra EMT").strip(),
            "created_at": now_str,
            "n_codes": len(payload.get("keys", {})),
            "p1_count": int(payload.get("p1_count", 0) or 0),
            "p2_count": int(payload.get("p2_count", 0) or 0),
            "p3_count": int(payload.get("p3_count", 0) or 0),
            "p1_total": float(payload.get("p1_total", 0) or 0),
            "p2_total": float(payload.get("p2_total", 0) or 0),
            "p3_total": float(payload.get("p3_total", 0) or 0),
            "template_label": mau_giay_label or "Tự động theo số câu",
            "published": bool(published),
            "sent_at": now_str if published else "",
            "recipients": list(recipients or []),
            "enc_payload": token
        }
        kho = [x for x in kho if x.get("sync_code") != sync_code]
        kho.insert(0, entry)
        kho = kho[:10]  # Cuốn chiếu đúng 10 bài gần nhất
        supabase.table("users_data").update({"kho_de_eqm": kho}).eq("email", owner_email).execute()
        return True, ""
    except Exception as ex:
        return False, str(ex)

def cap_nhat_trang_thai_kho(supabase: Client, owner_email, sync_code, published, recipients=None):
    from datetime import datetime
    try:
        kho = tai_kho_10_de(supabase, owner_email)
        now_str = datetime.now().strftime("%d/%m/%Y %H:%M")
        for item in kho:
            if item.get("sync_code") == sync_code:
                item["published"] = bool(published)
                item["sent_at"] = now_str if published else ""
                item["recipients"] = list(recipients or []) if published else []
                break
        supabase.table("users_data").update({"kho_de_eqm": kho}).eq("email", owner_email).execute()
        return True
    except Exception:
        return False

def _goi_rpc_eqm(rpc_name, params_dict):
    import json, urllib.request, urllib.error
    body = json.dumps(params_dict, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(
        f"{EQM_SUPABASE_URL}/rest/v1/rpc/{rpc_name}",
        data=body,
        headers={
            "apikey": EQM_SUPABASE_KEY,
            "Content-Type": "application/json"
        },
        method="POST"
    )
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            raw = resp.read().decode("utf-8", errors="ignore")
            if 200 <= resp.status < 300:
                return True, (json.loads(raw) if raw else {}), ""
            return False, None, f"HTTP {resp.status}"
    except urllib.error.HTTPError as he:
        err_body = ""
        try: err_body = he.read().decode("utf-8", errors="ignore")
        except Exception: pass
        return False, None, f"HTTP {he.code}: {err_body}"
    except Exception as ex:
        return False, None, str(ex)

def phat_hanh_de_len_eqm(sync_code, exam_name, owner_email, target_emails, payload):
    ok, data, err = _goi_rpc_eqm("emt_publish_exam", {
        "p_sync_code": sync_code,
        "p_exam_name": str(exam_name or "Bài kiểm tra EMT").strip(),
        "p_owner_email": str(owner_email or "").strip().lower(),
        "p_recipient_emails": target_emails,
        "p_payload": payload
    })
    return ok, err

def thu_hoi_de_tren_eqm(sync_code, owner_email):
    ok, data, err = _goi_rpc_eqm("emt_revoke_exam", {
        "p_sync_code": sync_code,
        "p_owner_email": str(owner_email or "").strip().lower()
    })
    return ok, err

def hien_thi_kho_10_de_eqm(supabase: Client, secret_seed):
    owner_email = st.session_state.get("email", "")
    if not owner_email:
        return
    kho = tai_kho_10_de(supabase, owner_email)
    with st.expander(f"🔐 KHO 10 BÀI KIỂM TRA GẦN NHẤT — PHÁT HÀNH SANG EQM ({len(kho)}/10)", expanded=False):
        if not kho:
            st.info("Chưa có bài kiểm tra nào trong kho. Khi bấm **TRỘN ĐỀ NGAY**, hệ thống sẽ tự lưu kín cuốn chiếu 10 bài gần nhất tại đây.")
            return

        labels = []
        for idx, it in enumerate(kho):
            tt = "✅ Đã gửi" if it.get("published") else "🔒 Chưa gửi"
            labels.append(f"{idx + 1}. [{tt}] {it.get('exam_name', 'Bài kiểm tra')} ({it.get('created_at', '')} • {it.get('n_codes', 0)} mã đề)")

        chon_idx = st.selectbox("Chọn bài kiểm tra cần phát hành sang EQM:", range(len(kho)), format_func=lambda i: labels[i], key="vault_select_idx")
        item = kho[chon_idx]
        ma_bai = item.get("sync_code", "")

        def _f(v):
            v = float(v or 0)
            return str(int(v)) if v.is_integer() else str(round(v, 2)).replace(".", ",")

        trang_thai_txt = f"✅ **Đã phát hành** lúc {item.get('sent_at', '')} tới: `{', '.join(item.get('recipients', []))}`" if item.get("published") else "🔒 **Đang khóa kín trên EMT** (chưa đẩy lên EQM — an toàn trước giờ kiểm tra)"
        st.markdown(
            f"**Tên bài kiểm tra:** {item.get('exam_name', '')} &nbsp;|&nbsp; **Phiếu:** {item.get('template_label', '')}\n\n"
            f"**Cấu trúc:** {item.get('p1_count', 0)} TN ({_f(item.get('p1_total'))}đ) • {item.get('p2_count', 0)} Đ/S ({_f(item.get('p2_total'))}đ) • {item.get('p3_count', 0)} TLN ({_f(item.get('p3_total'))}đ)\n\n"
            f"**Trạng thái:** {trang_thai_txt}"
        )

        mac_dinh_emails = ", ".join(item.get("recipients") or []) or st.session_state.get("ui_email_nhan_eqm", "")
        raw_emails = st.text_area(
            "Danh sách Email giáo viên nhận trên EQM (để trống = gửi cho chính mình):",
            value=mac_dinh_emails,
            height=68,
            key=f"vault_emails_{ma_bai}"
        )
        ds_ok, ds_sai = tach_danh_sach_email_eqm(raw_emails, owner_email)
        if ds_sai:
            st.warning(f"Email sai định dạng (sẽ bỏ qua): `{', '.join(ds_sai)}`")

        c_send, c_rev = st.columns([2, 1])
        btn_lbl = "📤 Cập nhật / Gửi thêm sang EQM" if item.get("published") else "📤 Phát hành & Gửi sang EQM"
        if c_send.button(btn_lbl, type="primary", use_container_width=True, key=f"btn_pub_{ma_bai}", disabled=(len(ds_ok) == 0)):
            try:
                payload = vault_decrypt_payload(item["enc_payload"], owner_email, secret_seed)
                if isinstance(payload, dict) and not payload.get("source"):
                    payload["source"] = "Web"
                ok, err = phat_hanh_de_len_eqm(ma_bai, item.get("exam_name", ""), owner_email, ds_ok, payload)
                if ok:
                    cap_nhat_trang_thai_kho(supabase, owner_email, ma_bai, True, ds_ok)
                    st.success(f"🎉 Đã phát hành bài kiểm tra **\"{item.get('exam_name')}\"** tới **{len(ds_ok)} tài khoản EQM**! Giáo viên mở EQM sẽ nhận được ngay.")
                    time.sleep(1.2)
                    st.rerun()
                else:
                    st.error(f"⚠️ Gửi sang EQM thất bại: {err}")
            except Exception as ex:
                st.error(f"⚠️ Lỗi giải mã bài kiểm tra: {ex}")

        if c_rev.button("🔒 Thu hồi khỏi EQM", use_container_width=True, key=f"btn_rev_{ma_bai}", disabled=(not item.get("published"))):
            ok, err = thu_hoi_de_tren_eqm(ma_bai, owner_email)
            if ok:
                cap_nhat_trang_thai_kho(supabase, owner_email, ma_bai, False, [])
                st.warning(f"🔒 Đã thu hồi bài kiểm tra **\"{item.get('exam_name')}\"** khỏi máy chủ EQM (bản lưu dự phòng trong Kho 10 bài của bạn vẫn còn nguyên).")
                time.sleep(1.2)
                st.rerun()
            else:
                st.error(f"⚠️ Thu hồi thất bại: {err}")

def main():
    # --- KHỞI TẠO KẾT NỐI ĐÁM MÂY SUPABASE ---
    try:
        url: str = st.secrets["SUPABASE_URL"]
        key: str = st.secrets["SUPABASE_KEY"]
        supabase: Client = create_client(url, key)
    except Exception as e:
        st.error(f"⚠️ Mất kết nối Đám mây: {e}. Vui lòng kiểm tra file secrets.toml")
        return 

    # --- GÁC CỔNG BẢO VỆ ---
    is_authenticated = check_auth(supabase)
    if not is_authenticated:
        return 
    # --- PHÂN QUYỀN GIÁM ĐỐC & KHÁCH HÀNG ---
    if st.session_state.get("email") == "doancongthanh024@gmail.com":
        hien_thi_trang_admin(supabase)
        return  # <--- LỆNH CHỐT CHẶN: Ép cỗ máy dừng ở đây, KHÔNG HIỆN giao diện trộn đề ở dưới nữa!
        
    config = giaodien.hien_thi_sidebar(supabase)
    inputs = giaodien.hien_thi_man_hinh_chinh(config)

    # Dán ở đây, thẳng hàng với chữ 'inputs' ở trên
    with st.expander("📖 HƯỚNG DẪN SỬ DỤNG NHANH"):
        st.info("""
        0. **CHÚ Ý QUAN TRỌNG:** Không để hình ảnh dạng group, phải cắt và dán chúng, TẤT CẢ hình ảnh phải ở chế độ inline with text.
        1. **Chuẩn bị:** Đề gốc đúng định dạng, nếu thắc mắc, gạt nút Bật/Tắt cẩm nang hướng dẫn để xem.
        2. **Tải lên:** Chọn file Word đề gốc (.docx) từ máy.
        3. **Chuẩn hóa báo lỗi:** Nếu báo lỗi, tải đề chuẩn hóa về xem và sửa lỗi trên đề gốc. Nếu có lỗi mà trộn thì câu lỗi bị loại.
        4. **Cấu hình:** Chọn môn trộn, chọn số mã đề cần trộn, kiểm tra các tùy chọn đảo phương án, câu, nhóm, tiêu đề bài thi và tiêu đề kết thúc.
        5. **Kết quả:** Tải file nén .zip về máy.
        6. **Đánh tổng số trang tự động:** (Đề có...trang), hãy bấm Trl+p để nhìn thấy số này.
        7. **Lưu cài đặt trộn:** Bấm nút lưu định dạng trộn (mục 7) để lần trộn sau đỡ tốn công thiết lập.
        """)
    vault_secret = st.secrets.get("VAULT_SECRET", key)
    hien_thi_kho_10_de_eqm(supabase, vault_secret)
    # 1. LOGIC CHUẨN HÓA (ĐÃ PHÂN 2 LUỒNG SẠCH/DƠ)
    if inputs['file_de_goc']:
        current_sig = f"{inputs['file_de_goc'].name}_{inputs['file_de_goc'].size}"
        can_run = False
        
        if 'last_sig' not in st.session_state or st.session_state.last_sig != current_sig:
            can_run = True
        elif 'proc_res' in st.session_state and st.session_state.proc_res.get('mon') != config['loai_mon']:
            can_run = True

        if can_run:
            reset_trang_thai_xu_ly()
            st.session_state.last_sig = current_sig
            file_buffer = io.BytesIO(inputs['file_de_goc'].getvalue())

            with st.spinner("Đang chuẩn hóa..."):
                try:
                    if not os.path.exists("TEST_TRON"): os.makedirs("TEST_TRON")

                    stream_sach, stream_vat_ly = None, None
                    if config['loai_mon'] == 'MON_KHAC':
                        stream_sach, stream_vat_ly, stats, errs = xuly_degoc.xu_ly_va_chuan_hoa(file_buffer)
                    else:
                        proc = xuly_degoc_av.XuLyDeChuanHoaAV(config['loai_mon'])
                        stream_sach, stream_vat_ly, stats, errs = proc.xu_ly(file_buffer)

                    # [LOG] Ghi file kiểm tra (Luồng vật lý)
                    if stream_vat_ly:
                        with open("TEST_TRON/de_chuan_hoa.docx", "wb") as f:
                            f.write(stream_vat_ly.getbuffer())
                        stream_vat_ly.seek(0)

                    st.session_state.proc_res = {
                        'stats': stats, 
                        'errs': errs, 
                        'stream_sach': stream_sach,      
                        'stream_vat_ly': stream_vat_ly,  
                        'mon': config['loai_mon']
                    }
                except Exception as e:
                    st.error(f"Lỗi chuẩn hóa: {e}"); st.exception(e)

        # 2. HIỂN THỊ VÀ TRỘN
        if 'proc_res' in st.session_state and st.session_state.proc_res:
            res = st.session_state.proc_res
            stats = res['stats']
            
            if res['mon'] == config['loai_mon']:
                st.divider()
                st.subheader("📊 Báo cáo Chuẩn Hóa")
                lbl_mon = "KHTN/KHXH"
                if res['mon'] in ['ENG', 'AV']: lbl_mon = "Tiếng Anh"
                elif res['mon'] == 'DGNL': lbl_mon = "Đánh Giá Năng Lực"
                
                if res['errs'] == 0:
                    st.success(f"✅ Chuẩn hóa thành công ({lbl_mon}). File gốc không có lỗi cấu trúc.")
                else:
                    st.warning(f"⚠️ Chuẩn hóa hoàn tất ({lbl_mon}) nhưng phát hiện {res['errs']} lỗi định dạng. Vui lòng tải 'File Chuẩn Hóa' bên dưới, kéo xuống trang cuối cùng để xem chi tiết lỗi và đối chiếu.")
                
                if res['mon'] == 'MON_KHAC':
                    t = stats.get('PHAN_I',0)+stats.get('PHAN_II',0)+stats.get('PHAN_III',0)+stats.get('PHAN_IV',0)
                    df = pd.DataFrame([{"P.I":stats.get('PHAN_I'), "P.II":stats.get('PHAN_II'), "P.III":stats.get('PHAN_III'), "P.IV":stats.get('PHAN_IV'), "TỔNG":t, "LỖI": res['errs']}])
                    st.dataframe(df, hide_index=True)
                else:
                    # Tách riêng bảng báo cáo cho Tiếng Anh và ĐGNL
                    if res['mon'] in ['ENG', 'AV']:
                        df_av = pd.DataFrame([{"Groups":stats.get('GROUPS'), "Ques":stats.get('QUESTIONS'), "Err": res['errs']}])
                        st.dataframe(df_av, hide_index=True)
                    else:
                        df_dgnl = pd.DataFrame([{"Số nhóm":stats.get('GROUPS'), "Số câu":stats.get('QUESTIONS'), "Lỗi": res['errs']}])
                        st.dataframe(df_dgnl, hide_index=True)

                # NÚT TẢI VỀ NHẬN LUỒNG DƠ (Có bảng lỗi)
                st.download_button(
                    label="📥 Tải File Chuẩn Hóa (Xem kết quả & Bảng báo lỗi)",
                    data=res['stream_vat_ly'],
                    file_name="De_Chuan_Hoa.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )
                
                st.divider()
                
                def _fmt_d(v):
                    v = float(v or 0)
                    return str(int(v)) if v.is_integer() else str(round(v, 2)).replace('.', ',')

                def _lay_ten_bai_eqm():
                    ten = str(config.get('ten_bai_eqm', '') or '').strip()
                    if ten: return ten
                    hd = config.get('header_data', {})
                    ghep = " - ".join([x.strip() for x in [hd.get('ky_thi', ''), hd.get('mon', '')] if x and x.strip()])
                    if ghep: return ghep
                    return os.path.splitext(inputs['file_de_goc'].name)[0]

                def _thuc_hien_tron(gui_sang_eqm=False):
                    out_dir = "TEST_TRON"
                    cleanup_folder(out_dir)
                    with st.spinner("Đang trộn đề và xuất file..."):
                        try:
                            res['stream_sach'].seek(0)
                            if res['mon'] == 'MON_KHAC':
                                lst = thuat_toan_tron.tron_de(res['stream_sach'], config['so_luong_de'], config)
                            else:
                                lst = thuat_toan_tron_av.tron_de(res['stream_sach'], config['so_luong_de'], config)

                            sync_code = tao_ma_dong_bo_eqm()
                            ten_bai = _lay_ten_bai_eqm()
                            config['_eqm_sync_code'] = sync_code
                            config['_eqm_exam_name'] = ten_bai
                            config.pop('_eqm_payload', None)

                            if res['mon'] == 'MON_KHAC':
                                zip_buffer = xuat_file_word.xuat_ket_qua(lst, config, out_dir, stats)
                            else:
                                zip_buffer = xuat_file_word_av.xuat_ket_qua(lst, config, out_dir)

                            st.session_state["last_mix_zip"] = zip_buffer.getvalue() if zip_buffer else None
                            eqm_info = None

                            payload = config.get('_eqm_payload')
                            total_q_tn = (payload.get('p1_count', 0) + payload.get('p2_count', 0) + payload.get('p3_count', 0)) if payload else 0
                            owner_email = st.session_state.get("email", "")
                            mau_giay_lbl = config.get('mau_giay_eqm_label') or "Tự động theo số câu"

                            if payload and total_q_tn > 0:
                                if gui_sang_eqm:
                                    ds_email, _ = tach_danh_sach_email_eqm(config.get('email_nhan_eqm', ''), owner_email)
                                    ok_push, err_push = phat_hanh_de_len_eqm(sync_code, ten_bai, owner_email, ds_email, payload)
                                    luu_vao_kho_10_de(supabase, owner_email, vault_secret, sync_code, ten_bai, mau_giay_lbl, payload, published=ok_push, recipients=ds_email if ok_push else [])
                                    if ok_push:
                                        n_keys = len(payload.get("keys", {}))
                                        eqm_info = ("ok", f"⚡ Đã lưu vào Kho 10 bài & gửi ngay bài kiểm tra **\"{ten_bai}\"** ({n_keys} mã đề) tới **{len(ds_email)} tài khoản EQM** ({', '.join(ds_email)})! Mã QR toàn bài kiểm tra cũng đã được in sẵn trong `dapan_tonghop.docx`.")
                                    else:
                                        eqm_info = ("err", f"⚠️ Đã lưu vào Kho 10 bài kiểm tra nhưng gửi ngay sang EQM thất bại: {err_push}")
                                else:
                                    ok_v, err_v = luu_vao_kho_10_de(supabase, owner_email, vault_secret, sync_code, ten_bai, mau_giay_lbl, payload, published=False, recipients=[])
                                    if ok_v:
                                        eqm_info = ("ok", f"🔐 Đã lưu kín bài kiểm tra **\"{ten_bai}\"** vào **Kho 10 bài kiểm tra gần nhất** (chưa gửi lên EQM để bảo mật) và đã in **Mã QR toàn bài kiểm tra** trong `dapan_tonghop.docx`. Khi kiểm tra xong, mở mục **Kho 10 bài kiểm tra gần nhất** ở trên để phát hành cho tổ chấm.")
                                    else:
                                        eqm_info = ("warn", f"⚠️ Trộn đề xong nhưng chưa lưu được vào Kho 10 bài kiểm tra: {err_v}")
                            elif gui_sang_eqm:
                                eqm_info = ("warn", "⚠️ Đề này không có câu trắc nghiệm nào nên không lưu/gửi sang EQM.")

                            st.session_state["last_eqm_info"] = eqm_info
                        except Exception as e:
                            st.error(f"Lỗi: {e}"); st.exception(e)

                if st.button("🚀 TRỘN ĐỀ NGAY", type="primary"):
                    st.session_state.pop("last_mix_zip", None)
                    st.session_state.pop("last_eqm_info", None)
                    if config.get('gui_eqm'):
                        st.session_state["confirm_tron_eqm"] = True
                    else:
                        st.session_state["confirm_tron_eqm"] = False
                        _thuc_hien_tron(gui_sang_eqm=False)

                if st.session_state.get("confirm_tron_eqm") and config.get('gui_eqm'):
                    ten_bai_xac_nhan = _lay_ten_bai_eqm()
                    d1, d2, d3, d4 = config.get('diem_p1', 0), config.get('diem_p2', 0), config.get('diem_p3', 0), config.get('diem_p4', 0)
                    if res['mon'] == 'MON_KHAC':
                        diem_txt = f"Phần I (TN): **{_fmt_d(d1)}đ** • Phần II (Đ/S): **{_fmt_d(d2)}đ** • Phần III (TLN): **{_fmt_d(d3)}đ**"
                        if float(d4 or 0) > 0:
                            diem_txt += f" • Phần IV (TL): **{_fmt_d(d4)}đ**"
                    else:
                        diem_txt = f"Trắc nghiệm (P.I): **{_fmt_d(d1)}đ**"
                        if float(d4 or 0) > 0:
                            diem_txt += f" • Tự luận: **{_fmt_d(d4)}đ**"

                    ds_email_xn, ds_email_sai = tach_danh_sach_email_eqm(
                        config.get('email_nhan_eqm', ''),
                        st.session_state.get("email", "")
                    )
                    email_hien_thi = ", ".join(ds_email_xn) if ds_email_xn else "*(Chưa có email hợp lệ)*"
                    canh_bao_email = f"\n\n⚠️ **Email sai định dạng (sẽ bị bỏ qua):** `{', '.join(ds_email_sai)}`" if ds_email_sai else ""
                    canh_bao_0 = "\n\n*(Lưu ý: Điểm trắc nghiệm đang là 0 — nếu quên nhập, bấm Hủy để chỉnh ở Mục 5 bên trái)*" if (float(d1 or 0) + float(d2 or 0) + float(d3 or 0)) == 0 else ""
                    mau_giay_xn = config.get('mau_giay_eqm_label') or "Mẫu mặc định (Tự động theo số câu)"
                    st.warning(
                        f"📱 **Gửi sang Easy Q Mark — Tên bài:** `{ten_bai_xac_nhan}`\n\n"
                        f"📄 **Mẫu phiếu giấy:** {mau_giay_xn}\n\n"
                        f"📩 **Tài khoản EQM nhận ({len(ds_email_xn)}):** {email_hien_thi}{canh_bao_email}\n\n"
                        f"🎯 **Điểm thành phần là:** {diem_txt}\n\n"
                        f"👉 **Bạn có muốn trộn đề và gửi qua app chấm không?**{canh_bao_0}"
                    )
                    c_ok, c_no = st.columns(2)
                    if c_ok.button("✅ Đồng ý — Trộn đề & Gửi qua EQM", type="primary", use_container_width=True, disabled=(len(ds_email_xn) == 0)):
                        st.session_state["confirm_tron_eqm"] = False
                        _thuc_hien_tron(gui_sang_eqm=True)
                    if c_no.button("❌ Hủy (Chỉnh lại)", use_container_width=True):
                        st.session_state["confirm_tron_eqm"] = False
                        st.rerun()

                if st.session_state.get("last_mix_zip"):
                    st.success("🎉 Trộn đề xong!")
                    eqm_info = st.session_state.get("last_eqm_info")
                    if eqm_info:
                        if eqm_info[0] == "ok": st.info(eqm_info[1])
                        elif eqm_info[0] == "warn": st.warning(eqm_info[1])
                        else: st.error(eqm_info[1])
                    st.download_button("📦 TẢI KẾT QUẢ ZIP", st.session_state["last_mix_zip"], "De_dapan.zip", "application/zip")

if __name__ == "__main__":
    main()