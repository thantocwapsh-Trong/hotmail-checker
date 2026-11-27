import streamlit as st
import requests
import imaplib
import email
from email.header import decode_header
import re

st.set_page_config(page_title="Hotmail OAuth2 Web Checker", layout="wide")
st.title("📧 Hotmail OAuth2 Web Checker & Reader")

def decode_mime_words(s):
    if not s:
        return ""
    decoded = decode_header(s)
    return ''.join(
        str(t[0], t[1] or 'utf-8', errors='ignore') if isinstance(t[0], bytes) else str(t[0])
        for t in decoded
    )

def get_email_body(msg):
    body = ""
    if msg.is_multipart():
        for part in msg.walk():
            if part.get_content_type() == "text/plain" and "attachment" not in str(part.get("Content-Disposition")):
                payload = part.get_payload(decode=True)
                if payload:
                    body = payload.decode(errors="ignore")
                    break
    else:
        payload = msg.get_payload(decode=True)
        if payload:
            body = payload.decode(errors="ignore")
    return body.strip()

def check_single_account(line):
    parts = line.strip().split("|")
    if len(parts) < 4:
        return None
    email_addr, _, refresh_token, client_id = parts[0], parts[1], parts[2], parts[3]

    try:
        token_url = "https://login.microsoftonline.com/common/oauth2/v2.0/token"
        payload = {
            "client_id": client_id,
            "refresh_token": refresh_token,
            "grant_type": "refresh_token",
            "scope": "https://outlook.office.com/IMAP.AccessAsUser.All offline_access"
        }
        res = requests.post(token_url, data=payload, timeout=15).json()
        access_token = res.get("access_token")

        if not access_token:
            return {"Email": email_addr, "Trạng thái": "DIE / LỖI TOKEN", "OTP": "-", "Tiêu đề": res.get("error_description", "Lỗi token")[:60], "Nội dung": ""}

        auth_string = f"user={email_addr}\1auth=Bearer {access_token}\1\1".encode("utf-8")
        imap = imaplib.IMAP4_SSL("outlook.office365.com")
        imap.authenticate("XOAUTH2", lambda x: auth_string)
        imap.select("INBOX")

        _, messages = imap.search(None, "ALL")
        msg_ids = messages[0].split()

        if not msg_ids:
            imap.logout()
            return {"Email": email_addr, "Trạng thái": "LIVE (Trống)", "OTP": "-", "Tiêu đề": "Không có thư", "Nội dung": "Hộp thư đến hiện đang trống."}

        latest_id = msg_ids[-1]
        _, msg_data = imap.fetch(latest_id, "(RFC822)")
        msg = email.message_from_bytes(msg_data[0][1])

        subject = decode_mime_words(msg["Subject"])
        sender = decode_mime_words(msg["From"])
        body = get_email_body(msg)

        otp_match = re.findall(r'\b\d{4,8}\b', subject + " " + body)
        otp_code = otp_match[0] if otp_match else "-"

        imap.logout()
        return {
            "Email": email_addr,
            "Trạng thái": "LIVE",
            "OTP": otp_code,
            "Tiêu đề": subject,
            "Nội dung": f"Từ: {sender}\nTiêu đề: {subject}\n\n{body}"
        }
    except Exception as e:
        return {"Email": email_addr, "Trạng thái": "LỖI KẾT NỐI", "OTP": "-", "Tiêu đề": str(e)[:60], "Nội dung": ""}

raw_input = st.text_area("Dán danh sách (Định dạng: Email|Pass|Refresh_Token|Client_ID - Mỗi dòng 1 nick):", height=150)

if st.button("▶ Bắt đầu Check Live & Đọc thư", type="primary"):
    lines = [l for l in raw_input.strip().splitlines() if "|" in l]
    if not lines:
        st.warning("Vui lòng nhập đúng định dạng Email|Pass|Refresh_Token|Client_ID")
    else:
        results = []
        progress = st.progress(0)
        for idx, line in enumerate(lines):
            res = check_single_account(line)
            if res:
                results.append(res)
            progress.progress((idx + 1) / len(lines))

        st.subheader("Kết quả kiểm tra")
        st.dataframe([{"Email": r["Email"], "Trạng thái": r["Trạng thái"], "OTP": r["OTP"], "Tiêu đề": r["Tiêu đề"]} for r in results], use_container_width=True)

        st.subheader("Chi tiết nội dung thư")
        for r in results:
            if r["Nội dung"]:
                with st.expander(f"📩 {r['Email']} | OTP: {r['OTP']} | {r['Tiêu đề']}"):
                    st.text(r["Nội dung"])