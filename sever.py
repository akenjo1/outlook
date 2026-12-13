#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
OutlookMail Pro - Backend Server (Zero External Dependencies)
-------------------------------------------------------------
Chức năng:
1. Vượt qua hoàn toàn lỗi CORS & AADSTS9002326 của Microsoft bằng cách đổi Refresh Token trên Server.
2. Tự động nhận diện & chuyển đổi giữa 3 phương thức đọc mail thật:
   - IMAP XOAUTH2 (outlook.office365.com:993) -> Đọc được cả INBOX & Junk/Spam cho mọi client_id Desktop (9e5f94bc..., v.v.)
   - Microsoft Graph API (graph.microsoft.com/v1.0/me/messages)
   - Outlook REST API v2.0 (outlook.office.com/api/v2.0/me/messages)
3. Phục vụ trực tiếp giao diện web `outlook_reader.html` (hoặc `index.html`) trên cùng 1 cổng,
   giấu 100% mã nguồn thuật toán đọc mail ở phía máy chủ (người dùng F12 không thể thấy code backend).
4. Không cần cài thêm bất kỳ thư viện ngoài nào (100% thư viện chuẩn Python 3).
"""

import os
import sys
import re
import json
import html
import ssl
import imaplib
import email
from email import policy
from email.header import decode_header
from email.utils import parsedate_to_datetime, parseaddr
from datetime import datetime, timezone
from urllib import request, parse, error
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler

# Thư mục hiện tại chứa server.py và outlook_reader.html
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Biến toàn cục lưu trạng thái luồng đọc ưu tiên (khi người dùng bấm nút "Cập nhật")
ENGINE_STATE = {
    "profile_version": 1,
    "preferred_strategy_index": 0
}

# Danh sách các chiến lược đổi Refresh Token -> Access Token của Microsoft
TOKEN_STRATEGIES = [
    {
        "id": "consumers_default",
        "name": "Microsoft Consumers OAuth2 (Tự giữ Scope gốc - Chuẩn Hotmail)",
        "url": "https://login.microsoftonline.com/consumers/oauth2/v2.0/token",
        "scope": ""
    },
    {
        "id": "common_imap",
        "name": "Microsoft Common OAuth2 (IMAP XOAUTH2)",
        "url": "https://login.microsoftonline.com/common/oauth2/v2.0/token",
        "scope": "https://outlook.office.com/IMAP.AccessAsUser.All offline_access"
    },
    {
        "id": "consumers_imap",
        "name": "Microsoft Consumers OAuth2 (IMAP XOAUTH2)",
        "url": "https://login.microsoftonline.com/consumers/oauth2/v2.0/token",
        "scope": "https://outlook.office.com/IMAP.AccessAsUser.All offline_access"
    },
    {
        "id": "common_default",
        "name": "Microsoft Common OAuth2 (Tự giữ Scope gốc)",
        "url": "https://login.microsoftonline.com/common/oauth2/v2.0/token",
        "scope": ""
    },
    {
        "id": "common_graph",
        "name": "Microsoft Graph API v2.0 (Mail.Read)",
        "url": "https://login.microsoftonline.com/common/oauth2/v2.0/token",
        "scope": "https://graph.microsoft.com/Mail.Read offline_access"
    },
    {
        "id": "live_legacy",
        "name": "Microsoft Live OAuth2 Legacy (login.live.com)",
        "url": "https://login.live.com/oauth20_token.srf",
        "scope": ""
    }
]


def http_request_json(url, method="GET", headers=None, form_data=None, timeout=15):
    """
    Hàm gửi HTTP/HTTPS request an toàn bằng urllib chuẩn của Python.
    Trả về tuple: (status_code, json_dict_or_raw_dict)
    """
    req_headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) OutlookMailPro/2.0",
        "Accept": "application/json"
    }
    if headers:
        req_headers.update(headers)

    data_bytes = None
    if form_data is not None:
        data_bytes = parse.urlencode(form_data).encode("utf-8")
        req_headers["Content-Type"] = "application/x-www-form-urlencoded"

    req = request.Request(url, data=data_bytes, headers=req_headers, method=method)
    ctx = ssl.create_default_context()

    try:
        with request.urlopen(req, timeout=timeout, context=ctx) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
            try:
                return resp.status, json.loads(raw)
            except Exception:
                return resp.status, {"raw": raw}
    except error.HTTPError as e:
        raw = e.read().decode("utf-8", errors="replace") if e.fp else ""
        try:
            return e.code, json.loads(raw)
        except Exception:
            return e.code, {"error": f"HTTP {e.code}", "raw": raw}
    except Exception as e:
        return 0, {"error": "network_error", "error_description": str(e)}


def exchange_oauth2_token(client_id, refresh_token, strategy):
    """
    Đổi refresh_token lấy access_token theo chiến lược chỉ định.
    """
    payload = {
        "client_id": client_id,
        "refresh_token": refresh_token,
        "grant_type": "refresh_token"
    }
    if strategy.get("scope"):
        payload["scope"] = strategy["scope"]

    status, data = http_request_json(strategy["url"], method="POST", form_data=payload, timeout=12)
    if status == 200 and data.get("access_token"):
        return True, data, None

    err_code = data.get("error", f"HTTP_{status}")
    err_desc = data.get("error_description") or data.get("raw") or str(err_code)
    return False, None, f"{err_code}: {err_desc}"


def fetch_via_graph_api(access_token, limit=15):
    """
    Đọc hộp thư qua Microsoft Graph API v1.0.
    """
    url = (
        f"https://graph.microsoft.com/v1.0/me/messages"
        f"?$top={limit}&$orderby=receivedDateTime%20desc"
        f"&$select=id,subject,from,receivedDateTime,bodyPreview,body"
    )
    status, data = http_request_json(
        url,
        method="GET",
        headers={"Authorization": f"Bearer {access_token}"},
        timeout=15
    )
    if status != 200 or not isinstance(data.get("value"), list):
        err_msg = data.get("error", {}).get("message") if isinstance(data.get("error"), dict) else str(data)
        raise RuntimeError(f"Graph API HTTP {status}: {err_msg}")

    messages = []
    for idx, item in enumerate(data["value"]):
        from_obj = (item.get("from") or {}).get("emailAddress") or {}
        body_obj = item.get("body") or {}
        body_content = body_obj.get("content") or ""
        if body_obj.get("contentType", "").lower() == "text":
            body_html = f"<pre style='white-space:pre-wrap;font-family:sans-serif;'>{html.escape(body_content)}</pre>"
        else:
            body_html = body_content

        messages.append({
            "id": item.get("id") or f"graph_{idx}",
            "subject": item.get("subject") or "(Không có tiêu đề)",
            "senderName": from_obj.get("name") or from_obj.get("address") or "Không rõ",
            "senderAddress": from_obj.get("address") or "",
            "dateStr": item.get("receivedDateTime") or datetime.now(timezone.utc).isoformat(),
            "bodyHtml": body_html,
            "preview": item.get("bodyPreview") or strip_html(body_html)[:160],
            "folder": "Inbox"
        })
    return messages


def fetch_via_outlook_rest(access_token, limit=15):
    """
    Đọc hộp thư qua Outlook REST API v2.0 (dự phòng cho token outlook.office.com).
    """
    url = f"https://outlook.office.com/api/v2.0/me/messages?$top={limit}&$orderby=ReceivedDateTime%20desc"
    status, data = http_request_json(
        url,
        method="GET",
        headers={"Authorization": f"Bearer {access_token}"},
        timeout=15
    )
    if status != 200 or not isinstance(data.get("value"), list):
        raise RuntimeError(f"Outlook REST HTTP {status}")

    messages = []
    for idx, item in enumerate(data["value"]):
        from_obj = (item.get("From") or {}).get("EmailAddress") or {}
        body_obj = item.get("Body") or {}
        body_content = body_obj.get("Content") or ""
        if body_obj.get("ContentType", "").lower() == "text":
            body_html = f"<pre style='white-space:pre-wrap;font-family:sans-serif;'>{html.escape(body_content)}</pre>"
        else:
            body_html = body_content

        messages.append({
            "id": item.get("Id") or f"rest_{idx}",
            "subject": item.get("Subject") or "(Không có tiêu đề)",
            "senderName": from_obj.get("Name") or from_obj.get("Address") or "Không rõ",
            "senderAddress": from_obj.get("Address") or "",
            "dateStr": item.get("ReceivedDateTime") or datetime.now(timezone.utc).isoformat(),
            "bodyHtml": body_html,
            "preview": item.get("BodyPreview") or strip_html(body_html)[:160],
            "folder": "Inbox"
        })
    return messages


def decode_mime_str(value):
    """
    Giải mã tiêu đề / tên người gửi có ký tự tiếng Việt / UTF-8 / Base64 / Quoted-Printable.
    """
    if not value:
        return ""
    try:
        parts = decode_header(str(value))
        decoded = []
        for chunk, charset in parts:
            if isinstance(chunk, bytes):
                enc = charset or "utf-8"
                try:
                    decoded.append(chunk.decode(enc, errors="replace"))
                except LookupError:
                    decoded.append(chunk.decode("utf-8", errors="replace"))
            else:
                decoded.append(str(chunk))
        return "".join(decoded).strip()
    except Exception:
        return str(value).strip()


def strip_html(raw_html):
    """
    Loại bỏ thẻ HTML để lấy đoạn xem trước (preview) sạch đẹp.
    """
    if not raw_html:
        return ""
    text = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", raw_html)
    text = re.sub(r"(?s)<[^>]+>", " ", text)
    text = html.unescape(text)
    return re.sub(r"\s+", " ", text).strip()


def extract_body_from_email_message(msg):
    """
    Tách nội dung HTML (ưu tiên) hoặc Plain Text từ email MIME.
    """
    html_part = ""
    text_part = ""

    if msg.is_multipart():
        for part in msg.walk():
            content_type = (part.get_content_type() or "").lower()
            disposition = str(part.get("Content-Disposition") or "").lower()
            if "attachment" in disposition:
                continue
            try:
                payload = part.get_payload(decode=True)
                if payload is None:
                    continue
                charset = part.get_content_charset() or "utf-8"
                try:
                    decoded_text = payload.decode(charset, errors="replace")
                except LookupError:
                    decoded_text = payload.decode("utf-8", errors="replace")

                if content_type == "text/html" and not html_part:
                    html_part = decoded_text
                elif content_type == "text/plain" and not text_part:
                    text_part = decoded_text
            except Exception:
                continue
    else:
        try:
            payload = msg.get_payload(decode=True)
            if payload is not None:
                charset = msg.get_content_charset() or "utf-8"
                try:
                    decoded_text = payload.decode(charset, errors="replace")
                except LookupError:
                    decoded_text = payload.decode("utf-8", errors="replace")
                if (msg.get_content_type() or "").lower() == "text/html":
                    html_part = decoded_text
                else:
                    text_part = decoded_text
        except Exception:
            pass

    if html_part:
        return html_part, strip_html(html_part)[:180]
    if text_part:
        safe_html = f"<pre style='white-space:pre-wrap;font-family:sans-serif;line-height:1.6;'>{html.escape(text_part)}</pre>"
        return safe_html, re.sub(r"\s+", " ", text_part).strip()[:180]
    return "<p>(Thư không có nội dung văn bản)</p>", ""


def parse_date_safe(date_header):
    """
    Chuyển header Date của email sang (timestamp_utc, iso_string).
    """
    if not date_header:
        now = datetime.now(timezone.utc)
        return now.timestamp(), now.isoformat()
    try:
        dt = parsedate_to_datetime(date_header)
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return dt.timestamp(), dt.astimezone(timezone.utc).isoformat()
    except Exception:
        now = datetime.now(timezone.utc)
        return now.timestamp(), now.isoformat()


def fetch_via_imap_xoauth2(email_addr, access_token, inbox_limit=12, junk_limit=6):
    """
    Kết nối trực tiếp IMAP SSL (outlook.office365.com:993) bằng cơ chế XOAUTH2.
    Đọc được cả hộp thư đến (INBOX) lẫn thư rác (Junk/Spam) cho các Hotmail dùng token IMAP.
    """
    host = "outlook.office365.com"
    port = 993

    try:
        imap = imaplib.IMAP4_SSL(host, port, timeout=15)
    except TypeError:
        imap = imaplib.IMAP4_SSL(host, port)

    try:
        # Lưu ý: imaplib.authenticate() tự động mã hóa Base64 dữ liệu bytes trả về từ callback
        auth_bytes = f"user={email_addr}\x01auth=Bearer {access_token}\x01\x01".encode("utf-8")
        state = {"sent": False}

        def xoauth2_callback(_challenge):
            if not state["sent"]:
                state["sent"] = True
                return auth_bytes
            return b""

        typ, _ = imap.authenticate("XOAUTH2", xoauth2_callback)
        if typ != "OK":
            raise RuntimeError("Xác thực IMAP XOAUTH2 thất bại.")

        collected = []
        folders_to_check = [
            ("INBOX", "Inbox", inbox_limit),
            ("Junk", "Junk", junk_limit),
        ]

        for imap_folder, display_label, max_count in folders_to_check:
            try:
                status, _ = imap.select(f'"{imap_folder}"', readonly=True)
                if status != "OK":
                    # Thử tên dự phòng cho thư mục Junk
                    if imap_folder == "Junk":
                        status, _ = imap.select('"Junk Email"', readonly=True)
                    if status != "OK":
                        continue

                typ, data = imap.search(None, "ALL")
                if typ != "OK" or not data or not data[0]:
                    continue

                msg_ids = data[0].split()
                latest_ids = list(reversed(msg_ids[-max_count:]))

                for seq_id in latest_ids:
                    try:
                        # Dùng BODY.PEEK[] để đọc thư mà không làm đổi trạng thái Chưa đọc
                        f_typ, msg_data = imap.fetch(seq_id, "(BODY.PEEK[])")
                        if f_typ != "OK" or not msg_data:
                            continue

                        raw_email = None
                        for part_tuple in msg_data:
                            if isinstance(part_tuple, tuple) and len(part_tuple) >= 2 and isinstance(part_tuple[1], bytes):
                                raw_email = part_tuple[1]
                                break

                        if not raw_email:
                            continue

                        parsed_msg = email.message_from_bytes(raw_email, policy=policy.default)
                        subject = decode_mime_str(parsed_msg.get("Subject")) or "(Không có tiêu đề)"
                        raw_from = decode_mime_str(parsed_msg.get("From"))
                        sender_name, sender_addr = parseaddr(raw_from)
                        sender_name = sender_name or sender_addr or "Không rõ"
                        ts, iso_date = parse_date_safe(parsed_msg.get("Date"))
                        body_html, preview = extract_body_from_email_message(parsed_msg)

                        collected.append({
                            "id": f"imap_{display_label}_{seq_id.decode('ascii', errors='ignore')}",
                            "subject": subject,
                            "senderName": sender_name,
                            "senderAddress": sender_addr,
                            "dateStr": iso_date,
                            "bodyHtml": body_html,
                            "preview": preview,
                            "folder": display_label,
                            "_ts": ts
                        })
                    except Exception:
                        continue
            except Exception:
                continue

        # Sắp xếp toàn bộ thư (Inbox + Junk) theo thời gian mới nhất lên đầu
        collected.sort(key=lambda x: x.get("_ts", 0), reverse=True)
        for item in collected:
            item.pop("_ts", None)

        return collected
    finally:
        try:
            imap.logout()
        except Exception:
            pass


def read_hotmail_auto(email_addr, refresh_token, client_id, preferred_idx=None):
    """
    Bộ máy đọc mail tự động hoàn toàn (Auto-Adaptive Engine):
    Tự động thử các luồng OAuth2 Token & tự chọn giao thức đọc phù hợp (Graph API / IMAP XOAUTH2 / Outlook REST).
    """
    if not email_addr or not refresh_token or not client_id:
        return {
            "ok": False,
            "error": "Thiếu thông tin email, refresh_token hoặc client_id.",
            "errorCode": "missing_fields"
        }

    idx = ENGINE_STATE["preferred_strategy_index"] if preferred_idx is None else int(preferred_idx)
    idx = idx % len(TOKEN_STRATEGIES)
    ordered_strategies = TOKEN_STRATEGIES[idx:] + TOKEN_STRATEGIES[:idx]

    last_errors = []
    invalid_grant_count = 0

    for strat in ordered_strategies:
        ok_token, token_data, token_err = exchange_oauth2_token(client_id, refresh_token, strat)
        if not ok_token:
            last_errors.append(f"[{strat['id']}] {token_err}")
            if token_err and "invalid_grant" in token_err.lower():
                invalid_grant_count += 1
            continue

        access_token = token_data["access_token"]
        granted_scope = (token_data.get("scope") or "").lower()

        # Xác định thứ tự giao thức đọc dựa trên Scope thực tế Microsoft cấp
        protocols = []
        if "imap" in granted_scope or "outlook.office.com" in granted_scope:
            protocols = ["imap", "rest", "graph"]
        elif "graph.microsoft.com" in granted_scope or "mail.read" in granted_scope:
            protocols = ["graph", "imap", "rest"]
        else:
            # Mặc định thử IMAP trước cho Hotmail Desktop Client ID, sau đó Graph và REST
            protocols = ["imap", "graph", "rest"]

        for proto in protocols:
            try:
                if proto == "imap":
                    msgs = fetch_via_imap_xoauth2(email_addr, access_token)
                    return {
                        "ok": True,
                        "messages": msgs,
                        "method": f"IMAP XOAUTH2 ({strat['name']})",
                        "protocol": "IMAP"
                    }
                elif proto == "graph":
                    msgs = fetch_via_graph_api(access_token)
                    return {
                        "ok": True,
                        "messages": msgs,
                        "method": f"Microsoft Graph API ({strat['name']})",
                        "protocol": "GRAPH"
                    }
                elif proto == "rest":
                    msgs = fetch_via_outlook_rest(access_token)
                    return {
                        "ok": True,
                        "messages": msgs,
                        "method": f"Outlook REST v2.0 ({strat['name']})",
                        "protocol": "REST"
                    }
            except Exception as proto_err:
                last_errors.append(f"[{strat['id']}->{proto}] {str(proto_err)}")
                continue

    # Phân tích nguyên nhân lỗi thân thiện để báo rõ cho người dùng
    joined_errs = " | ".join(last_errors[-3:])
    if invalid_grant_count > 0:
        friendly = (
            "Refresh Token đã hết hạn, bị thu hồi hoặc tài khoản đã bị khóa/đổi mật khẩu (invalid_grant). "
            "Hãy kiểm tra lại chuỗi token hoặc tài khoản Hotmail."
        )
        code = "invalid_grant"
    elif "unauthorized_client" in joined_errs.lower() or "invalid_client" in joined_errs.lower():
        friendly = "Client ID không hợp lệ hoặc không khớp với Refresh Token này."
        code = "invalid_client"
    else:
        friendly = f"Không thể đọc hộp thư qua OAuth2/IMAP. Chi tiết: {joined_errs[:260]}"
        code = "read_failed"

    return {
        "ok": False,
        "error": friendly,
        "errorCode": code,
        "details": last_errors[-4:]
    }


def resolve_frontend_html_path():
    """
    Tìm file giao diện HTML trong cùng thư mục để phục vụ người dùng.
    """
    for filename in ("outlook_reader.html", "index.html"):
        full_path = os.path.join(BASE_DIR, filename)
        if os.path.isfile(full_path):
            return full_path
    return None


class OutlookMailHandler(BaseHTTPRequestHandler):
    """
    Bộ xử lý HTTP Request cho cả Frontend (HTML) và Backend API (/api/*).
    """

    def log_message(self, format_str, *args):
        # Ghi log gọn gàng trên Console Server
        sys.stdout.write(f"[{datetime.now().strftime('%H:%M:%S')}] {self.address_string()} - {format_str % args}\n")
        sys.stdout.flush()

    def _send_cors_headers(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type, Authorization")
        self.send_header("X-Content-Type-Options", "nosniff")

    def _send_json(self, status_code, payload):
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status_code)
        self._send_cors_headers()
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_OPTIONS(self):
        self.send_response(204)
        self._send_cors_headers()
        self.end_headers()

    def do_GET(self):
        req_path = parse.urlparse(self.path).path

        # Health check endpoint cho Render / Railway / VPS
        if req_path == "/api/health":
            self._send_json(200, {
                "ok": True,
                "status": "running",
                "profileVersion": ENGINE_STATE["profile_version"],
                "activeStrategy": TOKEN_STRATEGIES[ENGINE_STATE["preferred_strategy_index"]]["name"]
            })
            return

        # Phục vụ giao diện web tại trang chủ "/"
        if req_path in ("/", "/index.html", "/outlook_reader.html"):
            html_path = resolve_frontend_html_path()
            if not html_path:
                self._send_json(404, {
                    "ok": False,
                    "error": "Không tìm thấy file outlook_reader.html hoặc index.html cùng thư mục với server.py"
                })
                return

            try:
                with open(html_path, "rb") as f:
                    content = f.read()
                self.send_response(200)
                self._send_cors_headers()
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(content)))
                self.end_headers()
                self.wfile.write(content)
            except Exception as e:
                self._send_json(500, {"ok": False, "error": str(e)})
            return

        # Chặn tuyệt đối truy cập các file mã nguồn (.py, .env, .md, v.v.)
        self._send_json(404, {"ok": False, "error": "Not Found"})

    def do_POST(self):
        req_path = parse.urlparse(self.path).path

        try:
            content_length = int(self.headers.get("Content-Length", "0"))
            raw_body = self.rfile.read(content_length) if content_length > 0 else b"{}"
            body = json.loads(raw_body.decode("utf-8", errors="replace"))
        except Exception:
            self._send_json(400, {"ok": False, "error": "Dữ liệu JSON gửi lên không hợp lệ."})
            return

        # API đọc hộp thư thật cho 1 tài khoản (Graph API + IMAP XOAUTH2 + Outlook REST)
        if req_path == "/api/read-mail":
            email_addr = (body.get("email") or "").strip()
            refresh_token = (body.get("refreshToken") or "").strip()
            client_id = (body.get("clientId") or "").strip()
            pref_idx = body.get("preferredStrategyIndex")

            result = read_hotmail_auto(email_addr, refresh_token, client_id, preferred_idx=pref_idx)
            self._send_json(200, result)
            return

        # API nút "Cập nhật": xoay vòng & tối ưu hóa chiến lược đọc mail mới nhất trên Server
        if req_path == "/api/update-method":
            ENGINE_STATE["preferred_strategy_index"] = (
                ENGINE_STATE["preferred_strategy_index"] + 1
            ) % len(TOKEN_STRATEGIES)
            ENGINE_STATE["profile_version"] += 1
            strat = TOKEN_STRATEGIES[ENGINE_STATE["preferred_strategy_index"]]

            self._send_json(200, {
                "ok": True,
                "profileVersion": ENGINE_STATE["profile_version"],
                "preferredStrategyIndex": ENGINE_STATE["preferred_strategy_index"],
                "strategyName": strat["name"]
            })
            return

        self._send_json(404, {"ok": False, "error": "API endpoint không tồn tại."})


def main():
    port = int(os.environ.get("PORT", "3000"))
    host = "0.0.0.0"
    server = ThreadingHTTPServer((host, port), OutlookMailHandler)
    print("============================================================")
    print("  OutlookMail Pro Server Đang Chạy (Graph + IMAP XOAUTH2)")
    print(f"  Truy cập trên máy tính : http://localhost:{port}")
    print(f"  Lắng nghe toàn mạng    : http://{host}:{port}")
    print("============================================================")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nĐang tắt server...")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
