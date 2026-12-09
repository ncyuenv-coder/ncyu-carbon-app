"""Google OAuth credentials and Gmail API delivery; never stores secret values.

Each delivery owns its HTTP session. The non-idempotent send request is never
retried automatically. A lost response is reported as uncertain, not failed.
"""
from dataclasses import dataclass
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.policy import SMTP
from email.utils import formatdate, make_msgid
import base64
import re
import threading
import time

from google.auth.exceptions import RefreshError
from google.auth.transport.requests import AuthorizedSession
from google.oauth2.credentials import Credentials
from requests.adapters import HTTPAdapter

GOOGLE_SCOPES = (
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/gmail.send",
)
SEND_URL = "https://gmail.googleapis.com/gmail/v1/users/me/messages/send"
ABOUT_URL = "https://www.googleapis.com/drive/v3/about"
_send_lock = threading.Lock()
_last_send = 0.0


class GoogleConfigurationError(ValueError):
    """Safe-to-display configuration error; never includes supplied values."""


def _secrets(secrets=None):
    if secrets is not None:
        return secrets
    import streamlit as st
    return st.secrets


def get_google_credentials(scopes=None, *, secrets=None):
    try:
        cfg = _secrets(secrets)["gcp_oauth"]
        values = {key: cfg[key] for key in ("client_id", "client_secret", "refresh_token")}
        if any(not isinstance(value, str) or not value.strip() for value in values.values()):
            raise ValueError
    except Exception:
        raise GoogleConfigurationError("請管理員檢查 Secrets 的 [gcp_oauth] 三項憑證設定。") from None
    return Credentials(token=None, token_uri="https://oauth2.googleapis.com/token",
                       scopes=scopes, **values)


def _mailbox(value):
    # These pages send to one mailbox at a time; reject lists and header injection.
    value = str(value).strip()
    if not re.fullmatch(r"[^\s@<>(),;:\"\\]+@[^\s@<>(),;:\"\\]+\.[^\s@<>(),;:\"\\]+", value):
        raise GoogleConfigurationError("信箱格式無效，請填寫單一完整電子郵件地址。")
    return value


@dataclass(frozen=True)
class SendResult:
    status: str  # accepted, failed, uncertain
    message: str
    message_id: str = ""
    reference: str = ""  # RFC Message-ID, useful for manual Sent-folder checks

    @property
    def ok(self):
        return self.status == "accepted"

    @property
    def uncertain(self):
        return self.status == "uncertain"


def _wait_for_send_slot():
    global _last_send
    with _send_lock:
        delay = 2.0 - (time.monotonic() - _last_send)
        if delay > 0:
            time.sleep(delay)
        _last_send = time.monotonic()


def _http_error(status, *, attempted, reference):
    if attempted and (status >= 500 or status in (408,)):
        return SendResult("uncertain", "寄送結果待確認；請先查看辦公室 Gmail 的寄件備份，勿直接重寄。", reference=reference)
    messages = {
        400: "請求內容不符規格，請檢查信箱及郵件內容。",
        401: "Google 授權未通過，請管理員檢查 OAuth 憑證。",
        403: "Google 拒絕操作；請檢查 API 啟用、授權範圍、帳號權限與配額。",
        429: "已達 Google 使用限制，請稍後再由管理員確認是否重送。",
    }
    stage = "Gmail API" if attempted else "寄件帳號確認（尚未寄信）"
    return SendResult("failed", f"{stage} HTTP {status}：" + messages.get(status, "Google 未完成此操作，請管理員檢查。"), reference=reference)


def send_html_email(to_email, subject, html_body, *, secrets=None):
    """Send via Gmail users.messages.send with the office user's OAuth token.

    Drive about verifies the configured sender without requesting Gmail read
    scopes. 200 + a message id means API acceptance, not guaranteed delivery.
    """
    attempted = False
    reference = ""
    try:
        recipient = _mailbox(to_email)
        subject = str(subject)
        if "\r" in subject or "\n" in subject:
            raise GoogleConfigurationError("郵件主旨不得含換行字元。")
        config = _secrets(secrets)
        try:
            sender = _mailbox(config["gmail"]["sender_email"])
        except Exception:
            raise GoogleConfigurationError("請設定 Secrets 的 [gmail] sender_email 為辦公室 Gmail。") from None
        credentials = get_google_credentials(GOOGLE_SCOPES, secrets=config)
        msg = MIMEMultipart("alternative")
        msg["From"], msg["To"], msg["Subject"] = sender, recipient, subject
        msg["Date"] = formatdate(localtime=False)
        reference = make_msgid(domain=sender.split("@", 1)[1])
        msg["Message-ID"] = reference
        msg.attach(MIMEText(str(html_body), "html", "utf-8"))
        raw = base64.urlsafe_b64encode(msg.as_bytes(policy=SMTP)).decode("ascii")

        # No shared transport across Streamlit sessions; no automatic POST replay.
        with AuthorizedSession(credentials, max_refresh_attempts=0) as session:
            session.mount("https://", HTTPAdapter(max_retries=0))
            identity = session.get(ABOUT_URL, params={"fields": "user(emailAddress)"},
                                   timeout=(10, 30), allow_redirects=False)
            if identity.status_code != 200:
                return _http_error(identity.status_code, attempted=False, reference=reference)
            actual_sender = identity.json().get("user", {}).get("emailAddress", "")
            if actual_sender.casefold() != sender.casefold():
                return SendResult("failed", "OAuth 帳號與設定的辦公室寄件信箱不一致，已停止寄信。", reference=reference)
            _wait_for_send_slot()
            attempted = True
            response = session.post(SEND_URL, json={"raw": raw}, timeout=(10, 60), allow_redirects=False)
            if response.status_code != 200:
                return _http_error(response.status_code, attempted=True, reference=reference)
            message_id = response.json().get("id")
            if not isinstance(message_id, str) or not message_id:
                return SendResult("uncertain", "Google 未回傳郵件識別碼；請先查看寄件備份，勿直接重寄。", reference=reference)
            return SendResult("accepted", "Gmail API 已接受寄送。", message_id, reference)
    except GoogleConfigurationError as exc:
        return SendResult("failed", str(exc), reference=reference)
    except RefreshError:
        return SendResult("failed", "Google OAuth 更新授權失敗；請管理員檢查憑證是否匹配、失效或遭撤銷。", reference=reference)
    except Exception:
        if attempted:
            return SendResult("uncertain", "寄送途中連線中斷或回應無法辨識；請先查看寄件備份，勿直接重寄。", reference=reference)
        return SendResult("failed", "寄件前的 Google 連線或帳號確認失敗，尚未寄信。", reference=reference)


def record_delivery(report, recipient, result):
    report.append({"收件人": str(recipient), "狀態": result.status,
                   "說明": result.message, "Gmail 郵件 ID": result.message_id,
                   "郵件追蹤碼": result.reference})


def show_delivery_report(report):
    import streamlit as st
    accepted = sum(row["狀態"] == "accepted" for row in report)
    failed = sum(row["狀態"] == "failed" for row in report)
    uncertain = sum(row["狀態"] == "uncertain" for row in report)
    text = f"寄送結果：成功（API 已接受）{accepted} 封、失敗 {failed} 封、待確認 {uncertain} 封。"
    (st.warning if failed or uncertain else st.success)(text)
    if uncertain:
        st.info("待確認的信件請先到辦公室 Gmail「寄件備份」核對收件人、主旨及時間，再決定是否重寄。")
    if report:
        with st.expander("查看寄送明細"):
            st.dataframe(report, use_container_width=True, hide_index=True)
