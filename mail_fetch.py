import json, urllib.parse, urllib.request
import email, imaplib
from email.header import decode_header

def get_graph_access_token(client_id: str, refresh_token: str) -> str:
    data = urllib.parse.urlencode({
        "client_id": client_id,
        "refresh_token": refresh_token,
        "grant_type": "refresh_token",
        "scope": "https://graph.microsoft.com/Mail.Read offline_access",
    }).encode("utf-8")
    req = urllib.request.Request(
        "https://login.microsoftonline.com/common/oauth2/v2.0/token",
        data=data,
        headers={"Content-Type": "application/x-www-form-urlencoded"},
    )
    with urllib.request.urlopen(req, timeout=20) as r:
        return json.loads(r.read().decode("utf-8"))["access_token"]

def list_latest_messages(access_token: str, top: int = 5):
    req = urllib.request.Request(
        f"https://graph.microsoft.com/v1.0/me/messages?$top={top}&$select=subject,from,receivedDateTime,bodyPreview",
        headers={"Authorization": f"Bearer {access_token}"},
    )
    with urllib.request.urlopen(req, timeout=20) as r:
        return json.loads(r.read().decode("utf-8")).get("value", [])

def fetch_latest_imap(host: str, user: str, password: str, limit: int = 3):
    mail = imaplib.IMAP4_SSL(host, 993)
    mail.login(user, password)
    mail.select("INBOX")
    _, data = mail.search(None, "ALL")
    ids = data[0].split()[-limit:]
    out = []
    for mid in reversed(ids):
        _, msg_data = mail.fetch(mid, "(RFC822)")
        msg = email.message_from_bytes(msg_data[0][1])
        subj_parts = decode_header(msg.get("Subject", ""))
        subj = "".join(
            (p.decode(enc or "utf-8", "replace") if isinstance(p, bytes) else p)
            for p, enc in subj_parts
        )
        out.append({"from": msg.get("From", ""), "subject": subj})
    mail.logout()
    return out
