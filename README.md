# Programmatic Email Retrieval Guide: Outlook OAuth2 / Graph API & Firstmail / GMX IMAP

> Developer reference for reading verification emails programmatically after Microsoft retired basic IMAP password auth on Outlook / Hotmail, alongside standard IMAP/SSL examples for Firstmail & GMX mailboxes.

---

## 1. Outlook / Hotmail Modern Auth (OAuth2 Refresh Token -> Graph API)

Microsoft disabled legacy basic IMAP username/password login for consumer Outlook/Hotmail accounts. Modern mailboxes deliver `email:password:refresh_token:client_id`. Use the `refresh_token` to obtain a fresh `access_token` cleanly (`mail_fetch.py` included in this repo):

```python
import json, urllib.parse, urllib.request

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
```

---

## 2. Standard IMAP/SSL Retrieval (Firstmail / GMX / Gmail App Password)

For mailboxes that support direct IMAP/SSL (such as `imap.firstmail.ltd:993`, `imap.gmx.com:993`, or Gmail with an App Password at `imap.gmail.com:993`):

```python
import email, imaplib
from email.header import decode_header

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
```

---

## 3. Splitting & Cleaning Bulk `email:pass:refresh_token:client_id` Lists

When importing hundreds of mailbox credentials into Python scripts or CSV sheets, avoid manual Excel splitting (which breaks on colons inside tokens and corrupts UTF-8):

- **Browser-Local Account & Mailbox Parser (Zero Upload, UTF-8 BOM CSV)**: https://goodhao.cc/en/tools/account-parser (中文版：https://goodhao.cc/tools/account-parser)
- **Protocol & Mailbox Tier Comparison**:
  - Outlook OAuth2 / Graph API Mailboxes: https://goodhao.cc/en/outlook-oauth2-email (中文：https://goodhao.cc/outlook-oauth2-email)
  - Firstmail IMAP Bulk Reference: https://goodhao.cc/en/firstmail-accounts (中文：https://goodhao.cc/firstmail-accounts)
  - GMX / Mail.com IMAP Reference: https://goodhao.cc/en/gmx-mail-accounts (中文：https://goodhao.cc/gmx-mail-accounts)

## License

MIT License
