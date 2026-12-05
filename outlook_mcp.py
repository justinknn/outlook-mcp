# /// script
# requires-python = ">=3.10"
# dependencies = ["mcp>=1.2,<2", "pywin32>=306"]
# ///
"""
Local MCP server for classic Outlook for Windows (OUTLOOK.EXE) via COM.

Works with every mailbox configured in Outlook (IMAP, Gmail, POP, Exchange)
without storing passwords or API keys: it just talks to the running Outlook.

Environment variables (all optional):
  OUTLOOK_MCP_ACCOUNTS    Comma-separated SMTP addresses or display names.
                          Only these accounts are visible. Use this to register
                          one MCP server per mailbox.
  OUTLOOK_MCP_ALLOW_SEND  "1" enables the send_draft tool. Off by default, so
                          Claude can only create drafts that you send yourself.
  OUTLOOK_MCP_MAX_BODY    Max characters of a message body returned (default 20000).
"""

from __future__ import annotations

import asyncio
import datetime as dt
import html
import os
import re
import tempfile
from concurrent.futures import ThreadPoolExecutor
from typing import Any

import pythoncom
import pywintypes
import win32com.client
from mcp.server.fastmcp import FastMCP

ALLOW_SEND = os.environ.get("OUTLOOK_MCP_ALLOW_SEND", "").strip().lower() in ("1", "true", "yes")
ACCOUNT_FILTER = [
    a.strip().lower() for a in os.environ.get("OUTLOOK_MCP_ACCOUNTS", "").split(",") if a.strip()
]
MAX_BODY = int(os.environ.get("OUTLOOK_MCP_MAX_BODY", "20000"))

# Outlook constants
OL_MAIL = 43
OL_FOLDER = {
    "inbox": 6, "posteingang": 6,
    "sent": 5, "gesendet": 5, "gesendete elemente": 5,
    "drafts": 16, "entwürfe": 16, "entwuerfe": 16,
    "deleted": 3, "trash": 3, "papierkorb": 3, "gelöschte elemente": 3,
    "junk": 23, "spam": 23, "junk-e-mail": 23,
    "outbox": 4, "postausgang": 4,
}
# COM errors that mean "Outlook was restarted / connection is stale"
STALE_ERRORS = {-2147023174, -2147417848, -2147023170, -2147220995}

# All COM calls run on one dedicated STA thread.
_executor = ThreadPoolExecutor(max_workers=1, initializer=pythoncom.CoInitialize)
_ns = None


def _namespace():
    global _ns
    if _ns is None:
        app = win32com.client.Dispatch("Outlook.Application")
        _ns = app.GetNamespace("MAPI")
    return _ns


async def _run(fn, *args, **kwargs):
    def call():
        global _ns
        try:
            return fn(*args, **kwargs)
        except pywintypes.com_error as e:
            if e.hresult in STALE_ERRORS:
                _ns = None
                return fn(*args, **kwargs)
            raise

    return await asyncio.get_running_loop().run_in_executor(_executor, call)


# ---------------------------------------------------------------- helpers

def _ts(value) -> str | None:
    try:
        if value is None or value.year >= 4500:  # Outlook uses 4501-01-01 for "none"
            return None
        return value.strftime("%Y-%m-%d %H:%M")
    except Exception:
        return None


def _naive(value) -> dt.datetime | None:
    try:
        return dt.datetime(value.year, value.month, value.day, value.hour, value.minute, value.second)
    except Exception:
        return None


def _accounts() -> list:
    result = []
    for acc in _namespace().Accounts:
        smtp = (acc.SmtpAddress or "").lower()
        name = (acc.DisplayName or "").lower()
        if ACCOUNT_FILTER and smtp not in ACCOUNT_FILTER and name not in ACCOUNT_FILTER:
            continue
        result.append(acc)
    return result


def _account(ident: str | None):
    accs = _accounts()
    if not accs:
        raise ValueError("No Outlook accounts available (check OUTLOOK_MCP_ACCOUNTS).")
    if not ident:
        if len(accs) == 1:
            return accs[0]
        names = ", ".join(a.SmtpAddress or a.DisplayName for a in accs)
        raise ValueError(f"Several accounts exist, specify 'account'. Available: {names}")
    key = ident.strip().lower()
    for a in accs:
        if key in ((a.SmtpAddress or "").lower(), (a.DisplayName or "").lower()):
            return a
    names = ", ".join(a.SmtpAddress or a.DisplayName for a in accs)
    raise ValueError(f"Account '{ident}' not found. Available: {names}")


def _store(acc):
    try:
        store = acc.DeliveryStore
        if store is not None:
            return store
    except Exception:
        pass
    for store in _namespace().Stores:
        if store.DisplayName.lower() in ((acc.SmtpAddress or "").lower(), (acc.DisplayName or "").lower()):
            return store
    raise ValueError(f"No mail store found for account {acc.DisplayName}.")


def _account_for_store_id(store_id: str):
    for acc in _accounts():
        try:
            if _store(acc).StoreID == store_id:
                return acc
        except Exception:
            continue
    return None


def _folder(store, path: str | None):
    path = (path or "inbox").strip().strip("/\\")
    key = path.lower()
    if key in OL_FOLDER:
        try:
            return store.GetDefaultFolder(OL_FOLDER[key])
        except Exception:
            pass  # some IMAP stores don't expose default folders: fall back to name lookup
    folder = store.GetRootFolder()
    for part in re.split(r"[/\\]", path):
        match = None
        for sub in folder.Folders:
            if sub.Name.lower() == part.lower():
                match = sub
                break
        if match is None:
            raise ValueError(f"Folder '{part}' not found under '{folder.FolderPath}'. Use list_folders.")
        folder = match
    return folder


def _rel_path(folder) -> str:
    # FolderPath looks like "\\store name\Inbox\Sub" -> "Inbox/Sub"
    parts = folder.FolderPath.lstrip("\\").split("\\")
    return "/".join(parts[1:])


def _smtp_of_address_entry(entry, fallback: str) -> str:
    try:
        if entry is not None and entry.Type == "EX":
            user = entry.GetExchangeUser()
            if user is not None:
                return user.PrimarySmtpAddress
    except Exception:
        pass
    return fallback


def _sender_email(item) -> str:
    try:
        if item.SenderEmailType == "EX":
            return _smtp_of_address_entry(item.Sender, item.SenderEmailAddress)
        return item.SenderEmailAddress or ""
    except Exception:
        return ""


def _item_by_id(entry_id: str):
    ns = _namespace()
    try:
        return ns.GetItemFromID(entry_id)
    except Exception:
        for store in ns.Stores:
            try:
                return ns.GetItemFromID(entry_id, store.StoreID)
            except Exception:
                continue
    raise ValueError("Message not found (entry_id invalid or message was moved).")


def _summary(item, preview: bool = True) -> dict[str, Any]:
    d: dict[str, Any] = {"entry_id": item.EntryID, "subject": getattr(item, "Subject", "")}
    if item.Class == OL_MAIL:
        d.update(
            from_name=item.SenderName,
            from_email=_sender_email(item),
            to=item.To,
            received=_ts(item.ReceivedTime),
            unread=bool(item.UnRead),
            flagged=bool(getattr(item, "IsMarkedAsTask", False)),
            attachments=item.Attachments.Count,
        )
        if preview:
            body = (item.Body or "").strip()
            d["preview"] = re.sub(r"\s+", " ", body)[:200]
    else:
        d["type"] = getattr(item, "MessageClass", "unknown")
        d["received"] = _ts(getattr(item, "ReceivedTime", None))
    return d


def _iter_sorted(items, limit: int, since: dt.datetime | None = None):
    try:
        items.Sort("[ReceivedTime]", True)
    except Exception:
        pass
    item = items.GetFirst()
    count = 0
    while item is not None and count < limit:
        if since is not None:
            rt = _naive(getattr(item, "ReceivedTime", None))
            if rt is not None and rt < since:
                break
        yield item
        count += 1
        item = items.GetNext()


def _set_send_account(mail, acc) -> None:
    try:
        # PROPERTYPUTREF on SendUsingAccount (DISPID 64209): reliable with late binding
        mail._oleobj_.Invoke(64209, 0, 8, 0, acc)
    except Exception:
        mail.SendUsingAccount = acc


def _prepend_text(mail, text: str, is_html: bool) -> None:
    if mail.BodyFormat == 2:  # HTML
        snippet = text if is_html else html.escape(text).replace("\n", "<br>")
        body = mail.HTMLBody
        m = re.search(r"<body[^>]*>", body, re.IGNORECASE)
        if m:
            mail.HTMLBody = body[: m.end()] + f"<div>{snippet}</div><br>" + body[m.end():]
        else:
            mail.HTMLBody = f"<div>{snippet}</div><br>" + body
    else:
        mail.Body = text + "\r\n\r\n" + (mail.Body or "")


def _walk_mail_folders(folder, depth: int, max_depth: int):
    yield folder, depth
    if depth >= max_depth:
        return
    for sub in folder.Folders:
        if sub.DefaultItemType == 0:  # mail folders only
            yield from _walk_mail_folders(sub, depth + 1, max_depth)


# ---------------------------------------------------------------- tool implementations

def _list_accounts():
    out = []
    for acc in _accounts():
        entry = {"display_name": acc.DisplayName, "email": acc.SmtpAddress}
        try:
            inbox = _folder(_store(acc), "inbox")
            entry["inbox_unread"] = inbox.UnReadItemCount
            entry["inbox_total"] = inbox.Items.Count
        except Exception as e:
            entry["error"] = str(e)
        out.append(entry)
    return {"accounts": out, "send_enabled": ALLOW_SEND}


def _list_folders(account, max_depth):
    store = _store(_account(account))
    root = store.GetRootFolder()
    out = []
    for sub in root.Folders:
        if sub.DefaultItemType != 0:
            continue
        for f, depth in _walk_mail_folders(sub, 1, max_depth):
            out.append({"path": _rel_path(f), "unread": f.UnReadItemCount, "total": f.Items.Count})
    return {"folders": out}


def _list_messages(account, folder, limit, unread_only, since_days, preview):
    f = _folder(_store(_account(account)), folder)
    items = f.Items
    if unread_only:
        items = items.Restrict("[UnRead] = True")
    since = dt.datetime.now() - dt.timedelta(days=since_days) if since_days else None
    return {
        "folder": _rel_path(f),
        "messages": [_summary(i, preview) for i in _iter_sorted(items, limit, since)],
    }


SEARCH_FIELDS = {
    "subject": ['"urn:schemas:httpmail:subject"'],
    "body": ['"urn:schemas:httpmail:textdescription"'],
    "from": ['"urn:schemas:httpmail:fromname"', '"http://schemas.microsoft.com/mapi/proptag/0x0C1F001F"'],
    "to": ['"urn:schemas:httpmail:displayto"'],
}


def _search_messages(query, account, folder, fields, limit, since_days):
    q = query.replace("'", "''")
    props = []
    for field in fields:
        if field not in SEARCH_FIELDS:
            raise ValueError(f"Unknown field '{field}'. Use: {', '.join(SEARCH_FIELDS)}")
        props += SEARCH_FIELDS[field]
    dasl = "@SQL=(" + " OR ".join(f"{p} LIKE '%{q}%'" for p in props) + ")"
    since = dt.datetime.now() - dt.timedelta(days=since_days) if since_days else None

    accounts = [_account(account)] if account else _accounts()
    results = []
    for acc in accounts:
        store = _store(acc)
        if folder == "*":
            folders = [f for top in store.GetRootFolder().Folders if top.DefaultItemType == 0
                       for f, _ in _walk_mail_folders(top, 1, 6)]
        else:
            try:
                folders = [_folder(store, folder)]
            except ValueError:
                if account:
                    raise
                continue
        for f in folders:
            try:
                items = f.Items.Restrict(dasl)
            except Exception:
                continue
            for item in _iter_sorted(items, limit, since):
                s = _summary(item, preview=True)
                s["account"] = acc.SmtpAddress
                s["folder"] = _rel_path(f)
                results.append(s)
    results.sort(key=lambda r: r.get("received") or "", reverse=True)
    return {"results": results[:limit]}


def _get_message(entry_id, max_chars):
    item = _item_by_id(entry_id)
    d = _summary(item, preview=False)
    d["folder"] = _rel_path(item.Parent)
    acc = _account_for_store_id(item.Parent.Store.StoreID)
    d["account"] = acc.SmtpAddress if acc else item.Parent.Store.DisplayName
    if item.Class == OL_MAIL:
        recips = {"to": [], "cc": [], "bcc": []}
        for r in item.Recipients:
            key = {1: "to", 2: "cc", 3: "bcc"}.get(r.Type, "to")
            recips[key].append({"name": r.Name, "email": _smtp_of_address_entry(r.AddressEntry, r.Address)})
        d["recipients"] = recips
        d["sent"] = _ts(item.SentOn)
        d["attachments"] = [
            {"index": a.Index, "name": a.FileName, "size": a.Size} for a in item.Attachments
        ]
        d["conversation_topic"] = item.ConversationTopic
    body = item.Body or ""
    limit = max_chars or MAX_BODY
    d["body"] = body[:limit]
    d["body_truncated"] = len(body) > limit
    return d


def _save_attachment(entry_id, index, directory):
    item = _item_by_id(entry_id)
    att = item.Attachments.Item(index)
    directory = directory or os.path.join(tempfile.gettempdir(), "outlook-mcp")
    os.makedirs(directory, exist_ok=True)
    name = re.sub(r'[<>:"/\\|?*]', "_", att.FileName)
    path = os.path.join(directory, name)
    att.SaveAsFile(path)
    return {"saved_to": path, "size": att.Size}


def _create_draft(account, to, subject, body, cc, bcc, is_html):
    acc = _account(account)
    try:
        mail = _folder(_store(acc), "drafts").Items.Add(0)  # 0 = olMailItem
    except Exception:
        mail = _namespace().Application.CreateItem(0)
    _set_send_account(mail, acc)
    mail.To = to or ""
    if cc:
        mail.CC = cc
    if bcc:
        mail.BCC = bcc
    mail.Subject = subject or ""
    if is_html:
        mail.HTMLBody = body
    else:
        mail.Body = body
    mail.Save()
    return {"entry_id": mail.EntryID, "account": acc.SmtpAddress, "folder": _rel_path(mail.Parent),
            "note": "Draft saved. Review and send it in Outlook."}


def _reply_draft(entry_id, body, reply_all, is_html):
    item = _item_by_id(entry_id)
    reply = item.ReplyAll() if reply_all else item.Reply()
    acc = _account_for_store_id(item.Parent.Store.StoreID)
    if acc is not None:
        _set_send_account(reply, acc)
    _prepend_text(reply, body, is_html)
    reply.Save()
    return {"entry_id": reply.EntryID, "to": reply.To, "subject": reply.Subject,
            "folder": _rel_path(reply.Parent), "note": "Reply draft saved. Review and send it in Outlook."}


def _forward_draft(entry_id, to, body, is_html):
    item = _item_by_id(entry_id)
    fwd = item.Forward()
    acc = _account_for_store_id(item.Parent.Store.StoreID)
    if acc is not None:
        _set_send_account(fwd, acc)
    fwd.To = to
    if body:
        _prepend_text(fwd, body, is_html)
    fwd.Save()
    return {"entry_id": fwd.EntryID, "to": fwd.To, "subject": fwd.Subject,
            "note": "Forward draft saved. Review and send it in Outlook."}


def _send_draft(entry_id):
    if not ALLOW_SEND:
        raise PermissionError("Sending is disabled. Set OUTLOOK_MCP_ALLOW_SEND=1 to enable it.")
    item = _item_by_id(entry_id)
    if item.Class != OL_MAIL or item.Sent:
        raise ValueError("Only unsent mail drafts can be sent.")
    info = {"to": item.To, "subject": item.Subject}
    item.Send()
    return {"sent": True, **info}


def _mark_read(entry_ids, read):
    done = []
    for eid in entry_ids:
        item = _item_by_id(eid)
        item.UnRead = not read
        item.Save()
        done.append(eid)
    return {"updated": len(done), "read": read}


def _set_flag(entry_id, flagged):
    item = _item_by_id(entry_id)
    if flagged:
        item.MarkAsTask(4)  # olMarkNoDate
    else:
        item.ClearTaskFlag()
    item.Save()
    return {"entry_id": entry_id, "flagged": flagged}


def _move_message(entry_ids, account, folder):
    target = _folder(_store(_account(account)), folder)
    moved = []
    for eid in entry_ids:
        moved.append(_item_by_id(eid).Move(target).EntryID)
    return {"moved": len(moved), "folder": _rel_path(target), "new_entry_ids": moved}


# ---------------------------------------------------------------- MCP tools

mcp = FastMCP(
    "outlook",
    instructions=(
        "Access to the user's local Outlook mailboxes. Start with list_accounts. "
        "Messages are identified by entry_id (changes when a message is moved). "
        "Folder names: 'inbox', 'sent', 'drafts', 'deleted', 'junk' or a path from list_folders "
        "like 'Inbox/Projects'. Prefer drafts over sending; send_draft only works when enabled."
    ),
)


@mcp.tool()
async def list_accounts() -> dict:
    """List the Outlook mail accounts with inbox unread/total counts."""
    return await _run(_list_accounts)


@mcp.tool()
async def list_folders(account: str | None = None, max_depth: int = 3) -> dict:
    """List mail folders of an account (email address or display name) with unread/total counts."""
    return await _run(_list_folders, account, max_depth)


@mcp.tool()
async def list_messages(
    account: str | None = None,
    folder: str = "inbox",
    limit: int = 20,
    unread_only: bool = False,
    since_days: int | None = None,
    preview: bool = True,
) -> dict:
    """List newest messages in a folder, newest first. since_days limits to the last N days."""
    return await _run(_list_messages, account, folder, min(limit, 200), unread_only, since_days, preview)


@mcp.tool()
async def search_messages(
    query: str,
    account: str | None = None,
    folder: str = "inbox",
    fields: list[str] | None = None,
    limit: int = 25,
    since_days: int | None = None,
) -> dict:
    """Search messages (substring match). account=None searches all accounts.
    folder='*' searches all mail folders (slower). fields: any of subject, body, from, to
    (default: subject, from, body)."""
    return await _run(
        _search_messages, query, account, folder, fields or ["subject", "from", "body"], min(limit, 200), since_days
    )


@mcp.tool()
async def get_message(entry_id: str, max_chars: int | None = None) -> dict:
    """Get a full message: headers, recipients, attachment list and plain-text body."""
    return await _run(_get_message, entry_id, max_chars)


@mcp.tool()
async def save_attachment(entry_id: str, index: int, directory: str | None = None) -> dict:
    """Save an attachment (index from get_message) to a local directory (default: %TEMP%/outlook-mcp)."""
    return await _run(_save_attachment, entry_id, index, directory)


@mcp.tool()
async def create_draft(
    account: str,
    to: str,
    subject: str,
    body: str,
    cc: str | None = None,
    bcc: str | None = None,
    html: bool = False,
) -> dict:
    """Create a new draft in the given account's Drafts folder. Multiple recipients: separate with ';'."""
    return await _run(_create_draft, account, to, subject, body, cc, bcc, html)


@mcp.tool()
async def reply_draft(entry_id: str, body: str, reply_all: bool = False, html: bool = False) -> dict:
    """Create a reply draft (quoted original kept below your text), sent from the same account."""
    return await _run(_reply_draft, entry_id, body, reply_all, html)


@mcp.tool()
async def forward_draft(entry_id: str, to: str, body: str = "", html: bool = False) -> dict:
    """Create a forward draft including the original's attachments."""
    return await _run(_forward_draft, entry_id, to, body, html)


@mcp.tool()
async def send_draft(entry_id: str) -> dict:
    """Send an existing draft. Only available when OUTLOOK_MCP_ALLOW_SEND=1."""
    return await _run(_send_draft, entry_id)


@mcp.tool()
async def mark_read(entry_ids: list[str], read: bool = True) -> dict:
    """Mark messages as read (read=True) or unread (read=False)."""
    return await _run(_mark_read, entry_ids, read)


@mcp.tool()
async def set_flag(entry_id: str, flagged: bool = True) -> dict:
    """Flag or unflag a message for follow-up."""
    return await _run(_set_flag, entry_id, flagged)


@mcp.tool()
async def move_messages(entry_ids: list[str], folder: str, account: str | None = None) -> dict:
    """Move messages to a folder of an account (e.g. 'Archive', 'Inbox/Projects', 'deleted')."""
    return await _run(_move_message, entry_ids, account, folder)


def main() -> None:
    mcp.run()


if __name__ == "__main__":
    main()
