"""
chatexport.py - export your Telegram chat list to Excel.

Fetches all dialogs of your Telegram account with Telethon and writes them to an
.xlsx file: one row per chat with name, type, your role (owner/admin/member), last
activity, days idle, public link, member count and chat id. The sheet is an Excel
table, so every column has its own filter and sort. A Summary sheet counts it all up,
including how many of Telegram's 1000 supergroups/channels you have left.

    python chatexport.py                      # supergroups and channels you are in
    python chatexport.py --all                # also basic groups, users, bots, left chats
    python chatexport.py --starred stars.txt  # mark chats (ids, one per line) as starred
    python chatexport.py -o mychats.xlsx --session work

Needs API_ID and API_HASH from https://my.telegram.org (environment or a .env file);
if they are missing, the script asks for them and saves them to .env. The first run asks for your phone number and login code and stores the session in
<session>.session; keep that file private, it is a login to your account.
"""

import argparse
import asyncio
from datetime import datetime, timezone
from pathlib import Path

from decouple import config
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from telethon import TelegramClient
from telethon.tl.types import Channel, ChannelForbidden, Chat, ChatForbidden, User

COLUMNS = [
    # header, width, number format
    ("Name", 45, None),
    ("Type", 12, None),
    ("Role", 9, None),
    ("Starred", 9, None),
    ("Last activity", 17, "yyyy-mm-dd hh:mm"),
    ("Days idle", 10, "0"),
    ("Activity", 12, None),
    ("Public link", 28, None),
    ("Members", 10, "#,##0"),
    ("Left/kicked", 11, None),
    ("Chat ID", 17, "0"),
]


def read_starred(path):
    """Chat ids from a text file, one per line (# comments allowed)."""
    if not path:
        return None
    ids = set()
    with open(path, encoding="utf-8") as f:
        for line in f:
            line = line.split("#", 1)[0].strip()
            if line:
                ids.add(int(line))
    return ids


def classify(entity):
    """(type, role, left) for a dialog's entity."""
    if isinstance(entity, (ChannelForbidden, ChatForbidden)):
        return ("supergroup" if isinstance(entity, ChannelForbidden) else "group"), "", True
    if isinstance(entity, Channel):
        kind = "channel" if entity.broadcast else "supergroup"
    elif isinstance(entity, Chat):
        kind = "group"
    elif isinstance(entity, User):
        return ("bot" if entity.bot else "user"), "", bool(entity.deleted)
    else:
        return "other", "", False
    if getattr(entity, "creator", False):
        role = "owner"
    elif getattr(entity, "admin_rights", None):
        role = "admin"
    else:
        role = "member"
    return kind, role, bool(getattr(entity, "left", False))


def activity_label(days):
    if days is None:
        return "unknown"
    if days > 365:
        return "> 1 year"
    if days > 90:
        return "> 90 days"
    return "recent"


async def fetch(session, api_id, api_hash, include_all, stars):
    rows = []
    now = datetime.now(timezone.utc)
    async with TelegramClient(session, api_id, api_hash) as client:
        me = await client.get_me()
        print(f"Logged in as {me.first_name} ({me.id}), fetching dialogs...")
        async for di in client.iter_dialogs():
            kind, role, left = classify(di.entity)
            if not include_all and (kind not in ("supergroup", "channel") or left):
                continue
            last = di.message.date if di.message and di.message.date else None
            days = (now - last).days if last else None
            username = getattr(di.entity, "username", None)
            rows.append([
                di.name or "",
                kind,
                role,
                "" if stars is None else ("yes" if di.id in stars else "no"),
                last.replace(tzinfo=None) if last else None,  # Excel has no time zones: UTC
                days,
                activity_label(days),
                f"https://t.me/{username}" if username else "",
                getattr(di.entity, "participants_count", None),
                "yes" if left else "no",
                di.id,
            ])
    return rows, me


def write_xlsx(rows, me, path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Chats"
    ws.append([c[0] for c in COLUMNS])
    for r in rows:
        ws.append(r)

    last_row = max(2, len(rows) + 1)
    # an Excel table: filter and sort buttons on every column header
    table = Table(displayName="Chats", ref=f"A1:{get_column_letter(len(COLUMNS))}{last_row}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium7", showRowStripes=True)
    ws.add_table(table)
    ws.freeze_panes = "B2"

    for i, (name, width, fmt) in enumerate(COLUMNS, start=1):
        col = get_column_letter(i)
        ws.column_dimensions[col].width = width
        if fmt:
            for cell in ws[col][1:]:
                cell.number_format = fmt
    for cell in ws["H"][1:]:
        if cell.value:
            cell.hyperlink = cell.value
            cell.font = Font(color="008000", underline="single")
    for cell in ws[1]:
        cell.alignment = Alignment(vertical="center")

    # starred rows green; activity green / orange / red
    body = f"A2:{get_column_letter(len(COLUMNS))}{last_row}"
    ws.conditional_formatting.add(body, FormulaRule(formula=['$D2="yes"'], fill=PatternFill("solid", fgColor="D9EAD3")))
    act = f"E2:G{last_row}"
    ws.conditional_formatting.add(act, FormulaRule(formula=['$G2="> 1 year"'], font=Font(color="CC4444", bold=True)))
    ws.conditional_formatting.add(act, FormulaRule(formula=['$G2="> 90 days"'], font=Font(color="CC8800")))
    ws.conditional_formatting.add(act, FormulaRule(formula=['$G2="recent"'], font=Font(color="66AA66")))

    sm = wb.create_sheet("Summary")
    count = lambda pred: sum(1 for r in rows if pred(r))
    supergroups = count(lambda r: r[1] == "supergroup" and r[9] == "no")
    channels = count(lambda r: r[1] == "channel" and r[9] == "no")
    for line in [
        ("Account", f"{me.first_name} ({me.id})"),
        ("Exported", datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Rows", len(rows)),
        ("Supergroups", supergroups),
        ("Channels", channels),
        ("Available (of 1000)", 1000 - supergroups - channels),
        ("Owner", count(lambda r: r[2] == "owner")),
        ("Admin", count(lambda r: r[2] == "admin")),
        ("Member only", count(lambda r: r[2] == "member")),
        ("Starred", count(lambda r: r[3] == "yes")),
        ("Idle > 90 days", count(lambda r: r[6] in ("> 90 days", "> 1 year"))),
        ("Idle > 1 year", count(lambda r: r[6] == "> 1 year")),
    ]:
        sm.append(line)
    sm.column_dimensions["A"].width = 22
    sm.column_dimensions["B"].width = 30
    for cell in sm["A"]:
        cell.font = Font(bold=True)

    wb.save(path)


def credentials():
    """API_ID and API_HASH from the environment or .env; asked for and saved to .env if missing."""
    api_id, api_hash = config("API_ID", default=""), config("API_HASH", default="")
    if api_id and api_hash:
        return int(api_id), api_hash
    print("No API_ID/API_HASH yet. Get them at https://my.telegram.org -> API development tools.")
    while not api_id.strip().isdigit():
        api_id = input("api_id: ")
    while len(api_hash.strip()) != 32:
        api_hash = input("api_hash (32 characters): ")
    env = Path(__file__).resolve().parent / ".env"
    with env.open("a") as f:
        f.write(f"API_ID={api_id.strip()}\nAPI_HASH={api_hash.strip()}\n")
    env.chmod(0o600)
    print(f"Saved to {env}")
    return int(api_id), api_hash.strip()


def main():
    p = argparse.ArgumentParser(description="Export your Telegram chat list to Excel, with a filter and sort on every column.")
    p.add_argument("--session", default="chatexport", help="Telethon session name (file <name>.session), default: chatexport")
    p.add_argument("--all", action="store_true", help="also basic groups, users, bots and chats you left or were removed from")
    p.add_argument("--starred", metavar="FILE", help="text file with chat ids to mark as starred, one per line")
    p.add_argument("-o", "--output", help="xlsx file to write (default: chats-<session>-<date>.xlsx)")
    args = p.parse_args()

    api_id, api_hash = credentials()
    stars = read_starred(args.starred)
    rows, me = asyncio.run(fetch(args.session, api_id, api_hash, args.all, stars))
    path = args.output or f"chats-{args.session}-{datetime.now():%Y%m%d}.xlsx"
    write_xlsx(rows, me, path)
    print(f"{len(rows)} chats written to {path}")


if __name__ == "__main__":
    main()
