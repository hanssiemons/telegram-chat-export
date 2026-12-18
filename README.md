# Telegram chat export

Export the chat list of your Telegram account to an Excel file, so you can see at a
glance where you are owner or admin, which groups have been quiet for months, and how
close you are to Telegram's limit of 1000 supergroups and channels.

The sheet is an Excel table: every column has its own filter and sort.

| Column | What it shows |
|---|---|
| Name | the chat's title |
| Type | `supergroup`, `channel` (with `--all` also `group`, `user`, `bot`) |
| Role | `owner`, `admin` or `member` |
| Starred | `yes`/`no` if you pass `--starred` (empty otherwise) |
| Last activity | date and time of the last message, in UTC |
| Days idle | days since that message |
| Activity | `recent`, `> 90 days`, `> 1 year` or `unknown` (also coloured green / orange / red) |
| Public link | `https://t.me/<username>` for public chats |
| Members | member count, where Telegram reports it |
| Left/kicked | `yes` for chats you left or were removed from (only with `--all`) |
| Chat ID | the id as Telethon/Bot API uses it (`-100…` for supergroups and channels) |

A second sheet, **Summary**, counts supergroups, channels, roles, starred and idle chats,
and how many of the 1000 you have left.

## Setup

1. Get an `api_id` and `api_hash` for your account at <https://my.telegram.org> (API development tools).
2. Install Python 3.9 or newer, then:

   Linux / macOS:

   ```
   python3 -m venv venv
   venv/bin/python -m pip install -r requirements.txt
   ```

   Windows (cmd):

   ```
   py -m venv venv
   venv\Scripts\python -m pip install -r requirements.txt
   ```

   The first run asks for `api_id` and `api_hash` and saves them in `.env` next to the script.
   You can also fill in `.env` yourself (see `.env.example`) or set `API_ID` and `API_HASH` as
   environment variables.

## Use

Linux / macOS:

```
venv/bin/python chatexport.py
```

Windows (cmd):

```
venv\Scripts\python chatexport.py
```

Options go after the command, e.g. `venv\Scripts\python chatexport.py --all`.

The first run asks for your phone number and the login code Telegram sends you (and your
2FA password if you have one). The login is stored in `chatexport.session`, so later runs
go straight to the export. The file is written as `chats-chatexport-<date>.xlsx`.

Options:

```
--all              also basic groups, private chats, bots and chats you left
--starred FILE     mark chats as starred: a text file with chat ids, one per line (# comments allowed)
-o, --output FILE  where to write the xlsx
--session NAME     session name, e.g. one per account (default: chatexport)
```

## Privacy

- `*.session` is a full login to your Telegram account. Keep it private and never share or
  commit it (the `.gitignore` here already excludes it). You can end the session any time
  in Telegram under *Settings → Devices*.
- The script only reads your chat list; it sends nothing and changes nothing.
- Do not run it on the same session file as another program that is running (for example a
  userbot): use a separate `--session` name.

## License

MIT, see [LICENSE](LICENSE).
