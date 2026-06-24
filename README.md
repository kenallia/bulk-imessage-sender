# bulk-imessage-sender

Send a single iMessage to a list of contacts from an Excel sheet, delivered from your own Apple ID through Messages.app.

**macOS only.** Requires Python 3.10+ and Messages.app signed into iMessage.

## Setup

```
pip install openpyxl
```

## Excel format

Your `.xlsx` file needs a header row with at least a name column and a phone column. Column names are matched case-insensitively — any header containing `name` and any header containing `phone`, `number`, `mobile`, or `cell` will be detected automatically.

Example:

| Name | Phone Number |
|---|---|
| Jane Smith | 555-867-5309 |
| Bob Jones | (555) 123-4567 |

US numbers only. Formats like `555-867-5309`, `(555) 123-4567`, and `15558675309` are all accepted.

## Usage

```
python3 send.py contacts.xlsx
```

The script will:
1. Show a preview of the contacts it found
2. Prompt you to paste your message (press Enter twice when done)
3. Show the message and ask you to type `YES` to confirm
4. Send one by one with a 1-second delay between each

## Known limitations

**No rich link preview for sender.** Messages sent via AppleScript are plain text -- the sender's outgoing bubble won't show a link preview. Recipients are unaffected; their devices fetch previews locally.

**No delivery confirmation.** A successful send means Messages.app accepted the request, not that the message was delivered. Check the Messages.app thread for a red `!` on any failed bubble.
