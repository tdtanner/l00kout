# LookOut - Self-Service Email Migration Tool

Migrate emails from Outlook/Exchange to Gmail/GSuite without needing admin access or expensive third-party tools.

## Overview

**LookOut** is a self-service tool that allows users to migrate their own email from Outlook/Exchange to Gmail. It works by:

1. Connecting to your Outlook account via **IMAP** (no special licenses needed)
2. Downloading emails from selected folders
3. Uploading emails to Gmail via the **Gmail API**
4. Preserving folder structure as Gmail labels

## Why This Approach?

- ✅ **No Exchange admin access required**
- ✅ **No special Microsoft licenses needed**
- ✅ **Self-service** - users migrate their own email
- ✅ **Free** - only uses standard IMAP and Gmail API
- ✅ **Cross-platform** - works on Windows, Mac, Linux
- ✅ **Preserves folder structure** - folders become Gmail labels
- ✅ **Handles large mailboxes** - no size limits

## Prerequisites

### 1. Python 3.7+

```bash
# Check Python version
python3 --version
```

### 2. Required Python Libraries

```bash
pip install google-auth google-auth-oauthlib google-auth-httplib2 google-api-python-client
```

### 3. Gmail API Setup (One-time, per user or organization)

This is the most important step. Each user needs OAuth credentials.

#### Option A: Users Create Their Own Credentials (Recommended)

Each user follows these steps:

1. Go to [Google Cloud Console](https://console.cloud.google.com/)
2. Create a new project (e.g., "Email Migration")
3. Enable **Gmail API**:
   - Click "Enable APIs and Services"
   - Search for "Gmail API"
   - Click "Enable"
4. Create OAuth 2.0 Credentials:
   - Go to "Credentials" tab
   - Click "Create Credentials" → "OAuth client ID"
   - Application type: "Desktop app"
   - Name: "Email Migration Tool"
   - Click "Create"
5. Download the credentials:
   - Click the download icon next to your new credentials
   - Save as `credentials.json` in the same folder as this script

#### Option B: IT Creates Shared Credentials (Easier for users)

IT can create one set of credentials and share with all users:

1. IT follows steps above to create credentials
2. IT distributes the `credentials.json` file to users
3. Each user still authenticates with their own Google account
4. More convenient but less secure (credentials are shared)

### 4. Outlook/Exchange Requirements

Your Outlook account must have:
- **IMAP enabled** (usually enabled by default)
- If you have 2FA: You need an **app password** (not your regular password)

#### How to Create an App Password (if using 2FA):

**For Microsoft 365/Outlook.com:**
1. Go to https://account.microsoft.com/security
2. Click "Advanced security options"
3. Under "App passwords", click "Create a new app password"
4. Copy the generated password
5. Use this password (not your regular password) in the migration tool

## Quick Start

### Step 1: Download and Install

```bash
# Navigate to the lookOut directory
cd /path/to/lookOut

# Install dependencies
pip install google-auth google-auth-oauthlib google-auth-httplib2 google-api-python-client
```

### Step 2: Set Up Gmail API

- Follow the "Gmail API Setup" instructions above
- Place `credentials.json` in the `lookOut` directory

### Step 3: Run the Tool

```bash
python email_migrator.py
```

### Step 4: Follow the Prompts

The tool will guide you through:

1. **Outlook Login**
   - Enter your Outlook email address
   - Enter your password (or app password if using 2FA)

2. **Select Folders**
   - Choose which folders to migrate
   - Or select "all" to migrate everything (except spam)

3. **Gmail Authentication**
   - A browser will open for you to authorize Gmail access
   - Sign in with your Gmail/GSuite account
   - Grant permissions

4. **Migration**
   - The tool will migrate your emails
   - Progress is shown in real-time
   - A report is generated when complete

## Usage Examples

### Example 1: Migrate Just Inbox

```
$ python email_migrator.py

Outlook email address: john.smith@company.com
Outlook password: ********

Available folders:
  1. INBOX
  2. Sent Items
  3. Drafts
  4. Projects/Alpha
  5. Projects/Beta

Your selection: inbox
```

### Example 2: Migrate Specific Folders

```
Your selection: 1,2,4
```

This migrates INBOX, Sent Items, and Projects/Alpha.

### Example 3: Migrate Everything

```
Your selection: all
```

This migrates all folders except spam/trash.

## What Happens During Migration

1. **Connection**
   - Tool connects to your Outlook account via IMAP
   - Lists all available folders

2. **Download**
   - Downloads emails from selected folders
   - Preserves email headers, attachments, formatting

3. **Upload**
   - Uploads emails to Gmail via API
   - Creates Gmail labels matching folder names
   - Applies labels to migrated emails

4. **Verification**
   - Generates migration report
   - Lists any failures

## Output Files

After migration, you'll find:

- **migration_report.json** - Detailed report with statistics and any errors
- **token.pickle** - Saved Gmail authentication (so you don't need to re-auth)

## Understanding the Report

```json
{
  "timestamp": "2025-01-15T10:30:00",
  "statistics": {
    "total_messages": 5234,
    "migrated": 5230,
    "failed": 4,
    "skipped": 0
  },
  "failed_messages": [
    {
      "folder": "INBOX",
      "uid": "12345"
    }
  ]
}
```

- **total_messages**: Total emails found in selected folders
- **migrated**: Successfully uploaded to Gmail
- **failed**: Failed to upload (usually due to rate limits - retry these)
- **failed_messages**: List of messages that failed (you can retry manually)

## Gmail Organization

After migration, your emails will be in Gmail with:

- **Labels**: Folders are converted to labels (e.g., "Migrated/INBOX", "Migrated/Sent Items")
- **Preservation**: All metadata preserved (dates, from/to, attachments)
- **Search**: Fully searchable in Gmail

Example label structure:
```
Gmail:
├─ Migrated/
   ├─ INBOX
   ├─ Sent Items
   ├─ Drafts
   ├─ Projects-Alpha
   └─ Projects-Beta
```

## Troubleshooting

### "Login failed" - Outlook Connection

**Possible causes:**
1. Wrong password
2. 2FA enabled (need app password)
3. IMAP not enabled
4. Account locked

**Solutions:**
- Verify password
- Create app password if using 2FA
- Enable IMAP in Outlook settings:
  - Go to Outlook.com → Settings → Sync email → IMAP
  - Enable IMAP access

### "Credentials file not found" - Gmail

**Solution:**
- Make sure `credentials.json` is in the same directory as the script
- Follow the Gmail API setup instructions above

### "Rate limit exceeded" - Gmail

Gmail API has limits (250 requests per second per user).

**Solution:**
- The tool automatically retries on rate limits
- For very large mailboxes (50k+ emails), run overnight
- Or migrate in smaller batches

### "Failed to fetch message" - Specific Emails

Some messages may fail to download from Outlook.

**Common reasons:**
- Corrupted email
- Very large attachment
- Special formatting

**Solution:**
- These are logged in the report
- Usually safe to skip
- Or manually download those specific emails

### Connection Timeouts

For slow connections or large mailboxes:

**Solution:**
- Run on a stable network
- Migrate folders one at a time
- Use server with good connection

## Advanced Usage

### Custom IMAP Server

If your organization uses a custom Exchange server:

```
$ python email_migrator.py

Use custom IMAP server? (y/n): y
IMAP server: mail.company.com
IMAP port [993]: 993
```

### Running for Multiple Users

IT can prepare a package:

1. Create `credentials.json` (one-time)
2. Create a folder with:
   - `email_migrator.py`
   - `credentials.json`
   - `README.md`
3. Distribute to users via file share or email
4. Users just run `python email_migrator.py`

### Batch Processing

For migrating many users, you can create a simple wrapper:

```python
# batch_migrate.py
import subprocess

users = [
    {'email': 'user1@company.com', 'password': 'pass1'},
    {'email': 'user2@company.com', 'password': 'pass2'},
]

for user in users:
    # Run migration with auto-responses
    # (Requires modifying the script to accept command-line args)
    pass
```

## Security Considerations

### Passwords

- Passwords are never stored or logged
- Use app passwords when possible (more secure than main password)
- The script uses secure input (`getpass`) so passwords aren't visible

### OAuth Tokens

- Gmail authentication uses OAuth 2.0 (secure)
- Tokens are saved in `token.pickle` for convenience
- Delete `token.pickle` to force re-authentication

### Credentials File

- `credentials.json` contains OAuth client ID/secret
- Not user-specific, just identifies the application
- Can be shared among users (but better to create individual ones)
- Don't commit to public repositories

### Network Security

- All connections use SSL/TLS
- IMAP: Port 993 (encrypted)
- Gmail API: HTTPS (encrypted)

## Performance

### Speed

- **Small mailbox (1000 emails)**: ~5-10 minutes
- **Medium mailbox (10,000 emails)**: ~30-60 minutes
- **Large mailbox (50,000 emails)**: ~3-5 hours

Speed depends on:
- Network connection
- Email sizes (attachments slow things down)
- Gmail API rate limits

### Rate Limits

Gmail API quotas (per user):
- **250 requests/second**
- **1 billion requests/day** (you won't hit this)

The tool handles rate limiting automatically.

## Limitations

### What's NOT Migrated

- ❌ **Calendar events** (use Google Calendar import instead)
- ❌ **Contacts** (use Google Contacts import instead)
- ❌ **Tasks/notes** (no direct equivalent)
- ❌ **Rules/filters** (need to recreate in Gmail)
- ❌ **Outlook categories** (become labels, but colors not preserved)

### What IS Migrated

- ✅ **Emails** (all content, attachments, formatting)
- ✅ **Folder structure** (as Gmail labels)
- ✅ **Dates** (sent/received dates preserved)
- ✅ **Metadata** (from, to, cc, bcc, subject, etc.)
- ✅ **Read/unread status** (mostly preserved)

## Alternatives

If this tool doesn't fit your needs:

### Commercial Tools
- **Google Workspace Migration Tool** (requires GSuite admin)
- **BitTitan MigrationWiz** (~$12 per mailbox)
- **Quest Migration** (enterprise pricing)

### Other Open Source
- **imapsync** (Perl-based, complex setup)
- **OfflineIMAP** (requires mbox conversion)

### Manual Methods
- **Outlook Export to PST** → **Upload to Gmail** (tedious)
- **Forward all emails** (loses folder structure)

## FAQ

**Q: Do I need admin access to Exchange?**
A: No! This tool only needs your personal Outlook credentials.

**Q: Will this delete emails from Outlook?**
A: No! This tool only reads emails (readonly mode). Your Outlook account is unchanged.

**Q: Can I run this multiple times?**
A: Yes, but it will create duplicate emails in Gmail. Gmail has built-in duplicate detection, but it's not perfect.

**Q: What about shared mailboxes?**
A: If you have access to a shared mailbox via IMAP, you can migrate it by logging in with those credentials.

**Q: Does this work with Office 365?**
A: Yes! Office 365 uses the same IMAP protocol.

**Q: Does this work with on-premises Exchange?**
A: Yes, as long as IMAP is enabled on the Exchange server.

**Q: Can I migrate to GSuite (Google Workspace)?**
A: Yes! GSuite accounts work the same as regular Gmail.

**Q: How do I migrate calendar and contacts?**
A: This tool only migrates email. For calendar/contacts:
- Export calendar as ICS from Outlook → Import to Google Calendar
- Export contacts as CSV from Outlook → Import to Google Contacts

**Q: What if I have 100GB of email?**
A: This tool can handle it, but it will take time (many hours). Run overnight.

**Q: Can multiple people use the same credentials.json?**
A: Yes, but each person authenticates with their own Gmail account.

## Support and Contributions

Found a bug? Have a suggestion?
This is an internal tool, but feel free to improve it!

## License

Free to use for your organization's email migration needs.

---

**Important Disclaimer**: Always test with a small batch of emails first before migrating entire mailboxes. Keep your Outlook account intact for at least 30 days after migration as a backup.
