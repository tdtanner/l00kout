# LookOut Setup Guide

Quick guide for IT to set up and distribute the email migration tool.

## For IT: One-Time Setup

### Step 1: Create Gmail API Credentials (10 minutes)

You have two options:

#### Option A: Create Organization-Wide Credentials (Recommended)

1. Go to https://console.cloud.google.com/
2. Create a new project:
   - Click "Select a project" → "New Project"
   - Name: "Email Migration Tool"
   - Click "Create"
3. Enable Gmail API:
   - In the dashboard, click "Enable APIs and Services"
   - Search for "Gmail API"
   - Click "Enable"
4. Create OAuth credentials:
   - Go to "Credentials" in left menu
   - Click "Create Credentials" → "OAuth client ID"
   - If prompted, configure OAuth consent screen:
     - User Type: Internal (for GSuite) or External
     - App name: "Email Migration Tool"
     - User support email: your IT email
     - Developer contact: your IT email
     - Click "Save and Continue"
     - Scopes: Skip (click "Save and Continue")
     - Test users: Skip (click "Save and Continue")
   - Back to Create OAuth Client ID:
     - Application type: "Desktop app"
     - Name: "Email Migration Desktop"
     - Click "Create"
5. Download credentials:
   - Click the download icon (⬇) next to your new OAuth 2.0 Client ID
   - Rename file to `credentials.json`
   - Save securely

#### Option B: Have Each User Create Their Own

- Provide users with instructions from README.md
- More secure, but more work for users

### Step 2: Package the Tool

Create a distribution package:

```bash
# Create a folder structure like this:
email-migration-tool/
├── email_migrator.py
├── credentials.json       (from Step 1)
├── README.md
├── SETUP_GUIDE.md
└── requirements.txt
```

### Step 3: Distribute to Users

**Option A: Network Share**
```bash
# Copy to network share
\\fileserver\IT\EmailMigration\
```

**Option B: Email**
- Zip the folder
- Email to users with instructions

**Option C: USB Drive**
- For users without network access

## For Users: Running the Migration

### Prerequisites Check

1. **Python installed?**
   ```bash
   python --version  # or python3 --version
   ```
   If not installed: Download from https://www.python.org/

2. **Can you access your Outlook via IMAP?**
   - Try logging into webmail
   - Check IMAP settings in Outlook

3. **Do you have a Gmail/GSuite account?**
   - You need the target Gmail account set up

### Installation (5 minutes)

#### Windows:
```cmd
cd C:\path\to\email-migration-tool
python -m pip install -r requirements.txt
```

#### Mac/Linux:
```bash
cd /path/to/email-migration-tool
pip3 install -r requirements.txt
```

### Running the Migration (30 minutes - several hours)

```bash
python email_migrator.py
```

Then follow the prompts!

### Step-by-Step Walkthrough

#### 1. Outlook Login
```
Outlook email address: john.smith@oldcompany.com
Outlook password: ********
```

**Important:**
- If you have 2FA, use an "app password" (not your regular password)
- To create app password: https://account.microsoft.com/security

#### 2. Select Folders
```
Available folders:
  1. INBOX
  2. Sent Items
  3. Drafts
  4. Archive
  5. Projects/2024
  6. Projects/2025

Your selection:
```

Type:
- `all` - Migrate everything (recommended)
- `inbox` - Just inbox
- `1,2,5` - Specific folders (comma-separated)

#### 3. Gmail Authentication

A browser window will open asking you to:
- Sign in to your Gmail account
- Grant permission to the app

This is normal! Click "Allow".

#### 4. Migration

Just wait! The tool will show progress:
```
[3/5] Migrating folder: INBOX
  Found 2,543 messages in 'INBOX'
  Fetching messages from 'INBOX'...
    Progress: 2543/2543
  Using Gmail label: 'Migrated/INBOX'
  Uploading 2543 messages to Gmail...
    Progress: 2543/2543 (Success: 2543, Failed: 0)
```

#### 5. Done!

Check your Gmail - you'll see new labels like:
- Migrated/INBOX
- Migrated/Sent Items
- etc.

## Troubleshooting

### Common Issues

#### "Login failed" to Outlook

**Problem:** Wrong password or 2FA enabled

**Solution:**
1. Verify your password by logging into Outlook webmail
2. If you have 2FA:
   - Go to https://account.microsoft.com/security
   - Create an "app password"
   - Use that instead of your regular password

#### "Credentials file not found"

**Problem:** Missing `credentials.json`

**Solution:**
- Make sure `credentials.json` is in the same folder as `email_migrator.py`
- Contact IT to get the file

#### "IMAP not enabled"

**Problem:** Your Outlook account has IMAP disabled

**Solution:**
1. Log into Outlook webmail
2. Go to Settings → Sync email → IMAP
3. Enable IMAP access
4. Or contact IT to enable it

#### Python not installed

**Problem:** Command `python` not found

**Solution:**
- Windows: Download from https://www.python.org/
  - Check "Add Python to PATH" during installation
- Mac: Install via Homebrew: `brew install python3`
- Linux: `sudo apt install python3` or `sudo yum install python3`

#### Slow migration

**Problem:** Taking many hours

**Solution:**
- This is normal for large mailboxes (10GB+)
- Run overnight
- Or migrate folders one at a time

## Tips for Success

### Before Migration

1. ✅ Clean up your Outlook mailbox (delete spam, old emails)
2. ✅ Test with one folder first (like "Inbox")
3. ✅ Make sure you have stable internet
4. ✅ Don't use the computer during migration (let it run)

### During Migration

1. ✅ Keep the terminal window open
2. ✅ Don't close your laptop
3. ✅ Stay connected to internet
4. ✅ Don't log out

### After Migration

1. ✅ Check Gmail for your emails
2. ✅ Verify a few emails opened correctly
3. ✅ Keep your Outlook account for 30 days (backup)
4. ✅ Set up Gmail filters/rules to replace Outlook rules

## Advanced: Migrating Multiple Accounts

If you need to migrate multiple mailboxes (e.g., shared mailboxes):

```bash
# Run once for each mailbox
python email_migrator.py
# Enter first mailbox credentials

# Then run again
python email_migrator.py
# Enter second mailbox credentials
```

Each run creates a separate migration report.

## Security Notes

- ✅ Your passwords are never stored or logged
- ✅ All connections are encrypted (SSL/TLS)
- ✅ OAuth tokens are saved locally (only on your machine)
- ✅ You can delete `token.pickle` anytime to revoke access

## Support Contacts

- **Technical Issues**: contact IT helpdesk
- **Gmail Questions**: it-support@company.com
- **Outlook Issues**: contact Exchange admin

## Quick Reference Card

Print this for users:

```
═══════════════════════════════════════════════════
  EMAIL MIGRATION QUICK REFERENCE
═══════════════════════════════════════════════════

1. INSTALL PYTHON LIBRARIES
   python -m pip install -r requirements.txt

2. RUN THE TOOL
   python email_migrator.py

3. ENTER OUTLOOK CREDENTIALS
   - Email: your.email@company.com
   - Password: (or app password if using 2FA)

4. SELECT FOLDERS
   - Type "all" for everything
   - Or "1,2,3" for specific folders

5. AUTHENTICATE GMAIL
   - Browser opens
   - Sign in to Gmail
   - Click "Allow"

6. WAIT FOR COMPLETION
   - Check progress in terminal
   - Takes 30 min - several hours

7. VERIFY IN GMAIL
   - Look for "Migrated/..." labels
   - Check a few emails

═══════════════════════════════════════════════════
NEED HELP? Contact IT Helpdesk
═══════════════════════════════════════════════════
```

## Mass Deployment (Optional)

For migrating many users at once:

### Option 1: Scheduled Migration Days

- Set up "migration stations" (computers with tool installed)
- Users come in, IT assists
- Complete migration in one sitting

### Option 2: Remote Assistance

- Send package to users
- Schedule Zoom/Teams call
- Walk through process together

### Option 3: Self-Service Portal

- Upload tool to internal portal
- Users download and run
- IT provides email support

## Rollback Plan

If something goes wrong:

1. **Emails still in Outlook** (tool is read-only)
2. **Can delete from Gmail** (labels → delete)
3. **Can re-run migration** (though creates duplicates)

## Testing Checklist

Before rolling out to everyone, test with a pilot group:

- [ ] Small mailbox (1-5GB)
- [ ] Medium mailbox (10-20GB)
- [ ] Large mailbox (50GB+)
- [ ] User with 2FA enabled
- [ ] User without 2FA
- [ ] Multiple folder structures
- [ ] Emails with attachments
- [ ] Emails with special characters

## Post-Migration

After users migrate:

1. **Gmail Training**: Send link to Gmail basics
2. **Filter Setup**: Help users recreate Outlook rules
3. **Signature Setup**: Gmail signatures are different
4. **Mobile Setup**: Gmail app on phones
5. **Decommission**: Plan to disable Outlook access after 30-90 days

---

Questions? Contact the IT team!
