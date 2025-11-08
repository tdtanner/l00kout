#!/usr/bin/env python3
"""
LookOut - Self-Service Email Migration Tool
Migrates emails from Outlook/Exchange (via IMAP) to Gmail/GSuite

Usage:
    python email_migrator.py
"""

import imaplib
import email
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import pickle
import os
import sys
from datetime import datetime
from pathlib import Path
import json
import getpass
import re
from collections import defaultdict

# Google API imports
try:
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials
    from google_auth_oauthlib.flow import InstalledAppFlow
    from googleapiclient.discovery import build
    from googleapiclient.errors import HttpError
    import base64
except ImportError:
    print("Error: Google API libraries not installed.")
    print("Please run: pip install google-auth google-auth-oauthlib google-auth-httplib2 google-api-python-client")
    sys.exit(1)

# Gmail API scope
SCOPES = ['https://www.googleapis.com/auth/gmail.insert',
          'https://www.googleapis.com/auth/gmail.labels']

class EmailMigrator:
    def __init__(self):
        self.source_imap = None
        self.gmail_service = None
        self.stats = {
            'total_messages': 0,
            'migrated': 0,
            'failed': 0,
            'skipped': 0
        }
        self.failed_messages = []

    def connect_to_outlook(self, email_address, password, server=None, port=None):
        """
        Connect to Outlook via IMAP

        Args:
            email_address: User's email address
            password: User's password or app password
            server: IMAP server (auto-detect if not provided)
            port: IMAP port (default 993)
        """
        print("\n[1/5] Connecting to Outlook/Exchange...")

        # Auto-detect common servers
        if not server:
            domain = email_address.split('@')[1].lower()

            # Common server mappings
            server_map = {
                'outlook.com': 'outlook.office365.com',
                'hotmail.com': 'outlook.office365.com',
                'live.com': 'outlook.office365.com',
                'office365.com': 'outlook.office365.com',
            }

            server = server_map.get(domain, f'imap.{domain}')
            print(f"  Auto-detected server: {server}")

        port = port or 993

        try:
            print(f"  Connecting to {server}:{port}...")
            self.source_imap = imaplib.IMAP4_SSL(server, port)
            self.source_imap.login(email_address, password)
            print("  ✓ Connected successfully!")
            return True

        except imaplib.IMAP4.error as e:
            print(f"  ✗ Login failed: {e}")
            print("\n  Common issues:")
            print("  - Wrong password")
            print("  - 2FA enabled (you need an 'app password')")
            print("  - IMAP not enabled on your account")
            return False

        except Exception as e:
            print(f"  ✗ Connection failed: {e}")
            return False

    def list_folders(self):
        """List all available folders in the mailbox"""
        try:
            status, folders = self.source_imap.list()

            if status != 'OK':
                print("Error listing folders")
                return []

            folder_list = []
            for folder_data in folders:
                # Parse folder name from IMAP response
                # Format: (\\HasNoChildren) "/" "INBOX"
                folder_str = folder_data.decode()
                match = re.search(r'"([^"]+)"$', folder_str)
                if match:
                    folder_name = match.group(1)
                    folder_list.append(folder_name)

            return folder_list

        except Exception as e:
            print(f"Error listing folders: {e}")
            return []

    def get_messages_from_folder(self, folder_name):
        """
        Fetch all messages from a specific folder

        Returns: List of (uid, raw_email_bytes) tuples
        """
        try:
            # Select folder
            status, data = self.source_imap.select(f'"{folder_name}"', readonly=True)

            if status != 'OK':
                print(f"  Warning: Could not access folder '{folder_name}'")
                return []

            # Get message count
            num_messages = int(data[0])
            print(f"  Found {num_messages} messages in '{folder_name}'")

            if num_messages == 0:
                return []

            # Search for all messages
            status, message_ids = self.source_imap.search(None, 'ALL')

            if status != 'OK':
                print(f"  Warning: Could not search folder '{folder_name}'")
                return []

            messages = []
            msg_nums = message_ids[0].split()

            print(f"  Fetching messages from '{folder_name}'...")

            for i, num in enumerate(msg_nums, 1):
                if i % 50 == 0 or i == len(msg_nums):
                    print(f"    Progress: {i}/{len(msg_nums)}", end='\r')

                try:
                    # Fetch the entire message
                    status, msg_data = self.source_imap.fetch(num, '(RFC822)')

                    if status == 'OK' and msg_data[0]:
                        raw_email = msg_data[0][1]
                        messages.append((num.decode(), raw_email))

                except Exception as e:
                    print(f"\n  Warning: Failed to fetch message {num}: {e}")
                    continue

            print()  # New line after progress
            return messages

        except Exception as e:
            print(f"  Error processing folder '{folder_name}': {e}")
            return []

    def connect_to_gmail(self, credentials_file='credentials.json'):
        """
        Authenticate with Gmail API

        Args:
            credentials_file: Path to OAuth2 credentials JSON from Google Cloud Console
        """
        print("\n[2/5] Connecting to Gmail...")

        if not os.path.exists(credentials_file):
            print(f"  ✗ Credentials file not found: {credentials_file}")
            print("\n  To set up Gmail API:")
            print("  1. Go to https://console.cloud.google.com/")
            print("  2. Create a new project (or select existing)")
            print("  3. Enable Gmail API")
            print("  4. Create OAuth 2.0 credentials (Desktop app)")
            print("  5. Download credentials.json to this directory")
            return False

        creds = None
        token_file = 'token.pickle'

        # Check if we have saved credentials
        if os.path.exists(token_file):
            with open(token_file, 'rb') as token:
                creds = pickle.load(token)

        # If credentials are invalid or don't exist, authenticate
        if not creds or not creds.valid:
            if creds and creds.expired and creds.refresh_token:
                print("  Refreshing expired credentials...")
                creds.refresh(Request())
            else:
                print("  Opening browser for Gmail authentication...")
                flow = InstalledAppFlow.from_client_secrets_file(credentials_file, SCOPES)
                creds = flow.run_local_server(port=0)

            # Save credentials for future use
            with open(token_file, 'wb') as token:
                pickle.dump(creds, token)

        try:
            self.gmail_service = build('gmail', 'v1', credentials=creds)
            print("  ✓ Connected to Gmail successfully!")
            return True

        except Exception as e:
            print(f"  ✗ Failed to connect to Gmail: {e}")
            return False

    def get_or_create_gmail_label(self, label_name):
        """
        Get or create a Gmail label

        Args:
            label_name: Name of the label to create/get

        Returns:
            Label ID or None
        """
        try:
            # List existing labels
            results = self.gmail_service.users().labels().list(userId='me').execute()
            labels = results.get('labels', [])

            # Check if label exists
            for label in labels:
                if label['name'] == label_name:
                    return label['id']

            # Create new label
            label_object = {
                'name': label_name,
                'labelListVisibility': 'labelShow',
                'messageListVisibility': 'show'
            }

            created_label = self.gmail_service.users().labels().create(
                userId='me',
                body=label_object
            ).execute()

            return created_label['id']

        except Exception as e:
            print(f"  Warning: Could not create label '{label_name}': {e}")
            return None

    def upload_message_to_gmail(self, raw_email, gmail_labels=None):
        """
        Upload a message to Gmail

        Args:
            raw_email: Raw email bytes (RFC822 format)
            gmail_labels: List of label IDs to apply

        Returns:
            True if successful, False otherwise
        """
        try:
            # Create message body
            message_body = {
                'raw': base64.urlsafe_b64encode(raw_email).decode('utf-8')
            }

            if gmail_labels:
                message_body['labelIds'] = gmail_labels

            # Insert message
            self.gmail_service.users().messages().insert(
                userId='me',
                body=message_body,
                internalDateSource='dateHeader'
            ).execute()

            return True

        except HttpError as e:
            if e.resp.status == 429:
                print("  Rate limit hit, waiting...")
                import time
                time.sleep(2)
                return self.upload_message_to_gmail(raw_email, gmail_labels)
            else:
                return False

        except Exception as e:
            return False

    def migrate_folder(self, source_folder, gmail_label=None):
        """
        Migrate all messages from a source folder to Gmail

        Args:
            source_folder: Name of folder in source mailbox
            gmail_label: Gmail label to apply (creates if doesn't exist)
        """
        print(f"\n[3/5] Migrating folder: {source_folder}")

        # Get messages from source
        messages = self.get_messages_from_folder(source_folder)

        if not messages:
            print(f"  No messages to migrate from '{source_folder}'")
            return

        self.stats['total_messages'] += len(messages)

        # Get or create Gmail label
        label_id = None
        if gmail_label:
            label_id = self.get_or_create_gmail_label(gmail_label)
            if label_id:
                print(f"  Using Gmail label: '{gmail_label}'")

        # Upload messages
        print(f"  Uploading {len(messages)} messages to Gmail...")

        for i, (uid, raw_email) in enumerate(messages, 1):
            if i % 10 == 0 or i == len(messages):
                print(f"    Progress: {i}/{len(messages)} (Success: {self.stats['migrated']}, Failed: {self.stats['failed']})", end='\r')

            labels = [label_id] if label_id else None

            if self.upload_message_to_gmail(raw_email, labels):
                self.stats['migrated'] += 1
            else:
                self.stats['failed'] += 1
                self.failed_messages.append({
                    'folder': source_folder,
                    'uid': uid
                })

        print()  # New line after progress
        print(f"  ✓ Completed folder '{source_folder}'")

    def save_report(self, output_file='migration_report.json'):
        """Save migration report to JSON file"""
        report = {
            'timestamp': datetime.now().isoformat(),
            'statistics': self.stats,
            'failed_messages': self.failed_messages
        }

        with open(output_file, 'w') as f:
            json.dump(report, f, indent=2)

        print(f"\n[5/5] Migration report saved to: {output_file}")

    def disconnect(self):
        """Close connections"""
        if self.source_imap:
            try:
                self.source_imap.logout()
            except:
                pass


def main():
    print("=" * 60)
    print("LookOut - Self-Service Email Migration Tool")
    print("Outlook/Exchange → Gmail/GSuite")
    print("=" * 60)

    migrator = EmailMigrator()

    # Step 1: Connect to Outlook
    print("\n" + "=" * 60)
    print("STEP 1: Connect to your Outlook/Exchange account")
    print("=" * 60)

    outlook_email = input("\nOutlook email address: ").strip()
    outlook_password = getpass.getpass("Outlook password (or app password): ")

    # Optional: custom server
    use_custom = input("Use custom IMAP server? (y/n) [n]: ").strip().lower()
    custom_server = None
    custom_port = None

    if use_custom == 'y':
        custom_server = input("IMAP server: ").strip()
        custom_port = input("IMAP port [993]: ").strip()
        custom_port = int(custom_port) if custom_port else 993

    if not migrator.connect_to_outlook(outlook_email, outlook_password, custom_server, custom_port):
        print("\n✗ Failed to connect to Outlook. Please check your credentials and try again.")
        sys.exit(1)

    # Step 2: Select folders
    print("\n" + "=" * 60)
    print("STEP 2: Select folders to migrate")
    print("=" * 60)

    print("\nFetching folder list...")
    folders = migrator.list_folders()

    if not folders:
        print("No folders found or error listing folders")
        sys.exit(1)

    print("\nAvailable folders:")
    for i, folder in enumerate(folders, 1):
        print(f"  {i}. {folder}")

    print("\nOptions:")
    print("  - Enter folder numbers separated by commas (e.g., 1,2,5)")
    print("  - Enter 'all' to migrate all folders")
    print("  - Enter 'inbox' to migrate just the inbox")

    selection = input("\nYour selection: ").strip().lower()

    selected_folders = []

    if selection == 'all':
        # Exclude spam/junk folders
        excluded = ['spam', 'junk', 'deleted items', 'trash']
        selected_folders = [f for f in folders if not any(ex in f.lower() for ex in excluded)]
    elif selection == 'inbox':
        inbox = next((f for f in folders if 'inbox' in f.lower()), None)
        if inbox:
            selected_folders = [inbox]
        else:
            print("Could not find Inbox folder")
            sys.exit(1)
    else:
        try:
            indices = [int(x.strip()) for x in selection.split(',')]
            selected_folders = [folders[i-1] for i in indices if 1 <= i <= len(folders)]
        except:
            print("Invalid selection")
            sys.exit(1)

    if not selected_folders:
        print("No folders selected")
        sys.exit(1)

    print(f"\nWill migrate {len(selected_folders)} folder(s):")
    for folder in selected_folders:
        print(f"  - {folder}")

    # Step 3: Connect to Gmail
    print("\n" + "=" * 60)
    print("STEP 3: Connect to Gmail")
    print("=" * 60)

    credentials_file = 'credentials.json'
    if not os.path.exists(credentials_file):
        print(f"\n✗ Gmail credentials file not found: {credentials_file}")
        print("\nPlease set up Gmail API access first. See README for instructions.")
        sys.exit(1)

    if not migrator.connect_to_gmail(credentials_file):
        print("\n✗ Failed to connect to Gmail")
        sys.exit(1)

    # Step 4: Confirm and migrate
    print("\n" + "=" * 60)
    print("STEP 4: Ready to migrate")
    print("=" * 60)

    print("\nMigration summary:")
    print(f"  From: {outlook_email}")
    print(f"  Folders: {len(selected_folders)}")
    print(f"  To: Gmail (using authenticated account)")
    print("\nNote: Folders will be preserved as Gmail labels")

    confirm = input("\nStart migration? (yes/no): ").strip().lower()

    if confirm != 'yes':
        print("Migration cancelled")
        sys.exit(0)

    # Perform migration
    print("\n" + "=" * 60)
    print("MIGRATING...")
    print("=" * 60)

    start_time = datetime.now()

    for folder in selected_folders:
        # Create Gmail label based on folder name
        # Clean up folder name for Gmail (remove special chars)
        label_name = f"Migrated/{folder.replace('/', '-')}"
        migrator.migrate_folder(folder, label_name)

    end_time = datetime.now()
    duration = end_time - start_time

    # Final report
    print("\n" + "=" * 60)
    print("MIGRATION COMPLETE")
    print("=" * 60)

    print(f"\nStatistics:")
    print(f"  Total messages: {migrator.stats['total_messages']}")
    print(f"  Migrated: {migrator.stats['migrated']}")
    print(f"  Failed: {migrator.stats['failed']}")
    print(f"  Duration: {duration}")

    if migrator.stats['failed'] > 0:
        print(f"\n  Warning: {migrator.stats['failed']} messages failed to migrate")
        print(f"  Check migration_report.json for details")

    migrator.save_report()
    migrator.disconnect()

    print("\n✓ Migration complete!")
    print("\nCheck your Gmail account. Migrated emails will appear with labels.")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\nMigration cancelled by user")
        sys.exit(1)
    except Exception as e:
        print(f"\n\nUnexpected error: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)
