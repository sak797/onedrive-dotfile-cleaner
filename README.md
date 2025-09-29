# OneDrive Dotfile Cleaner

A Python script to automatically find and delete dotfiles (hidden files) from Microsoft OneDrive Personal accounts.

## Features

- 🔄 **Recursive scanning**: Scans through all subfolders automatically
- 🔐 **Automatic authentication**: Handles token refresh during long operations
- 🗑️ **Automatic deletion**: No manual confirmation needed for each file
- 🛡️ **Safety features**: Final confirmation before starting deletion process
- 📊 **Progress tracking**: Shows detailed scanning progress

## Prerequisites

- Python 3.7+
- Microsoft Azure App Registration

## Installation

1. Clone this repository:
   ```bash
   git clone <your-repo-url>
   cd onedrive-dotfile-cleaner
   ```

2. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```

3. Set up Microsoft App Registration (see Configuration section)

## Configuration

1. Go to [Azure Portal](https://portal.azure.com)
2. Navigate to "App registrations"
3. Create a new app registration
4. In Authentication settings:
   - Set "Supported account types" to include personal Microsoft accounts
   - Check "Treat application as a public client" = Yes
   - Add redirect URI: `http://localhost`
5. In API permissions:
   - Add `Microsoft Graph` → `Files.ReadWrite` permission
   - Grant admin consent
6. Copy the Application (client) ID and Directory (tenant) ID

## Usage

```bash
python3 deleteFiles_personal.py
```

Follow the prompts:
1. Enter the folder path to scan (e.g. `/Pictures`, `/Documents`, or `/`)
2. Type `yes` to confirm deletion
3. The script will automatically scan and delete all dotfiles

## What are dotfiles?

Dotfiles are files that start with a period (`.`). They include:
- System metadata files (e.g., `._filename`)
- Hidden configuration files
- macOS resource fork files
- Temporary files created by applications

## Safety Features

- Final confirmation required before starting deletion
- Only deletes files starting with `.`
- Shows progress for each operation
- Automatic token refresh prevents authentication failures

## Token Management

- Tokens are automatically refreshed during long operations
- Interactive re-authentication if refresh fails
- Tokens are saved locally for future runs

## Example Output

```
🧹 Personal OneDrive Dotfile Cleaner (AUTOMATIC)
==================================================
⚠️  WARNING: This script will automatically delete ALL dotfiles
   (files starting with '.') without asking for confirmation!

Enter the folder path in OneDrive: /Pictures
🚨 Are you sure you want to automatically delete ALL dotfiles? (yes/no): yes
🎯 Target folder: /Pictures
🚀 Starting automatic deletion process...

🔍 Scanning folder: /Pictures
✅ Found folder 'Pictures' with ID: 1C6678C238ED6F81!103
🗑️  ✅ Automatically deleted ._ANL_0006.NEF
🗑️  ✅ Automatically deleted ._ANL_0329.NEF

🎉 Recursive scan completed! Deleted 613 dotfiles total.
```

## Requirements

- `msal` - Microsoft Authentication Library
- `requests` - HTTP library for API calls

## License

This project is for personal use. Please ensure you have proper permissions before running on your OneDrive folders.

## Disclaimer

This script will permanently delete files from your OneDrive. Use at your own risk. It's recommended to:
- Test on a small folder first
- Backup important data
- Review the dotfiles before deletion
