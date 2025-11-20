# Outlook Email Scraper

A Python script that exports emails from Microsoft Outlook folders to either HTML or MSG format files. The script connects to your local Outlook application via COM automation and saves emails with organized, timestamped filenames.

## Features

- **Automated Email Export**: Exports emails from all Outlook folders (except system folders)
- **Multiple Format Support**: Save emails as MSG (Outlook Message) or HTML files
- **Smart Filename Generation**: Creates filenames with timestamp and subject: `YYYY-MM-DD_HH-MM-SS_Subject.ext`
- **Special Character Handling**: Converts German umlauts to ASCII equivalents for filesystem compatibility
- **Progress Tracking**: Visual progress bar shows export status for each folder
- **Duplicate Handling**: Automatically appends counters to duplicate filenames
- **Folder Organization**: Maintains Outlook folder structure in the output directory

## Requirements

### Python Dependencies
```
pywin32
```

Install using pip:
```powershell
pip install pywin32
```

### System Requirements
- **Windows OS**: Required for COM automation
- **Microsoft Outlook**: Must be installed and configured with an account
- **Python 3.x**: Tested with Python 3.6+

## Installation

1. Clone or download this script to your local machine
2. Install the required dependencies:
   ```powershell
   pip install pywin32
   ```
3. Ensure Outlook is installed and configured on your system

## Configuration

Edit the following variables in `outlook_scraper.py`:

```python
# Output format: 'msg' for Outlook MSG format, 'html' for HTML
file_ext = 'msg'  

# Output directory (will be created if it doesn't exist)
output_path = 'C://work//Scripts//py//outlook_scraper//output//' + file_ext
```

### Format Options
- **`'msg'`**: Saves emails in Outlook MSG format (native format, preserves all data)
- **`'html'`**: Saves emails as HTML files (good for viewing in browsers)

## Usage

1. Make sure Outlook is closed or running (the script will connect to it either way)
2. Run the script:
   ```powershell
   python outlook_scraper.py
   ```
3. The script will:
   - Connect to your Outlook account
   - Scan all folders (excluding system folders)
   - Display progress for each folder being processed
   - Save emails to the configured output directory

### Example Output

```
### Reading from Outlook (may take a while)...
Inbox (1/245) |██████████----------| 20.0% Complete
Inbox (50/245) |█████████████████████----------| 50.0% Complete
Inbox (245/245) |██████████████████████████████| 100.0% Complete
```

## Output Structure

The script creates a folder structure mirroring your Outlook folders:

```
output/
├── msg/                    (or html/)
    ├── Inbox/
    │   ├── 2023-10-15_14-30-25_Meeting_Reminder.msg
    │   ├── 2023-10-16_09-15-10_Project_Update.msg
    │   └── ...
    ├── Sent Items/
    │   └── ...
    └── Projects/
        └── ...
```

### Filename Format

Emails are saved with the following naming pattern:
```
YYYY-MM-DD_HH-MM-SS_EmailSubject.ext
```

Example: `2023-10-15_14-30-25_Project_Update.msg`

## Excluded Folders

The script automatically skips the following system folders:
- **Gelöschte Elemente** (Deleted Items)
- **Entwürfe** (Drafts)
- **Junk-E-Mail** (Junk Email)
- **Synchronisierungsprobleme** (Sync Issues)

To modify this list, edit the folder exclusion condition in the script:
```python
if folder.name not in ['Gelöschte Elemente', 'Entwürfe', 'Junk-E-Mail', 'Synchronisierungsprobleme']:
```

## Special Character Handling

The script converts German umlauts and special characters for filesystem compatibility:
- `ä` → `ae`
- `Ä` → `Ae`
- `ö` → `oe`
- `Ö` → `Oe`
- `ü` → `ue`
- `Ü` → `Ue`
- `ß` → `ss`

All other special characters are removed from filenames.

## Processing Logic

1. **Folder Filtering**: Only processes folders with more than 1 email
2. **Email Type Check**: Only exports items of class 43 (OlObjectClass.olMail)
3. **Duplicate Prevention**: Appends `_1`, `_2`, etc. to duplicate filenames
4. **Error Handling**: Continues processing even if individual emails fail to save

## Troubleshooting

### "### Error with: [filepath]"
- The email subject may contain characters that couldn't be sanitized
- Insufficient permissions to write to the output directory
- Corrupted email in Outlook

### Script hangs at "Reading from Outlook"
- Outlook may be prompting for permission (check for hidden dialog boxes)
- Large mailboxes take time to enumerate folders
- Outlook may need to be restarted

### No emails exported
- Check that folders contain more than 1 email (single-email folders are skipped)
- Verify the output path is writable
- Ensure Outlook account is properly configured

## Performance Notes

- Processing time depends on:
  - Number of emails in your mailbox
  - File format chosen (MSG is typically faster than HTML)
  - System performance and disk speed
- Large mailboxes (10,000+ emails) may take several minutes to process
- Progress bars provide real-time feedback during export

## Limitations

- Only processes top-level folders (subfolders are not currently traversed)
- Requires Outlook to be installed locally (cannot access Exchange directly)
- Windows-only due to COM automation dependency
- Folders with only 1 email are skipped

## Future Enhancements

Potential improvements (currently not implemented):
- Recursive subfolder processing using the `AllFolders()` function
- Command-line arguments for configuration
- Date range filtering
- Sender/recipient filtering
- Attachment extraction options

## License

This script is provided as-is for personal use.

## Author

Created for automating Outlook email backups and archival purposes.
