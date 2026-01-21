# 📧 Email Transposer - Production Version

**Work-Ready Email to Excel Transposition Tool**

Automatically extracts data from Outlook emails and adds rows to Excel tables. **ONLY ADDS ROWS - NEVER REPLACES EXISTING DATA**.

---

## ⚡ Quick Start (5 Minutes)

### 1. Install Dependencies
```bash
pip install openpyxl python-dateutil
```

### 2. Setup
- Copy `email_transposer.py` to your shared folder
- Add VBA macro (`TransposeEmails.bas`) to Excel
- Create `Emails/` folder with Outlook `.msg` files

### 3. Use
- Click button in Excel, OR
- Run: `python email_transposer.py --emails Emails --excel "file.xlsx"`

**That's it!** See [QUICK_DEPLOY.md](QUICK_DEPLOY.md) for detailed setup.

---

## ✨ Key Features

- ✅ **Outlook Support** - Reads `.msg` files from shared folder
- ✅ **Excel Table Integration** - Adds rows to existing tables
- ✅ **Never Replaces Data** - Only adds new rows
- ✅ **Excel Macro Compatible** - Works with VBA buttons
- ✅ **Minimal Dependencies** - Only 2 packages needed
- ✅ **Easy Deployment** - 5-minute setup
- ✅ **Error Logging** - Check `email_transposer.log`
- ✅ **Formatting Preserved** - Tables, colors, borders intact

---

## 📊 What Gets Extracted

| Field | Description |
|-------|-------------|
| **Date** | Business dates from email |
| **Name** | Sender name from signature |
| **Address** | Physical location |
| **Description** | Business summary |
| **Probability** | Success percentage (0-100%) |
| **Progress** | Status (Completed, Sent Out, etc.) |

---

## 🎯 Excel Table Requirements

Your Excel table must have these columns:
- `Date`
- `Name`
- `Address`
- `Description`
- `Probability`
- `Progress`

**The script ONLY ADDS ROWS - existing data is never touched!**

---

## 🚀 Usage

### Via Excel Button (Recommended)
1. Click "Transpose Emails" button in Excel
2. Script runs automatically
3. New rows appear in table

### Via Command Line
```bash
# Process new emails only
python email_transposer.py --emails Emails --excel "file.xlsx"

# Process all emails
python email_transposer.py --emails Emails --excel "file.xlsx" --all
```

---

## 📁 Folder Structure

```
Shared Folder/
├── Excel File.xlsm
├── email_transposer.py
├── Emails/
│   ├── email1.msg
│   ├── email2.msg
│   └── ...
└── .processed_emails.json  (auto-created)
```

---

## 🔧 Requirements

- Python 3.8+
- openpyxl (for Excel)
- python-dateutil (for date parsing)
- Optional: pywin32 (for Outlook .msg files on Windows)

---

## 🛠️ Troubleshooting

**Python not found?**  
→ Add Python to PATH, or edit VBA macro with full path

**No emails processed?**  
→ Check `Emails/` folder has `.msg` or `.eml` files

**Table not found?**  
→ Ensure Excel has a table with correct column headers

**Check logs:**  
→ Open `email_transposer.log` for details

---

## 📝 Notes

- **Safe**: Only adds rows, never replaces data
- **Tracked**: Remembers processed emails (no duplicates)
- **Robust**: Error handling and logging
- **Simple**: Minimal dependencies, easy to fix

---

## 📄 License

MIT License - see [LICENSE](LICENSE)

---

**Version**: 3.0 Production  
**Status**: ✅ Work-Ready  
**Deployment**: < 5 minutes
