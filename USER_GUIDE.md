# User Guide (for non-technical staff)

This guide is for the person who runs the tool day to day. Technical details are in the main [README](../README.md).

## 1. What the tool does

| Before (manual) | After (automated) |
|---|---|
| Convert each Word file to PDF by hand | Done automatically |
| Password-protect each file individually | Done automatically from the Excel password list |
| Organise files for emailing | All encrypted archives are collected in the `Output` folder |

## 2. One-time setup (IT or a trained administrator)

> **7-Zip is REQUIRED.** The tool cannot create password-protected files without it. It must be installed on the computer that runs the macro. The computer must also be a **Windows PC with desktop Microsoft Word and Excel** (it does not work on Mac).

1. Install **7-Zip** (free) from <https://www.7-zip.org> using the 64-bit Windows installer. Ask IT if it is already installed.
2. Confirm it exists at `C:\Program Files\7-Zip\7z.exe`.
3. Put `Passwords.xlsm` (with the macro imported, see the README) in a working folder such as `Desktop\HR\`.

Folder layout:

```
Desktop\HR\
├── Passwords.xlsm     <- Excel file (macro + password table)
├── Input\             <- drop Word files here before running
├── Output\            <- finished encrypted .7z files appear here
└── run_log.txt        <- history of each run (no passwords)
```

`Input` and `Output` are created automatically if they are missing. Temporary PDFs are kept in the Windows temp folder and deleted automatically.

## 3. Managing passwords

Open `Passwords.xlsm` and maintain the table on **Sheet 1**:

| Column A: StaffName | Column B: Password |
|---|---|
| John Tan | 123456 |
| Mary Lim | abc123 |

**The name in column A must match the text before ` - ` in the Word file name.** Capital letters do not matter (`john tan` = `John Tan`) but spelling and spaces do.

Tips:
- Format column B as **Text** so a password like `012345` is not changed to `12345`.
- Use a password the employee can easily receive separately (e.g. a staff ID or a random code you phone or SMS to them).
- Avoid passwords containing `"` or `%`, or ending with `\` (the tool will reject them).

## 4. Each time you send letters

**Step 1 - Name the Word files correctly:** `StaffName - DocumentType.docx`, e.g. `John Tan - PNC Letter.docx`.

**Step 2 - Prepare the Input folder:** copy in only the files that are ready. *Every* `.docx` in the folder is processed. Remove old or duplicate files.

**Step 3 - Check the password table:** every person with a file in `Input` must have a row. Save the workbook (Ctrl + S).

**Step 4 - Run:** press `Alt + F8`, select `HR_Letter_Automation`, click **Run**, confirm the prompt. Do not click anything until the summary appears.

**Step 5 - Review the summary:** it shows the number of successful and failed files and the reason for each failure. The `Output` folder opens automatically. Check that every expected file is present.

**Step 6 - Email:** attach each archive to an email to the matching employee and send the password separately.

Suggested email text:

> Subject: Confidential document from HR
>
> Dear [Name],
>
> Please find attached your confidential document. To open it:
> 1. Install 7-Zip (free) from https://www.7-zip.org
> 2. Right-click the file, choose 7-Zip, then Extract Here
> 3. Enter the password you received separately
> 4. Open the extracted PDF
>
> For security, please do not share your password with anyone.
>
> Regards,
> HR Department

## 5. Troubleshooting

| Problem | Likely cause | Solution |
|---|---|---|
| "No Word files found" | Input folder is empty | Put `.docx` files in `Input` |
| "No password in the sheet for 'Name'" | Name mismatch | Make column A match the file name |
| "7-Zip was not found" | 7-Zip is not installed (mandatory) | Install it from <https://www.7-zip.org> |
| "Error 429: ActiveX component can't create object" | Running on a Mac, or desktop Word is missing | Use a Windows PC with desktop Word and Excel |
| "PDF was not created" | Word file corrupted | Open it in Word to check |
| "7-Zip failed" | Output file locked | Close any open archives and rerun |
| Employee cannot open file | No 7-Zip on their PC | Send them the 7-Zip link |
| Wrong password error | Sheet password differs from what was sent | Check column B and resend |

If the issue is not listed, give IT: the exact message, the file name being processed, and a screenshot of the summary (or `run_log.txt`).

## 6. Security reminders

| Risk | What the tool does | What you should do |
|---|---|---|
| Unprotected PDF left on the PC | Deletes temporary PDFs, even after errors | Nothing |
| Password sent with the file | Nothing (cannot enforce) | Send passwords by SMS, phone, or a separate message |
| Weak passwords | Nothing (cannot enforce) | Use hard-to-guess values |
| Wrong file sent to the wrong person | Nothing | Double-check recipient and file name before sending |
| Password sheet seen by others | Nothing | Keep it in a restricted folder |

## 7. Every-run checklist

- [ ] Word files named `StaffName - DocumentType.docx`
- [ ] Only ready files in `Input`
- [ ] All staff are in the password table, saved
- [ ] `Alt + F8` → `HR_Letter_Automation` → Run
- [ ] Read the summary, check `Output`
- [ ] Email archives, send passwords separately
