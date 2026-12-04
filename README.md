#  HR Letter Automation (Excel VBA)

Turn a folder of Word letters into individually password-protected, ready-to-email archives with one click.

**Word (.docx) → PDF → AES-256 encrypted archive (.7z), one password per person.**

> Built from a real-world need: sending confidential HR letters (year-end letters, warning letters, salary reviews) to many employees, each protected with their own password, without doing it by hand. This repository is a cleaned-up, generalised rewrite. It contains **no company data**.

> ### ⚠️ 7-Zip is REQUIRED
> This tool **cannot create password-protected files without 7-Zip**. The macro calls `7z.exe` to do the encryption, so 7-Zip must be installed on the Windows PC that runs it ([free download](https://www.7-zip.org)). It also needs **Windows** and **desktop Microsoft Word + Excel**. It does **not** run on Mac (you will get an error, or a message saying it is unsupported).

**Status:** the original version was used on Windows for real HR letters. This rewritten version (v2.0) has been code-reviewed but should be tried on a few dummy letters on your own Windows machine before real use. *(Update this line once you have tested it.)*

## What it does

```mermaid
flowchart LR
    A["Input/<br/>Staff - Letter.docx"] --> B["Word converts<br/>to PDF (temp)"]
    P[("Excel sheet<br/>Name + Password")] --> C
    B --> C["7-Zip creates<br/>AES-256 archive"]
    C --> D["Verify archive<br/>(integrity + password)"]
    D --> E["Output/<br/>Staff - Letter.7z"]
    D --> F["Temp PDF deleted"]
```

**Time saved:** the manual process (convert, encrypt, rename, organise) took a few minutes per letter; the macro handles a batch of letters in about a minute. *(Replace with your own measured numbers.)*

## Version history

| Version | What it is | Where |
|---|---|---|
| **v2.0** (current) | Hardened rewrite: AES-256, verified archives, proper error handling | `src/HRLetterAutomation.bas` |
| v1.0 | Original macro from my internship (kept for reference, do not use) | `legacy/HRLetterAutomation_v1.bas` |

See [CHANGELOG.md](CHANGELOG.md) for details. v2.0 was developed with the help of an AI assistant (Claude by Anthropic), which reviewed the v1.0 code, pointed out its weaknesses, and drafted the improvements.

## Features

- Batch processing of every `.docx` in the `Input` folder
- Per-person passwords looked up from an Excel sheet (case-insensitive name matching)
- **AES-256 encryption**, with PDF file names hidden inside `.7z` archives
- Each archive is **verified** (integrity + password test) before it counts as a success
- Unprotected PDFs live only in your Windows temp folder and are **always deleted**, even after errors
- Skips Word's hidden `~$` lock files and replaces stale archives instead of silently appending to them
- Hidden Word instance is **always closed**, even if something crashes
- Summary popup plus a `run_log.txt` file (no passwords are ever logged)
- Clear error messages per file instead of one generic failure

## Requirements

**All of these are mandatory:**

| Requirement | Why it is needed |
|---|---|
| **7-Zip** (free, [download](https://www.7-zip.org), 64-bit installer) | **Does the encryption.** Without it, no password-protected archive can be created. The macro looks for `C:\Program Files\7-Zip\7z.exe` and stops with a message if it is missing. |
| **Windows PC** | The macro uses Windows-only automation (`WScript.Shell`, `Scripting.FileSystemObject`, `Word.Application`). On Mac it fails with *Error 429: ActiveX component can't create object*. |
| **Microsoft Word (desktop)** | Converts `.docx` to PDF. Word on the web is not enough. |
| **Microsoft Excel (desktop)** | Hosts the macro (`.xlsm`) and the password table. |

Recipients of the archives also need 7-Zip (or a compatible tool such as WinRAR) to open `.7z` files.

## Setup (5 minutes)

1. **Install 7-Zip first** (mandatory): download the 64-bit Windows installer from <https://www.7-zip.org> and install it. Check that `C:\Program Files\7-Zip\7z.exe` exists.
2. Download or clone this repository.
3. Open `sample/Passwords_sample.xlsx` in Excel and **Save As → Excel Macro-Enabled Workbook (.xlsm)** (name it e.g. `Passwords.xlsm`). Save it in the folder you want to work in, e.g. `Desktop\HR\`.
4. Press **Alt + F11** → **File → Import File…** → choose `src/HRLetterAutomation.bas`. Close the VBA editor and save.
5. Replace the sample rows with your real staff names and passwords. **Format column B as Text** so passwords like `012345` keep their leading zero.
6. Your folder should look like this (the `Input` and `Output` folders are created automatically on first run):

```
Desktop\HR\
├── Passwords.xlsm        <- workbook with the macro + password table
├── Input\                <- put your Word letters here
├── Output\               <- finished encrypted archives appear here
└── run_log.txt           <- created after the first run
```

## Usage

1. Name each Word file as: **`StaffName - DocumentType.docx`**

   | Valid | Invalid |
   |---|---|
   | `John Tan - PNC Letter.docx` | `JohnPNCLetter.docx` (no ` - `) |
   | `Mary Lim - Warning Letter.docx` | `pnc letter john.docx` (wrong order) |

2. Make sure each `StaffName` exists in column A of the first sheet (matching is **not** case-sensitive, but spelling and spaces must match).
3. Press **Alt + F8**, select **`HR_Letter_Automation`**, click **Run**.
4. Confirm the prompt, wait for the summary, and collect your `.7z` files from `Output\`.
5. Email each archive to the right person and **send the password through a different channel** (SMS, phone, or a separate message).

## Configuration

Edit the constants at the top of `HRLetterAutomation.bas`:

| Constant | Default | Meaning |
|---|---|---|
| `ARCHIVE_FORMAT` | `"7z"` | `"7z"` (strongest, hides file name) or `"zip"` (AES-256 zip) |
| `SEVENZIP_PATH_OVERRIDE` | `""` | Custom path to `7z.exe` if auto-detect fails |
| `CONFIRM_BEFORE_RUN` | `True` | Ask for confirmation before processing |
| `VERIFY_ARCHIVE` | `True` | Test every archive after creating it |
| `INPUT_FOLDER_NAME` / `OUTPUT_FOLDER_NAME` | `Input` / `Output` | Folder names next to the workbook |
| `NAME_SEPARATOR` | `" - "` | Text that separates staff name from document type |

## Security notes

- **Never commit real passwords or real letters.** The `.gitignore` in this repo blocks `.xlsm`, `.docx`, `.pdf`, `.zip`, `.7z` and logs by default.
- Passwords sit in **plain text** in the Excel sheet. Keep that file in a restricted folder and don't email it around.
- 7-Zip only accepts passwords as a command-line argument, so a password is briefly visible to other processes **on the same PC** while an archive is being created. Run this on a trusted, single-user machine.
- Send the password separately from the archive; the macro cannot enforce that.
- `ZipCrypto` (the old default of many zip tools) is easily cracked, which is why this project uses AES-256.

## Known limitations

- **Windows + desktop Word/Excel + 7-Zip only** (no Mac, no web Excel, no LibreOffice).
- Passwords containing `"`, `%`, or ending in `\` are rejected (they can be mangled on the command line).
- Needs a local folder: workbooks opened from OneDrive/SharePoint web paths are not supported.
- Recipients need 7-Zip (or similar) for `.7z`; built-in Windows Explorer can't open them.
- Only `.docx` input (not `.doc`), and no GUI beyond message boxes.
- `run_log.txt` is written as ANSI text, so non-English characters in names may appear as `?` in the log (the processing itself handles them).
- Not tested with very large batches (hundreds of files) or password-protected Word files.

## Troubleshooting

| Message | Likely cause | Fix |
|---|---|---|
| *7-Zip was not found* | 7-Zip is not installed (it is mandatory) | Install it from 7-zip.org, or set `SEVENZIP_PATH_OVERRIDE` |
| *Error 429: ActiveX component can't create object* | Running on a Mac, or desktop Word is missing | Use a Windows PC with desktop Word and Excel |
| *Microsoft Word could not be started* | Word is not installed or is the web version | Install desktop Word |
| *No password in the sheet for staff name 'X'* | Name in sheet differs from the filename | Make column A match the text before ` - ` |
| *PDF was not created* | Corrupted Word file | Open it manually in Word to check |
| *7-Zip failed (exit code 2)* | Output file locked, or bad path | Close any open archives, check folder permissions |
| *Workbook is open from a web address* | File opened from OneDrive/SharePoint | Move it to a local folder |
| Nothing happens / macro missing | Macros blocked | Click **Enable Content**; unblock the file in Properties |

## Ideas for future improvements

- [ ] Auto-generate random passwords and write them to a separate sheet
- [ ] Draft emails in Outlook with the archive attached (password sent separately)
- [ ] Support `.doc` input and PDFs that are already created
- [ ] Progress bar form instead of the status bar
- [ ] Unit-style test checklist with a set of dummy letters

## Author

Alfred Choo · [](https://github.com/YOUR-USERNAME)https://github.com/alfacys ·[](https://www.linkedin.com/in/YOUR-PROFILE)

## License

[MIT](LICENSE)
