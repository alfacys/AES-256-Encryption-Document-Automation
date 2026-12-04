# Changelog

## v2.0 - Rewrite (current)

A hardened rewrite of the original macro. I used an AI assistant (Claude by Anthropic) to review v1.0, point out its weaknesses, and draft the improvements.

**Security**
- AES-256 encryption instead of ZipCrypto; `.7z` format also hides the PDF file name
- Each archive is tested (integrity + password) before it counts as a success
- Unprotected PDFs are written to the Windows temp folder and always deleted, even after errors
- Passwords are never written to the log or shown in popups
- Macros inside the Word documents are disabled while converting

**Reliability**
- Waits for Word and 7-Zip properly (exit codes) instead of polling with `Dir()` loops
- Hidden Word instance is always closed, even after a crash
- Old archives are deleted before re-creating (7-Zip `a` would otherwise append to them)
- Word's hidden `~$` lock files are skipped
- Broken or partial archives are removed
- Passwords that would be mangled on the command line (`"`, `%`, trailing `\`) are rejected with a clear message
- Uses `FileSystemObject` so non-English file names work

**Usability**
- Case-insensitive name matching, with warnings for duplicate or missing passwords
- Auto-detects 7-Zip; confirmation prompt; status bar progress
- Clear per-file error reasons and a `run_log.txt`
- Friendly messages on Mac, without Word, without 7-Zip, or when the workbook is on OneDrive/SharePoint
- Split into small, documented procedures with a configuration section at the top

## v1.0 - Original (see `legacy/`)

The first working version, written during my internship. Converted each Word letter to PDF and created a ZipCrypto-protected zip using a password list in Excel. It worked for the real task, but had the weaknesses listed in the header of `legacy/HRLetterAutomation_v1.bas`.
