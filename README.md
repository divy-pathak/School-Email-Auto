# NLF School Email Sender – Setup Guide

Sends the NLF Board Test Series email (with 2 PDF attachments) to every school
in `1 DEC mail sent.xlsx`, and marks each row **Sent** / **Failed** in the sheet.

---

## One-time setup

### Step 1 – Install Python
- **Windows:** go to https://www.python.org/downloads/ → click **Download Python** → run it.
  **IMPORTANT:** on the first screen tick **"Add python.exe to PATH"**, then click **Install Now**.
- **Mac:** go to https://www.python.org/downloads/ → download → open and click through the installer.

### Step 2 – Put the folder on your computer
Unzip the folder you received (e.g. onto your Desktop). It should contain:

| File | What it is |
|---|---|
| `1 DEC mail sent.xlsx` | List of schools (status gets filled in here) |
| `Student_Report_Sample.pdf`, `School_Results_Report.pdf` | Attached to every email |
| `.env` | Settings + password (you edit this once) |
| `start_windows.bat` / `start_mac.command` | Double-click these to run |
| `templates/` | The email text |

> Can't see `.env`? It is a hidden file. Windows: File Explorer → **View → Show → Hidden items**.
> Mac: in Finder press **Cmd + Shift + .** (dot).

### Step 3 – Add the email password
1. Right-click `.env` → **Open with** → **Notepad** (Windows) or **TextEdit** (Mac).
2. Find the line `SMTP_PASSWORD=` and type the Hostinger mailbox password right after `=`
   (no spaces, no quotes). Example: `SMTP_PASSWORD=MyPass123`
3. Save and close.

---

## Sending emails

1. **Close the Excel file** if it's open.
2. Double-click:
   - **Windows:** `start_windows.bat`
   - **Mac:** `start_mac.command` (first time: right-click → **Open** → **Open**)
3. A menu appears:
   - **1** – Send one test email to yourself. **Always do this first** and check it arrived with both PDFs.
   - **2** – Send to the next 20 schools.
   - **3** – Send to all remaining schools (takes several hours – leave the window open and the computer awake).
   - **4** – Retry the schools that failed.
4. When done, open the Excel file – column **Mail status** shows Sent / Failed for each school.

It is safe to close the window or re-run any time – schools already marked **Sent** are never emailed twice.

---

## Common problems

| Message | Fix |
|---|---|
| `'python' is not recognized` | Reinstall Python and tick **"Add python.exe to PATH"** |
| `535 authentication failed` | Wrong password in `.env`, or SMTP not enabled for the mailbox in Hostinger |
| `Permission denied` on the xlsx | Close the Excel file and run again |
| Many **Failed** rows with "limit"/"quota" | Daily Hostinger limit reached – wait until tomorrow, then choose **3** again |

**Never share the `.env` file publicly – it contains the password.**
