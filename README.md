# Teams Attendance Recorder

A Chrome / Edge extension that records **everyone who attends a Microsoft Teams meeting** for the whole session (name, email, role, join and leave times, minutes attended, how many times they joined) and keeps the report **saved and updated in your Downloads folder** as Excel, Word, PDF and/or CSV.

## Install (one time)

1. Download this repository (**Code › Download ZIP** on GitHub) and unzip it somewhere permanent, for example `Documents\Extensions\Teams-Attendance-Recorder`. Don't delete the folder afterwards: Chrome loads the extension from it.
2. Open `chrome://extensions` (in Edge: `edge://extensions`).
3. Turn on **Developer mode** (top right in Chrome, left side in Edge).
4. Click **Load unpacked** and choose the unzipped folder (the one that contains `manifest.json`).
5. A setup page opens. Press **Test automatic saving**. If it says Chrome asked where to save, open Chrome's download settings and turn off **"Ask where to save each file before downloading"**. Otherwise a Save box would pop up every minute.
6. Pin the extension: puzzle-piece icon › pin **Teams Attendance Recorder**.

## Use

- Take the class in **Teams on the web** in the same browser: `teams.microsoft.com`, which now opens as `teams.cloud.microsoft`. The Teams desktop app can't be read by any browser extension.
- Recording **starts by itself** when you join. A small badge at the bottom-left of the Teams page shows how many people are in the meeting and when the file was last saved.
- The report is re-saved every minute (you can change this) to `Downloads/Teams Attendance/<meeting name> - <date> <time>.xlsx` (and .docx / .pdf / .csv if chosen). It's the same file each time, overwritten with the latest data.
- When you leave the meeting, a final version is saved. If you rejoin within 10 minutes, the same report continues instead of starting a new file.
- Click the extension button for: live counts, **Save now**, **Stop & save final**, renaming the file, choosing a class list, re-saving older reports in another format, and settings.

## What is in the report

| Column | Meaning |
|---|---|
| Name, Email, Role | As shown in Teams (Organizer, Presenter, Attendee, Guest). |
| Joined / Left | First time and last time the person was in the meeting ("In meeting" while they still are). |
| Minutes, Attended % | Total time in the meeting (rejoins added up) and its share of the whole session. |
| Times Joined | More than 1 means the person dropped out and came back. |
| Status | Present, or "Below X%" if you set a minimum % in Settings. |

The Excel file also has a **Join-Leave Log** sheet with every join and leave in order. People waiting in the lobby and people who were invited but never joined are not counted.

## Class lists (optional, recommended)

In the popup › **Class lists**, import an Excel or CSV file with a **Name** column, plus **Roll No.** and **Email** if you have them. Choose the list for a meeting from the popup (it is remembered for recurring meetings). The report then shows **every student on the list** with roll number, Present / Absent, and their Teams name, and lists anyone else who joined separately. Names are matched even when the case or word order is different ("DAS RAHUL" = "Rahul Das").

## Good to know

- **How it reads attendance.** It reads the live participant list that the Teams web page already has, so you don't need to keep the People panel open. If a Teams update ever changes that, it automatically falls back to reading the **People panel**, and the badge asks you to open it. In that mode it scrolls the list every 30 seconds to catch everyone in large classes.
- **Emails.** Teams doesn't show emails in the participant list, so the extension fills them from profile data that Teams has already loaded. Usually most are found, but some can be blank, and guests never have one. A class list with emails fills every gap.
- **If the Excel/Word file is open** while class is running, Windows locks it. The extension then writes to `... - live copy.xlsx` until you close the file.
- **Privacy.** Everything stays on your computer. The extension sends nothing anywhere; it only saves files to your Downloads folder.
- It records any Teams call or meeting you join in the browser. Turn off "Start recording automatically" in Settings if you prefer to press Start yourself.

## Files

`manifest.json` · `background.js` (saving files on a timer) · `content.js` (tracking joins and leaves on the Teams page) · `page-hook.js` (reads Teams' live participant list) · `popup.*` · `welcome.*` · `lib/` (Excel, Word, PDF, CSV writers and the report builder) · `icons/`

## License

MIT. Free to use, copy and adapt; see [LICENSE](LICENSE).
