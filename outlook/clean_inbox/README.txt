INBOX CLEANER

Needs Classic Outlook on Windows 10/11 (64-bit). Nothing is installed.

Before you start
 1. Switch to Classic Outlook and let it finish downloading mail.
    Microsoft 365/Exchange: File > Account Settings > Account Settings >
    Change > "Download email for the past" = All. Otherwise older mail is
    missing from both the scan and the PST backup.
 2. Make the PST backup: File > Open & Export > Import/Export >
    Export to a file > Outlook Data File (.pst). Open it to check it.

Run
 Double-click "Inbox Cleaner.bat" (not as administrator) and follow steps 1-4.
 In the spreadsheet, change N to Y (or y) for each sender to delete.
 To mark several at once, select the cells, type Y and press Ctrl+Enter
 (Alt+Enter in LibreOffice).

 "Demo - pretend mail.bat" shows the interface without Outlook.

Good to know
 - Only the Inbox itself is read and cleaned, never its sub-folders.
 - Emails go to Deleted Items. Emptying that is up to you.
 - The spreadsheet and a log of every email moved are saved on the PC in
   Documents\Inbox Cleanup. They contain the client's mail details.
