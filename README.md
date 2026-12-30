Xournal-to-OneNote-Ink-Converter
runs in Windows PowerShell, do not run as administrator
xopp-to-onenote.ps1 takes the ink from one Xournal++ page and inserts it straight into the page you have open in OneNote. You don't need the Azure setup or Python. I couldn't run it here (no Windows or OneNote), so try it on a blank page first.

Put the script and your .xopp file in the same folder on your PC.
Open the desktop OneNote app and click the page where you want the ink.
Open that folder in File Explorer, type powershell in the address bar and press Enter.
Run this, changing the file name and page number:
powershell
powershell -ExecutionPolicy Bypass -File .\xopp-to-onenote.ps1 .\notes.xopp -Page 1
Instead of notes.xopp, type in the actual name of your Xournal file

The Bypass setting applies only to that run. Don't run it as administrator, since OneNote may then refuse the connection.

Each stroke should arrive as OneNote ink that you can erase or lasso-select. Pen color and highlighter carry over, but each stroke gets one width, and typed text, images and backgrounds are left out.



powershell -ExecutionPolicy Bypass -File .\xopp-to-onenote.ps1 .\notes.xopp -Page 1

The page number is the page's position in Xournal++, counting from 1: the first page is 1, the second is 2, and so on. If your notes are only one page, 1 is right.

If your file isn't called notes.xopp, swap in its real name, with quotes if it has spaces, such as ".\my notes.xopp". Keep the OneNote page you want the ink on open when you run it.
