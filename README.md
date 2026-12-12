# PrintBill v1.7

Holds every job sent to one printer until a billing number is entered, then prints it and logs the pages and cost so clients can be billed.

By Don Coulson.

## How it works

1. Each PC gets a second printer entry, **Billing Printer**, that uses the real printer's own driver.
2. That entry sends its output to PrintBill on the same PC (127.0.0.1, port 9101) instead of to the printer.
3. PrintBill holds the job, asks for the **billing number** and **Black & White or Color**, then sends the job to the real printer unchanged.
4. The job is written to a database on that PC: date, billing number, document, pages, type, price per page, total.

## Get the program

The program is the single file `PrintBill.exe`. It needs Windows 10 or 11 and nothing else.

- **Ready-made:** download `PrintBill.exe` from the newest entry under **Releases** of the GitHub repository (`DonnyIRIS/PrintBill`). Every change pushed to the repository is built and published there automatically.
- **Build it yourself:** open `PrintBill.sln` in Visual Studio, choose **Release** and build. The file is `bin\Release\net48\PrintBill.exe`.

## Set up a PC in one command

Sign in as anyone who uses the PC, open a normal PowerShell window (not "as administrator"), and paste this one line. There is nothing to fill in:

```powershell
& ([scriptblock]::Create((irm https://raw.githubusercontent.com/DonnyIRIS/PrintBill/main/Install-PrintBill.ps1)))
```

It installs the newest release and starts PrintBill, which opens a small window: **Which printer do client jobs print on?** Pick the office printer from the list and press **Set up**. Windows asks for an administrator once, PrintBill creates the Billing Printer, and the PC is ready. The list leaves out things that are not paper printers (PDF, XPS, OneNote, fax); tick **Show every printer on this PC** if the right one is missing.

PrintBill reaches the chosen printer straight at its network address when Windows knows it, and otherwise through the printer's own Windows entry, which also works for USB, shared and maker-specific connections. In that second case the original printer entry has to stay installed.

**The setup is for the whole PC, not for one person.** The Billing Printer is shared by everyone who signs in to the PC, so PrintBill is too:

- The administrator step also puts a copy in `C:\Program Files\PrintBill` that Windows starts at every sign-in. For a person who has no PrintBill yet it installs and starts it; for everyone else it does nothing. Nobody has to run anything when a new person starts using the PC.
- The printer, the prices, and the Billing Printer's name and port are kept once for the PC, in `C:\ProgramData\PrintBill\pc-settings.txt`. Whoever signs in gets a PrintBill that already knows them, and a change one person saves in Settings is picked up by the others.
- Each person keeps their own print log, their own start-at-sign-in switch and their own update settings.

**A PC that was set up with an earlier version** (before December 9, 2026) has the Billing Printer but not the part for everyone. Settings says so in red under **2. Billing Printer**. Press **Create Billing Printer…** there once and approve the administrator prompt.

To skip the question, name the printer on the line, exactly as Windows shows it under Printers & scanners:

```powershell
& ([scriptblock]::Create((irm https://raw.githubusercontent.com/DonnyIRIS/PrintBill/main/Install-PrintBill.ps1))) -Printer "<name of the real printer in Windows>"
```

For full control (a specific address, a different driver source), replace the two values in angle brackets:

```powershell
& ([scriptblock]::Create((irm https://raw.githubusercontent.com/DonnyIRIS/PrintBill/main/Install-PrintBill.ps1))) -PrinterIp <printer IP address> -DriverFrom "<name of the real printer in Windows>"
```

For example `-PrinterIp 192.168.1.50` and `-DriverFrom "HP LaserJet 4100 PCL6"`. The printer's name is the one shown in Windows under Printers & scanners. If the name is not an installed printer, nothing is changed and the installed printers are listed.

It fetches the setup script from this repository, which downloads the newest release, checks it against GitHub's checksum, installs it for that user with its icons, saves the settings, creates the Billing Printer and starts PrintBill. From then on the PC updates itself. Nothing has to be copied to the PC first and no password or token is involved.

If you would rather keep the script on a USB stick or a share, save `Install-PrintBill.ps1` and run it with the same values: `.\Install-PrintBill.ps1 -PrinterIp 192.168.1.50 ...`

- `-Token` is only for a private repository (see Updates).
- `-OfficeKey` joins the PC to the office's shared billing (see Office billing).
- The price per page starts at $0.10 for Black & White and $0.25 for Color. Add `-BwPrice 0.15 -ColorPrice 0.40` (your own figures) to set different prices, or change them later in Settings.
- `-DriverFrom` creates the **Billing Printer** entry with the same driver as the named printer. Windows asks for an administrator once for this. Leave it out when the PC already has a Billing Printer, or to skip that step.
- A PC that already has an older PrintBill is simply brought up to date: the running copy is stopped and replaced, and its print log and settings are kept.
- Use `-WindowsPrinter "Name"` instead of `-PrinterIp` to release jobs through an installed Windows printer (USB or shared).
- Running it again later changes only what you pass; everything else is kept.
- What it did is printed, and also kept in `%LOCALAPPDATA%\PrintBill\install-log.txt`.

The script is a wrapper around the program's own unattended setup, which can be used directly when `PrintBill.exe` is already on the PC:

```
PrintBill.exe /install /printer:192.168.1.50 /bw:0.10 /color:0.25 "/driver:Name of the real printer"
```

Options: `/realprinter:Name` (the simplest: reach this installed printer and create the Billing Printer from it), `/printer:address[:port]`, `/windowsprinter:Name`, `/bw:0.10`, `/color:0.25`, `/driver:Name`, `/queue:Name`, `/port:9101`, `/token:...`, `/repo:owner/name`, `/updates:on|off`, `/clearstuck:minutes`, `/officekey:...` (join office billing), `/nostart`. No window is shown. The exit code is 0 when everything worked, 2 for a mistake in the command or a `/driver` printer that does not exist (nothing is changed), 3 when the install failed, 4 when the install worked but the Billing Printer could not be created.

Afterwards, print a test page to **Billing Printer**, then remove or rename the direct printer entry so people cannot print around PrintBill.

## Set up a PC by hand

1. Copy `PrintBill.exe` to the PC and run it. The first time, it asks which printer client jobs print on; choose **More settings…** there to open the full Settings window described below.
2. Under **1. Real printer**, choose one:
   - **Network printer at IP address** – enter the printer's IP and press **Test**.
   - **Installed Windows printer** – pick the printer (use this for a USB or shared printer).
3. Under **2. Billing Printer**, pick the real printer under **Use the same driver as**, then press **Create Billing Printer…** and approve the administrator prompt.
4. Under **3. Price per page**, check the Black & White and Color prices. They start at $0.10 and $0.25; each can be from $0.01 to $1.00 per page, in whole cents. Billing number 1 is never charged, whatever the prices are.
5. Under **4. This PC**, press **Install for this user**. PrintBill then starts at sign-in and a **PrintBill Log** icon is put on the desktop and in the Start Menu.
6. Under **5. Updates**, leave **Install new versions automatically** ticked.
7. Press **Save**.
8. Print a test page to **Billing Printer** and confirm the prompt appears and the page prints.
9. Remove or rename the direct printer entry so people cannot print around PrintBill. (If jobs are released through an installed Windows printer, that entry has to stay.)

To script step 3 on many PCs, use **Copy setup commands** and run the copied PowerShell as administrator.

## Daily use

1. Print to **Billing Printer**.
2. Enter the billing number, choose Black & White or Color, check the page count, press **Print**. When the billing number has a client name, the name shows under the box, so a mistyped number is noticed before it is billed.
3. **Cancel print** discards the job; nothing prints and nothing is logged.

**Billing number 1 is the no-charge number.** Use it for printing that no client pays for. The job prints as usual and is kept in the Print Log with its pages, but at $0.00: the prompt shows **$0.00 (no charge)**, and number 1 adds nothing to any total or report. Only exactly `1` works this way; `01`, `10` and `1001` are ordinary billing numbers. In **Edit record**, changing a job's billing number to 1 makes it free, and changing it away from 1 gives it today's price.

## Print Log

Open it with the **PrintBill Log** icon on the desktop, or click the PrintBill icon near the clock.

1. **Find client:** type a billing number or a client name. As soon as what you typed points at one client (its exact billing number, its exact name, or the only one left), that client is selected and the tiles show its figures. Part of a document name or user also narrows the list. Clear the box to see everyone again.
2. The eight tiles show, for whatever is on screen: jobs, Black & White pages, color pages, amount to bill, average pages per job, average amount per job, color share of pages, and the first and last job dates.
3. The list on the left totals each client (billing number and name). Click one to see only its jobs; click **All** to go back.
4. **Client name…** (above the job list, or double-click a client in the list) gives the selected billing number a name. Names are optional. Once entered, a name shows in this window, under the billing number box in the print prompt, and in the Excel files, and it can be typed in the Find box. Leave the name empty to remove it.
5. **Today**, **This month**, **Last month** and **All dates** set the period. It opens on this month.
6. **Totals by month** shows pages and amounts per month.
7. **Monthly report** is the month-end list of every client and their total (see below).
8. **Export to Excel** opens the export options (see below).
9. **Edit** and **Delete** fix a mistake in one record: the job that is highlighted in the job list, on the first tab or under the Monthly report. **Settings** opens Settings.

## Monthly report

For billing at the end of each month. Open the Print Log and choose the **Monthly report** tab, or right-click the PrintBill icon near the clock and choose **Monthly Report…**.

1. Pick the **Month**. The list holds every month that has jobs; it opens on the newest one.
2. The table shows one line per client: client name, billing number, jobs, Black & White pages, color pages, Black & White amount, color amount and the total to bill, with a **Total** line at the end. The tiles at the top show the whole month while this tab is open.
3. Under the table is the list of the jobs the report is made of, newest first. It shows the whole month; click a client's line to see only that client's jobs, and the **Total** line to see the whole month again.
4. To fix a mistake, click the job in that list, then **Edit…** (or double-click the job) or **Delete…**. One job is always highlighted, and that is the one the two buttons work on. The report is worked out again at once.
5. Double-click a client's line to open that client's jobs for the month on the first tab.
6. **Export this report to Excel…** saves `PrintBill monthly report YYYY-MM.xlsx` with two sheets:
   - **Monthly report:** the totals for the month, the client table with its Total line, and a chart of the amount to bill by client. It prints upright on one page width.
   - **Jobs:** every job in the month, by billing number and date, with filter and sort arrows.

The period buttons and the Find box at the top do not change the Monthly report; it always covers the whole month for all clients.

## Export to Excel

Press **Export to Excel** in the Print Log. The options start from whatever the log is showing and can be changed:

1. **Dates:** a from and to date, or **This month**, **Last month**, **All dates**.
2. **Billing numbers:** all of them, or only the ones you tick.
3. **Printed in:** Black & White and Color, Black & White only, or Color only.
4. **User** and **Text contains** (billing number, client name, document or user).
5. **Sort by** and **Then by:** date, billing number, document, pages, type, price per page, total or user, ascending or descending. Billing numbers sort as numbers where they are numbers (200 before 1001).
6. **Also include:** a summary sheet with charts and key numbers, a sheet of totals by billing number, and a sheet of totals by month.

The line at the bottom shows how many jobs, pages and dollars will be exported before you press **Export**.

The workbook has:

- **Summary** (first sheet): key numbers (jobs, pages, color share, amount to bill, averages, top billing number, busiest month) and four Excel charts: amount by billing number, Black & White vs Color pages, amount by month, and pages by month. The small tables the charts are drawn from are underneath. It prints landscape on one page width.
- **Jobs**, with Excel's own filter and sort arrows on the header row.
- A **Client** column on the Jobs and totals sheets when any of the exported billing numbers has a client name.
- The totals sheets you chose.
- **Export details**, recording the choices made.

## Office billing: everyone's printing in one report

Each person's print log lives on their own PC. **Office billing** lets every PC also see the others', so one person can open the Print Log, choose **Show: Everyone in the office**, and run the monthly report or the Excel export for the whole office.

**How it works.** Every 15 minutes, and when you press **Update now**, each PC sends its own print log to a private GitHub repository that belongs to the office and fetches the others'. Before anything leaves the PC it is encrypted with a code that only the office's PCs have, so GitHub holds files nobody else can read, with names that do not show a person or a PC. Nothing else is needed: no server, no shared folder. The PCs only need the internet.

**What you need, once:**

1. A **private** GitHub repository for the data, separate from the program's repository. Never use a public repository, and never the one the program comes from.
2. A fine-grained access token that can reach **only that repository**, with **Contents: Read and write** and nothing else. GitHub makes it under Settings > Developer settings > Personal access tokens > Fine-grained tokens. Give it the longest expiry you are comfortable with; when it expires, office billing stops until a new one is entered (PrintBill says so on every PC, and printing and each PC's own log carry on as usual).

**Start it on the first PC.** Right-click the PrintBill icon near the clock > **Office Billing…** > **Start office billing…**. Enter the repository as `owner/name` and paste the token. PrintBill checks that it can write there, turns office billing on for this PC and puts the **office key** on the clipboard. The office key is one long line starting with `PBOFFICE1-`; it holds the repository, the token and the encryption code. **Keep it like a password**: anyone who has it can read and change the office's billing. Store it in a password manager, not in an email.

**Join every other PC.** On each one: **Office Billing…** > **Join with an office key…** and paste the key. Or put it on the setup line when setting up a new PC:

```powershell
& ([scriptblock]::Create((irm https://raw.githubusercontent.com/DonnyIRIS/PrintBill/main/Install-PrintBill.ps1))) -OfficeKey "<the office key>"
```

The key is kept once for the whole PC, protected by Windows, so everybody who signs in to that PC takes part.

**Running the report.** Open the Print Log and choose **Show: Everyone in the office**. The totals, the client list, the monthly report and **Export to Excel** then cover everybody; the **User** column says who printed each job, and the export can be filtered and sorted by user. The line next to **Update now** says how fresh it is and names anyone whose PC has not sent anything for three days or more (usually a PC that has been switched off).

Things to know:

- Anyone on a PC that has joined can see everyone's printing. There is no separate "manager" key.
- Other people's jobs can be looked at but not edited or deleted here. A correction is made on the PC of the person who printed it and reaches the others at the next update.
- A PC sends when PrintBill is running and the internet is up. A job printed just now can take up to 15 minutes to show on other PCs; **Update now** does it straight away.
- Client names are shared too: a billing number named on one PC shows that name on the others, unless they have named it themselves.
- **Leave…** in the Office Billing window takes a PC out again. What it already sent stays in the repository until that person's files are deleted there.
- If the key gets into the wrong hands: delete the token on GitHub (that stops all access at once), make a new one, **Start office billing…** again on one PC and join the others with the new key. The PCs send their logs again by themselves, so the repository can also be emptied at any time.

## Stopping PrintBill

PrintBill is a program that runs in the background for the signed-in user (it is not a Windows service). To stop it:

1. Press **Stop PrintBill** in the Print Log, or right-click the PrintBill icon near the clock and choose **Stop PrintBill**. It asks first.
2. From a script or as an administrator in the user's session, run `PrintBill.exe /stop`. This does not ask.

While it is stopped, anything sent to Billing Printer waits in the Windows print queue. Jobs already waiting for a billing number are kept and asked about again next time.

To start it again, use the **PrintBill Log** icon. It also starts at the next sign-in if that is turned on in Settings.

## Updates

PrintBill keeps itself up to date from the GitHub repository.

**How a change reaches every PC**

1. A change is pushed to the `main` branch of `DonnyIRIS/PrintBill`.
2. GitHub runs the tests, builds `PrintBill.exe` on Windows, and uses it there the way an office does before anything is published (workflow `.github/workflows/release.yml`): it is installed, a document is printed to the Billing Printer, the billing prompt is answered on screen, a stand-in printer receives the job and the print log is checked; it is made to fail and has to come back; and a copy that says it is an older version has to update itself with nobody touching it. This takes about half an hour. If any check fails, nothing is published and the PCs stay as they are.
3. Each installed PrintBill looks at the newest release a minute after it starts and then every 5 minutes. When the release is newer, it downloads the file, checks it, and swaps itself for the new version at the first moment nothing is open (no prompt, no waiting job, no PrintBill window). A note near the clock says it was updated.

**Version numbers**

Releases are numbered `major.minor.run`, for example 1.7.12: `major.minor` comes from `<Version>` in `PrintBill.vbproj`, and the last number goes up by itself with every push. To start a new series, change `<Version>` to, say, `1.8.0`. Changes to `.md` files and `docs/` alone do not make a release.

**No sign-in needed**

The repository is public, so a PC needs no token or account to update. The regular look goes to GitHub's ordinary web page for the newest release, which any number of PCs can ask. GitHub's rationed service (60 requests an hour from one internet address) is only used when there is a newer version to fetch, or when the web page gives no answer; if a request is refused there, it is simply tried again at the next turn.

**If the repository is ever made private: the access token**

GitHub only lets signed-in callers see the releases of a private repository, so each PC would then need a token once:

1. On GitHub: **Settings > Developer settings > Personal access tokens > Fine-grained tokens > Generate new token**.
2. Repository access: **Only select repositories** > `PrintBill`. Permissions: **Contents: Read-only**. Nothing else.
3. In PrintBill **Settings > 5. Updates**, paste it into **Access token** and press **Save**.

The token is stored encrypted for that Windows user and is sent only to `api.github.com`. When it expires, updates stop and Settings says the token was not accepted; make a new one.

**What is checked before a new version is used**

- The download address must be a release file of the configured repository on `api.github.com`.
- The file must have the size and SHA-256 checksum GitHub reports for it.
- It must be PrintBill, in exactly the version the release names, and newer than the running one. An older or equal version is never installed.
- It is started once in a test mode, next to the running PrintBill and without disturbing it, and must manage what PrintBill does when it starts: open this PC's print log, read the settings, receive a print job and build its windows.

If any check fails, nothing changes and Settings shows the reason next to **Check for updates now**. A version that fails the test is tried again an hour later, not every 5 minutes.

**After a new version is installed: the safety net**

The version that was replaced does not simply end. It gives up its windows and the port for print jobs, and then waits for the new version to say that it is up (the new version says so 8 seconds after it has started). If that does not come within 90 seconds, because the new version hangs or stops as it starts, the old version closes it, puts itself back, starts again and tells the person at the PC. That version is then left out on this PC; a later one is installed as usual, and **Update Now** tries the left-out one again. All of it is written to `activity-log.txt`. (Versions up to 1.7.35 do not say that they are up; this applies from the version after it.)

**Things to know**

- Only the installed copy (after **Install for this user**) updates itself. A copy run from a build folder does not.
- To update by hand at any time, right-click the PrintBill icon near the clock and choose **Update Now**. It says whether this is the newest version and, when it is not, downloads and installs the new one straight away. **Check for updates now** in Settings does the same after asking. This works even when automatic updates are switched off.
- A print job that is arriving, waiting or being answered is never interrupted: the new version is installed as soon as that job is finished.
- Untick **Install new versions automatically** to stop updates on a PC.
- The swap takes a few seconds. Jobs sent in that moment wait in the Windows print queue and go through when the new version is up.
- Settings, the print log and held jobs are not touched by an update.

## Where things are kept

| What | Where |
| --- | --- |
| Database (standard SQLite file) | `%LOCALAPPDATA%\PrintBill\PrintBill.db` |
| Jobs waiting for a billing number | `%LOCALAPPDATA%\PrintBill\hold` |
| Record of what PrintBill did and what went wrong | `%LOCALAPPDATA%\PrintBill\activity-log.txt` |
| Installed program | `%LOCALAPPDATA%\Programs\PrintBill` |
| Office key, protected by Windows (only with office billing) | `C:\ProgramData\PrintBill\office-key.dat` |
| Other people's print logs as last received (only with office billing) | `%LOCALAPPDATA%\PrintBill\office` |
| Desktop icon | `PrintBill Log` on the user's desktop (also **Add desktop icon** in Settings) |

Each Windows user on each PC has their own database, and client names are part of it. To see everyone's printing together, turn on **Office billing** (above); without it, a name entered on one PC is not known on another.

## When a job does not print

PrintBill watches the two places a job can get stuck: the Billing Printer's queue (on the way to PrintBill) and, when jobs are sent on through the real printer's Windows entry, that printer's queue. It looks every 20 seconds.

- **It says what is stuck and why.** A job that has been in trouble for a minute brings up a notice and the **Check Printing** window, with the reason in plain words: the printer is offline, out of paper, has a jam or an open door, is paused in Windows, and so on.
- **It asks the printer itself.** When the printer's network address is known, PrintBill checks that its printing port answers and asks it the standard status question (SNMP) for paper, toner, doors and jams, and for what its screen shows. Nothing is printed and nothing on the printer is changed. Many printers have status answers switched off; PrintBill then says so and reports only whether the printer is reachable. A printer on a USB, WSD or maker-specific port has no address to ask at, so only what Windows reports is known.
- **A send that fails tells you why.** When a job cannot be sent to a printer at an address, the message in the billing window includes the printer's own reason. The job stays held and nothing is logged until it has been sent.
- **It clears stuck jobs.** **Clear stuck jobs…** in Check Printing removes them at once. A job stuck for 30 minutes is removed automatically, so that it does not print later when nobody expects it; change the time, or set 0 for never, under **4. This PC** in Settings. A removed job that had already been billed is taken off the print log. In the real printer's queue PrintBill only removes by itself the jobs it sent there; a job somebody printed straight to that printer is reported but left for a person to clear. A job that belongs to another Windows user can only be removed by that person or an administrator, and Check Printing says so.
- **Check Printing at any time:** right-click the PrintBill icon and choose **Check Printing…**, or run `PrintBill.exe /check`. It lists what is wrong, what to do about each thing, and what is fine. **Copy report** puts all of it on the clipboard, with PrintBill's recent activity, to paste into an e-mail.
- **`activity-log.txt`** in the data folder is a running record of jobs received, sent and logged, and of anything that got stuck. It holds document names but nothing of the documents themselves.

## When something goes wrong with PrintBill itself

- **PrintBill stops unexpectedly.** The cause is written to `activity-log.txt` and PrintBill starts itself again within a few seconds. Jobs that were waiting for a billing number are kept and asked about again. If it stops three times within ten minutes it stays stopped, so that a fault that repeats cannot loop; start it from the **PrintBill Log** icon.
- **A window runs into a problem.** The problem is written to `activity-log.txt` and said in a note near the clock (a note, not a message that has to be answered, so the next billing prompt is not held up); PrintBill carries on receiving and printing.
- **The print log cannot be read (a damaged file).** PrintBill still starts: the damaged file is kept next to the database as `PrintBill.db.damaged-<date and time>`, a new print log is begun, and a notice says so. Nothing is deleted.
- **PrintBill cannot receive print jobs because the port is in use.** It keeps trying every few seconds and says who has the port: another person signed in to the same PC whose PrintBill started first (it clears when that person signs out), another program (by name), or a program that has already ended (restart PrintBill, then the PC). **Check Printing** shows the same.
- **The port stops answering while PrintBill runs.** PrintBill notices, opens it again and writes that down.
- **Something on the PC opens the port and sends nothing.** Once a print job is waiting behind it, it is let go after 30 seconds of silence, so the job does not wait for the full five minutes. (With nothing waiting behind it, it keeps its connection for those five minutes, so a print job that is merely slow to begin is never cut off.)

## Things to know

- **Page counts** come from two places, and the prompt says which was used:
  - *Counted from the print data* for drivers that send PCL 6, PCL 5, PostScript or Epson ESC/P-R. That covers Epson inkjets, and Xerox and Canon printers when their PCL 6 or PostScript driver is used.
  - *Reported by Windows* for every other driver, including Canon's UFR II drivers, whose data format is not published. For this to be right, the Billing Printer must be set to **Start printing after last page is spooled** (Printer properties > Advanced). **Create Billing Printer** sets it; Settings warns if it is off.
  - When both are available and disagree, the prompt shows both numbers.
  - The number can always be corrected in the prompt. Pages are printed sides. A job of 250 pages or more asks "is that right?" before it prints.
- **The billing box suggests earlier numbers but never fills them in**, so what is typed is what is billed. Pick a suggestion from the list to use it.
- **Color or Black & White** is chosen by the person printing. PrintBill pre-selects it when the job says how it was sent.
- **If PrintBill is not running**, jobs sent to Billing Printer wait in the Windows print queue and go through once it is started.
- **Held jobs survive a restart.** If the PC is shut down with a prompt open, the prompt comes back next time.
- **Jobs stuck in the Billing Printer queue with "Error"** mean nobody's PrintBill is running to receive them. The usual reason is a person other than the one who installed it printing on a PC that was not yet set up for everyone (see *Set up a PC in one command*). The jobs go through by themselves once PrintBill is running for the person signed in.
- **One PrintBill at a time per PC.** If two people are signed in at once (Switch user), the first one's PrintBill receives every job, and its questions appear on that person's screen. The second person's PrintBill says so, by name. Sign out instead of switching.
- **Uninstalling** removes PrintBill for the person who does it, and Windows will not bring it back for them. On a PC set up for everyone it also offers to stop setting it up for other people.
- **Billing Printer shows Offline:** open its port in Printer properties > Ports > Configure Port and clear **SNMP Status Enabled**.
- **Printer options missing** (trays, finisher): set them under Printer properties > Device Settings on Billing Printer. It cannot query the printer for them itself.
- **Checking a page count:** after any job, `last-job-info.txt` in the data folder says what kind of print data it was, what was counted, and what Windows reported. It holds the document's name but none of its content. To add exact counting for another printer language, also tick **Keep a copy of the most recent job's data** in Settings, print one job, and send `last-job-sample.prn`.

## Repository layout

- Root: the Visual Studio solution and all program source files.
- `.github/workflows/release.yml`: tests, builds, checks on Windows and publishes a release on every push to `main`.
- `Install-PrintBill.ps1`: sets a PC up in one command.
- `tests/windows-check.ps1`: run by the workflow on a real Windows machine before a release is published: the Print Log's Monthly report used to correct a job with Edit and Delete in the real window, unattended install, the install script, a job printed to the Billing Printer reaching PrintBill, a second Windows user getting PrintBill at sign-in, a stuck job being noticed and removed, office billing through GitHub itself (on a branch made and removed by the check), the self-update swap on a running copy, and then PrintBill used as a person and a printer use it: documents are printed, the billing prompt is answered on screen (through Windows' UI Automation), a stand-in printer receives them byte for byte and the print log is checked, including a cancelled job, a printer that is off and comes back, several jobs at once and a restart with a prompt open. It also makes PrintBill fail on purpose to see it come back, runs 300 jobs in a row, measures what the running PrintBill keeps hold of over twenty more jobs (answered with plain Windows messages, and again through the accessibility route a screen reader uses), lets a copy that says it is an older version update itself with nobody touching it, and hands PrintBill an update that hangs or fails as it starts to see the previous version put back. (The faults are made through `TestHooks.vb`, which does nothing unless the environment variable `PRINTBILL_CHECKS` is 1; only the checks set it.) Last, it takes the step every PC takes when a release is published: the newest published release itself, exactly as downloaded, is installed with updates on and has to replace itself with the build being checked, with nobody touching it. For that one check the build machine's hosts file sends `github.com` and `api.github.com` to a stand-in on the same machine (`tests/UiShots/StandInGitHub.vb`) that offers the new build as the newest release, with a certificate made on the spot and trusted on that machine alone; all of it is taken away again when the check ends, and it runs only on GitHub's build machine, which is thrown away after every run. To try out some checks only, start the workflow by hand with **only** set to part of their titles (for example `11b`); such a run never publishes.
- `tests/windows-quick.ps1`: a short look at two windows alone on Windows: the billing prompt (cancelled with the mouse, the Esc key, the X and through a screen reader's route) and the Print Log's Monthly report (a job corrected there with Edit and Delete, with pictures kept), for when only those have changed. Started by hand: run the workflow with **quick** set to `yes`; it never publishes.
- `tests/PrintBill.Tests`: automated tests for the database (also a damaged one), page counting (also 1,200 deliberately damaged print jobs), hold-and-release, the port for print jobs (broken, stalled and silent connections), Excel export, the update rules and the update's safety net, the PC's shared settings, stuck-job detection, the printer status question and office billing (encryption, what is sent and received, GitHub's answers) (run on .NET 8, not part of the solution).
- `tests/samples`: small print jobs in several printer languages, used by the tests.
- `tests/UiShots`: shows each window on its own for visual checks, runs the updater against a stand-in server, and holds what the Windows checks use to act as a printer, as a person at the prompt and as GitHub offering a new release.

