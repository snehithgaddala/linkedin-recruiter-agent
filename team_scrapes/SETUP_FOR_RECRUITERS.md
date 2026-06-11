# LinkedIn Scraping Worker — Setup Guide for Recruiters

This guide walks you through setting up the **LinkedIn scraping worker** on your office
desktop. Once it's set up, it will quietly run in the background — every 15 minutes it
picks the next LinkedIn profile from your Excel queue, scrapes the public information,
writes the result into a second sheet, and marks the row as **Done**. You do not need
to leave the worker window open and click anything; you just keep adding URLs to the
Excel file.

> **Time to complete: about 45 minutes the first time.**
> **You only do this once per desktop.** After that, you just add LinkedIn URLs to the
> Excel file.

If you get stuck at any step, ping the engineering team — don't guess. There is no
penalty for asking.

---

## What you'll have at the end

- One Excel workbook on your **OneDrive** with two tabs:
  - **Input** — where you paste LinkedIn profile URLs to scrape
  - **Output** — where the worker writes the scraped data
- A small program (the "worker") running on your desktop, logged in to *your* LinkedIn
  account, scraping one profile every ~15 minutes.
- The same scraped data also saved as JSON files inside a OneDrive folder so the
  engineering team can roll all teammates' scrapes into one master Excel.

---

## Part 1 — Install the tools on your desktop (~20 min, one time)

You'll install three things: **Python**, **uv** (a package manager), and the
**linkedin-mcp-server** code. After this part is done, you'll never run these install
commands again.

### Step 1.1 — Install Python 3.12 or newer

1. Open your browser and go to <https://www.python.org/downloads/>.
2. Click **Download Python 3.12.x** (or any version 3.12 or newer).
3. Run the installer.
4. **VERY IMPORTANT** — on the first page of the installer, tick the checkbox **"Add
   python.exe to PATH"** *before* clicking "Install Now". If you forget this, the rest
   will not work.
5. Click **Install Now** and let it finish.
6. Open **PowerShell** (press the Windows key, type `powershell`, press Enter).
7. Type this and press Enter:

   ```powershell
   python --version
   ```

   You should see something like `Python 3.12.7`. If you see "command not found", you
   missed the PATH checkbox — uninstall Python and redo this step.

### Step 1.2 — Install `uv`

`uv` is the tool that downloads and runs the worker code for you.

1. In the same PowerShell window, paste this command and press Enter:

   ```powershell
   powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
   ```

2. **Close PowerShell entirely**, then open a fresh PowerShell window.
3. Verify it installed:

   ```powershell
   uv --version
   ```

   You should see something like `uv 0.5.x`. If "command not found", restart your
   computer and try the check again.

### Step 1.3 — Get the worker code

Ask the engineering team for **a copy of the `linkedin-mcp-server` folder** — they will
give you a USB drive, a OneDrive link, or a Git repository URL.

Once you have it:

1. Copy the entire `linkedin-mcp-server` folder to your Desktop. Final location:

   ```
   C:\Users\<your-username>\Desktop\linkedin-mcp-server\
   ```

2. Open PowerShell, go into that folder, and install everything the worker needs:

   ```powershell
   cd C:\Users\<your-username>\Desktop\linkedin-mcp-server
   uv sync --group automation
   uv run patchright install chromium
   ```

   The first line moves PowerShell into the folder.
   The second line downloads all the Python libraries the worker uses.
   The third line installs a real Chrome browser that the worker controls invisibly in
   the background. **All three commands must finish without red error text.**

If any of those commands fail with a red error, stop and contact engineering. Do **not**
continue with a half-installed setup.

---

## Part 2 — Log in to LinkedIn with your account (one time)

The worker scrapes using *your* LinkedIn account. You need to log in once so it can
remember your session.

1. In the same PowerShell window (still inside the `linkedin-mcp-server` folder), run:

   ```powershell
   uv run -m linkedin_mcp_server --login
   ```

2. A real Chrome window will open and go to LinkedIn's login page.
3. Type your **office LinkedIn email** and **password**, log in normally, and complete
   any 2FA / SMS code the same way you would in your normal browser.
4. When LinkedIn finally shows you the home feed, the worker will detect that login
   succeeded and close the window on its own. Wait for PowerShell to say something like
   "Login successful, session saved." Then you're done with this step.

> **Why your account?** Each teammate scrapes from their own LinkedIn account so that:
> - Only your existing connections are scraped from your network
> - The volume per account stays low (one profile every 15 minutes ≈ 96 profiles/day max)
> - If one account hits a temporary block, no one else's worker is affected

**Do not share your LinkedIn login with anyone, including engineering.** The session is
stored privately on this desktop only.

---

## Part 3 — Set up your Excel queue file (one time)

This is the simplest part. You will create one `.xlsx` file inside a OneDrive folder.
The worker reads from it and writes to it; OneDrive then syncs the file automatically
to the cloud and back to any other devices you sign in on.

### Step 3.1 — Make sure OneDrive is signed in

1. Look at the system tray (bottom-right of your screen, near the clock). You should
   see a **blue cloud icon**.
2. Right-click it → check that it says "Signed in as &lt;your office email&gt;". If it's
   not signed in, sign in with the same Microsoft 365 account you use for Outlook.
3. Click the cloud icon → **Open folder**. Confirm you can see a folder like
   `C:\Users\<you>\OneDrive - <Your Company>` (Business) or `C:\Users\<you>\OneDrive`
   (Personal). That's the local copy that auto-syncs to the cloud.

### Step 3.2 — Create the queue file from the worker

You don't have to build the Excel file by hand — the worker can create it for you with
the right tabs and column headers already in place. Run this once:

```powershell
cd C:\Users\<your-username>\Desktop\linkedin-mcp-server

uv run python team_scrapes\sheet_worker.py `
  --excel-file "$env:OneDrive\linkedin-scrapes\queue.xlsx" `
  --raw-output-dir "$env:OneDrive\linkedin-scrapes\$env:USERNAME\raw" `
  --scraper-account <YOUR_LINKEDIN_USERNAME> `
  --once
```

> `<YOUR_LINKEDIN_USERNAME>` is the slug from your own LinkedIn URL — for example, if
> your profile is `https://www.linkedin.com/in/nanii-undefined/`, your username is
> `nanii-undefined`.

What this command does:

- Creates `C:\Users\<you>\OneDrive\linkedin-scrapes\queue.xlsx` (the worker auto-creates
  any missing folders).
- Inside that file, creates two tabs: **Input** (with the header row already filled in)
  and **Output** (empty).
- Looks for a pending URL. Since the file is brand new there's nothing to do, so the
  worker exits cleanly after the message `"No pending rows. Will check again on the
  next tick."` (the `--once` flag means "do at most one scrape and then exit").

If you go to your OneDrive folder now, you should see `queue.xlsx` there. Open it in
Excel — both tabs should look correct.

### Step 3.3 — Add some LinkedIn URLs

1. Open `queue.xlsx` in **Excel desktop** (or Excel Online — see the box below for the
   tradeoff).
2. Click the **Input** tab.
3. Starting from row 2 (just under the header), paste LinkedIn profile URLs into
   column A — one per row. Examples:

   ```
   https://www.linkedin.com/in/williamhgates/
   https://www.linkedin.com/in/satyanadella/
   https://www.linkedin.com/in/jeffweiner08/
   ```

4. Leave columns B–E **empty** for those rows. The worker fills them in as it
   processes each row.
5. **Save and close the file in Excel desktop** before you run the worker. (Why this
   matters is explained right below.)

> **⚠ Important — desktop Excel vs Excel Online**
>
> Excel desktop puts a hard lock on the file while you have it open, which prevents the
> worker from writing to it. There are two ways around this:
>
> 1. **Easy way (recommended):** edit the file only briefly in Excel desktop, then
>    close it. The worker is patient — it just retries each tick. While you're adding
>    URLs, the worker will skip that tick with a "file is locked" log message.
> 2. **Always-on way:** edit the file in **Excel Online** instead, via OneDrive in your
>    browser. Excel Online does *not* lock the file, so you and the worker can write
>    at the same time. To open in Excel Online: go to <https://office.com>, navigate to
>    OneDrive, click `queue.xlsx`. You can leave that browser tab open all day.
>
> Either approach is fine. Excel Online is more convenient long-term; Excel desktop is
> more familiar — pick what suits you.

---

## Part 4 — Do a first test scrape (~5 min)

Now that the file has a real URL in it, let's do a single dry-run scrape end-to-end
before turning the worker into a 24/7 process.

1. In your PowerShell window (still inside the `linkedin-mcp-server` folder), run the
   **same command as Step 3.2**:

   ```powershell
   uv run python team_scrapes\sheet_worker.py `
     --excel-file "$env:OneDrive\linkedin-scrapes\queue.xlsx" `
     --raw-output-dir "$env:OneDrive\linkedin-scrapes\$env:USERNAME\raw" `
     --scraper-account <YOUR_LINKEDIN_USERNAME> `
     --once
   ```

2. What you should see in PowerShell:
   - "Using Excel file C:\\Users\\...\\queue.xlsx"
   - "Row 2: scraping username='williamhgates' ..."
   - About 20–60 seconds later: "Row 2: scrape complete ..." and "Row 2: marked Done".

3. Open `queue.xlsx` in Excel (or refresh Excel Online):
   - The **Input** tab row's **Status** column shows **Done**, and **Scraped At** has
     a timestamp.
   - The **Output** tab gained a new row with the scraped fields filled in.
   - On disk under
     `C:\Users\<you>\OneDrive\linkedin-scrapes\<you>\raw\` there's a new file like
     `2026-06-11__williamhgates.json`.

4. If it worked: **great**, you're ready for the full setup. If not, jump to the
   Troubleshooting section at the bottom.

---

## Part 5 — Turn the worker into a background task (~10 min, one time)

Now we'll make the worker auto-start when you log in to your desktop and keep running
quietly in the background.

### Step 5.1 — Create a launcher script

1. Open Notepad.
2. Paste this exact text, then **replace the placeholder** with your real LinkedIn
   username:

   ```powershell
   $env:LINKEDIN_SCRAPER_ACCOUNT = "<YOUR_LINKEDIN_USERNAME>"
   Set-Location "C:\Users\$env:USERNAME\Desktop\linkedin-mcp-server"

   uv run python team_scrapes\sheet_worker.py `
     --excel-file "$env:OneDrive\linkedin-scrapes\queue.xlsx" `
     --raw-output-dir "$env:OneDrive\linkedin-scrapes\$env:USERNAME\raw" `
     *>> "$env:USERPROFILE\linkedin-worker.log"
   ```

3. Save the file as **`run-linkedin-worker.ps1`** inside your `linkedin-mcp-server`
   folder.
   - When saving in Notepad, change the dropdown "Save as type" to **All Files** so it
     doesn't append `.txt`.
   - Final path:
     `C:\Users\<your-username>\Desktop\linkedin-mcp-server\run-linkedin-worker.ps1`

### Step 5.2 — Test the launcher

1. Right-click `run-linkedin-worker.ps1` → **Run with PowerShell**.
2. A PowerShell window opens, the worker starts. After ~30–60 seconds you should see
   `queue.xlsx` getting updated.
3. Press **Ctrl+C** in the PowerShell window to stop the worker. (We'll automate this
   in the next step.)
4. Open `C:\Users\<you>\linkedin-worker.log` in Notepad to confirm logs are being saved.

### Step 5.3 — Schedule it to start when you log in

We'll use Windows Task Scheduler so the worker auto-starts every morning when you log
in to your desktop.

1. Press the Windows key, type **Task Scheduler**, and open it.
2. In the right-hand panel, click **Create Task...** (not "Create Basic Task" — Create
   Task gives more options).
3. **General tab**:
   - Name: `LinkedIn Scrape Worker`
   - Description: `Scrapes one LinkedIn profile every ~15 minutes from the Input sheet.`
   - Tick **Run only when user is logged on**.
   - Tick **Run with highest privileges**.
4. **Triggers tab**:
   - Click **New...**
   - Begin the task: **At log on**.
   - Specific user: select your own Windows user.
   - Tick **Delay task for: 1 minute** (gives OneDrive time to sync first).
   - Tick **Stop task if it runs longer than: 1 day** (the worker will be restarted
     fresh each morning).
   - Tick **Enabled**.
   - Click **OK**.
5. **Actions tab**:
   - Click **New...**
   - Action: **Start a program**.
   - Program/script: `powershell.exe`
   - Add arguments:

     ```
     -ExecutionPolicy Bypass -WindowStyle Hidden -File "C:\Users\<your-username>\Desktop\linkedin-mcp-server\run-linkedin-worker.ps1"
     ```

   - Click **OK**.
6. **Conditions tab**:
   - **Untick** "Start the task only if the computer is on AC power" (so it keeps
     running on a laptop on battery).
7. **Settings tab**:
   - Tick **Allow task to be run on demand**.
   - Tick **If the task fails, restart every: 5 minutes**, up to **3 times**.
   - Tick **If the running task does not end when requested, force it to stop**.
8. Click **OK**. If it asks for your Windows password, type it.

### Step 5.4 — Verify the scheduled task

1. In Task Scheduler, find your **LinkedIn Scrape Worker** task in the list, right-click
   it, and choose **Run**.
2. Open the log file (`C:\Users\<you>\linkedin-worker.log`) in Notepad and look for the
   line `"Worker ready (interval=900s ±90s, …)"`. That confirms it's alive.
3. Open `queue.xlsx`. Within a couple of minutes, one of your pending URLs should flip
   to "Done" and the Output tab should grow.

---

## How to use the worker day-to-day

This is the **only thing you need to do day-to-day**.

1. Open `queue.xlsx` (Excel desktop or Excel Online — your choice).
2. In the **Input** tab, paste LinkedIn profile URLs you want scraped into column A.
   Leave columns B–E empty.
3. Save (Excel desktop) or just type (Excel Online).

That's it. The worker will pick the next pending row roughly every 15 minutes and
process it in the background. You can close Excel, work on other things, or even shut
down OneDrive — it keeps running.

### Pacing

- **One profile every 15 minutes** is the maximum cadence (≈ 96 profiles per 24h per
  account). This is set deliberately. **Do not lower the interval**, even if you have
  a long backlog — slow and steady avoids account suspensions.
- If you queue 50 URLs at once, the worker will quietly chew through them over ~12.5
  hours. That's normal.

### Reading the Output tab

The Output tab grows by one row per successful scrape:

| Column                | What it is                                                                 |
|-----------------------|----------------------------------------------------------------------------|
| Scraped At            | UTC timestamp                                                              |
| LinkedIn Username     | the slug from `/in/<x>/`                                                   |
| LinkedIn URL          | full URL from the Input tab                                                |
| Name                  | from the profile header                                                    |
| Headline              | the one-liner under the name                                               |
| Location              | best-effort parsing                                                        |
| Connections           | "500+", "146", etc.                                                        |
| Followers             | number of followers                                                        |
| Sections Scraped      | which sections were extracted (e.g. `experience, education, posts`)        |
| Scraped By            | your Windows username                                                      |
| Scraper Account       | your LinkedIn username                                                     |
| Sections JSON         | full raw text of every section (used by the engineering rollup)            |

The first 11 columns are for quick browsing. The **Sections JSON** column is dense —
it's there for engineering to parse later when building the master Excel.

### Status values in the Input tab

| Status   | What it means                                                            | What to do |
|----------|--------------------------------------------------------------------------|------------|
| (empty)  | Not scraped yet; will be picked up by the worker                         | nothing    |
| Pending  | Same as empty — will be picked up                                        | nothing    |
| Done     | Scraped successfully. See the Output tab for the result.                 | nothing    |
| Error    | Something went wrong. **See column E (Error) for the reason.**           | see below  |

If a row goes to **Error**:

- Read column E. Common reasons:
  - "URL does not look like https://www.linkedin.com/in/..." → fix or delete the row.
  - "Authentication failed" → your LinkedIn session expired. Stop the worker (Part 6),
    log in again with `uv run -m linkedin_mcp_server --login`, and start the worker
    again.
  - Anything else → copy the error text and ping engineering.
- To retry a row that errored, delete the values in columns B–E (so the row goes back
  to empty Status), or change "Error" to "Pending".

---

## Part 6 — Common operations

### Stop the worker temporarily

1. Open Task Scheduler.
2. Find **LinkedIn Scrape Worker** in the list.
3. Right-click → **End** (kills the running instance).
4. Right-click → **Disable** (keeps it from starting on next login).

### Start it again

1. Same place: right-click → **Enable**, then right-click → **Run**.

### Check that it's still running

1. Open Task Scheduler, find the task. The **Status** column should say **Running**.
2. Or: open the log file `C:\Users\<you>\linkedin-worker.log` and scroll to the bottom.
   The latest line should be from within the last 20 minutes.

### Re-login to LinkedIn (when session expires)

LinkedIn sessions typically last for weeks but can expire. If the worker logs
"Authentication failed":

1. Stop the task (see "Stop the worker temporarily" above).
2. Open PowerShell, go into the folder:

   ```powershell
   cd C:\Users\<your-username>\Desktop\linkedin-mcp-server
   uv run -m linkedin_mcp_server --login
   ```

3. Complete the LinkedIn login in the browser window that opens (same as Part 2).
4. Re-enable and run the scheduled task again.

### Add more URLs

Just paste them into column A of the Input tab. Save the file. No need to restart
anything.

### Change which sections get scraped

By default the worker scrapes: `main_profile, experience, education, certifications,
skills, posts`. To change that, edit the `run-linkedin-worker.ps1` file and add a
`--sections` argument:

```powershell
--sections "experience,education,certifications,skills,projects,honors,contact_info"
```

Available sections: `experience`, `education`, `interests`, `honors`, `languages`,
`certifications`, `skills`, `projects`, `contact_info`, `posts`.

More sections = slower scrape (still well within the 15-minute window for normal
profiles).

---

## Troubleshooting

### "FileNotFoundError" pointing to queue.xlsx

You haven't created the file yet. Run the **Step 3.2** command — the `--once` run with
`--excel-file` creates the workbook (and any missing folders) for you.

### Worker log keeps saying "file is locked" / "open in Excel desktop"

You have `queue.xlsx` open in **Excel desktop** right now, which Windows treats as an
exclusive write lock. Two fixes:

- **Close** the file in Excel desktop. The worker will pick up where it left off on
  the next tick (within a few minutes).
- Or switch to **Excel Online** in your browser (via <https://office.com>) — that
  doesn't lock the file, so you and the worker can both edit at the same time.

### "No source authentication found. Run with --login..."

You skipped Part 2, or the LinkedIn session expired. Do Part 2 again.

### Worker says "No pending rows" forever

All the URLs in your Input tab already have a Status filled in (Done, Error, etc.). Add
new URLs to the bottom of the Input tab, or clear the Status column on rows you want
re-scraped.

### A specific row keeps going to Error

Read column E in that row. The error message is the truth. If it says something about
"Rate limited", the LinkedIn account is being temporarily throttled — stop the worker
for a few hours, then start it again.

### Worker process is gone but Task Scheduler says "Ready"

Restart your computer. Task Scheduler will start it again on next login (since you
configured "At log on" in Step 5.3).

### My team is on Gmail / Google Workspace, not Outlook

There's a second backend that uses Google Sheets instead of Excel + OneDrive. See
[`README.md`](README.md) for the `--spreadsheet-id` flow; the rest of the setup is
identical.

### Anything else

Send the engineering team:

1. The exact contents of column E for the failing row, OR
2. The last 50 lines of `C:\Users\<you>\linkedin-worker.log`.

---

## Privacy & safety notes

- The worker uses *your* LinkedIn account, logged in on *your* desktop, scraping data
  *you* already have public access to (profile data visible from your existing
  connections).
- The worker never sends data to any third party — it goes only to your OneDrive
  folder (which you own) and stays in your Microsoft 365 tenant.
- Do not raise the cadence below 15 minutes. Mass-scraping is what gets accounts
  suspended; one-every-15-min is well below LinkedIn's usual thresholds.
- Treat the LinkedIn session at `C:\Users\<you>\.linkedin-mcp\` like a password: it
  represents your logged-in account. Don't copy it to other machines, don't email it,
  don't put it in OneDrive.
