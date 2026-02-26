# LinkedIn Profile Scraper — Setup Guide

These instructions will walk you through setting up and running this tool on your laptop using Claude Code. No prior coding experience needed.

---

## What this tool does

1. Opens Chrome and asks you to log in to LinkedIn and Claude
2. Visits each LinkedIn profile URL in your spreadsheet
3. Takes a screenshot and asks Claude to extract key information
4. Saves the results to a new Excel file
5. Opens a review app in your browser so you can check and correct any fields before finalising

---

## Prerequisites

Before you start, you'll need the following installed on your laptop. If you're not sure whether you have them, follow the links:

- **Claude Code** — [claude.ai/claude-code](https://claude.ai/claude-code) (the AI assistant you'll use to run the setup)
- **Python 3** — [python.org/downloads](https://www.python.org/downloads) (choose the latest version)
- **Git** — [git-scm.com/downloads](https://git-scm.com/downloads)
- A **LinkedIn account** and a **Claude account** (you'll log in manually during the scrape)

---

## Step 1 — Open Claude Code

Open your terminal and launch Claude Code by typing:

```
claude
```

> If you haven't used Claude Code before, follow the setup instructions at the link above first.

---

## Step 2 — Download the project

Tell Claude Code:

> "Clone the GitHub repo https://github.com/paulchong/non-linkedin-scraper-cc and open the folder"

Claude Code will run the following for you:

```
git clone https://github.com/paulchong/non-linkedin-scraper-cc.git
cd non-linkedin-scraper-cc
```

---

## Step 3 — Add your spreadsheet

The scraper reads from a file called `profile-list.xlsx` in the project folder.

Your spreadsheet must have:
- **Column A** — First Name
- **Column B** — Last Name
- A column containing the LinkedIn profile URLs (the script is configured to use a specific column — ask Paul which one if unsure)
- Row 1 must be a header row (the data starts from row 2)

Place your `profile-list.xlsx` file inside the `non-linkedin-scraper-cc` folder.

---

## Step 4 — Run the setup

Tell Claude Code:

> "Run the setup script"

Claude Code will run:

```
bash setup.sh
```

This installs all the required dependencies and downloads the Chrome browser used for scraping. It only needs to be done once.

---

## Step 5 — Run the scraper

Tell Claude Code:

> "Run the scraper"

Claude Code will run:

```
bash run.sh
```

A Chrome window will open automatically. You'll need to:

1. **Log in to LinkedIn** — do this in the Chrome window that opens
2. **Log in to Claude** — a second tab will open, log in there too

Once both logins are detected, the scraper will start processing profiles automatically. You'll see progress in the terminal.

---

## Step 6 — Review the results

When all profiles have been processed:

- A new Excel file (`profile-list_enriched_[date].xlsx`) is saved to the project folder
- Your browser will open automatically at `http://localhost:5001` showing the **review app**

In the review app:
- The **left panel** shows a screenshot of the LinkedIn profile
- The **right panel** shows the fields Claude extracted
- Edit any incorrect fields directly in the text boxes
- Click **Next →** to save your changes and move to the next profile
- Click **← Prev** to go back
- On the last profile, click **Done** to save and close the app

Your corrections are saved directly to the Excel file in real time.

---

## Troubleshooting

**The Chrome window closed before I could log in**
Re-run the scraper (`bash run.sh`) and make sure to log in promptly — you have 2 minutes.

**I see an error about `profile-list.xlsx` not found**
Make sure your spreadsheet is in the `non-linkedin-scraper-cc` folder and named exactly `profile-list.xlsx`.

**The review app didn't open**
Navigate to `http://localhost:5001` in your browser manually.

**Something else went wrong**
Paste the error message to Claude Code and ask it to help diagnose the issue.
