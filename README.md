# HR Hub — Hiring Automation System

A Flask web app that automates your hiring process:
- Manage candidates in Google Sheets (your database)
- Send shortlist + interview invite emails via Gmail
- Send offer letters with PDF attachment via Gmail
- View CVs in-app, edit email templates, track sent status

---

## Files in This Repo

```
app.py              ← The entire web app (one file)
requirements.txt    ← Python packages needed
Procfile            ← Tells Railway how to start the app
railway.toml        ← Railway deployment config
.gitignore          ← Keeps secrets out of GitHub
README.md           ← This file
```

---

## STEP 1 — Set Up Google Sheets

### 1A. Create the Spreadsheet

1. Go to [sheets.google.com](https://sheets.google.com)
2. Create a new blank spreadsheet
3. Name it exactly: **`HR_Hub_Candidates`**
4. The app will auto-create both sheets and all columns on first run

### 1B. What the app creates automatically

**Sheet 1 — `Candidates`** (auto-created)

| Column | What goes here |
|--------|---------------|
| Name | Candidate full name |
| Address | Candidate address |
| Email | Candidate email address |
| Contact No. | Phone number |
| Resume PDF URL | Google Drive shareable link to resume |
| Shortlisted | Dropdown: Shortlisted / Not Shortlisted / Pending |
| Interview Date | e.g. 2025-03-15 |
| Interview Time | e.g. 10:00 |
| Interview Type | On-site / Virtual / Telephonic |
| Selected | Dropdown: Selected / Rejected / Pending |
| Offer Letter Filename | Auto-filled when you upload a PDF |
| Offer Letter Data | Auto-filled (base64 of the PDF) |
| Email Sent (Shortlist) | Auto-updated: Yes / No |
| Email Sent (Selected) | Auto-updated: Yes / No |

**Sheet 2 — `Settings`** (auto-created)

| Key | Value |
|-----|-------|
| hr_email | your HR Gmail address |
| hr_password | your Gmail App Password |
| hr_name | e.g. HR Team |
| company | e.g. Acme Corp |
| shortlist_template | HTML email template (editable in app) |
| selected_template | HTML email template (editable in app) |

> **You do not need to create these sheets manually.** Just create the spreadsheet with the right name and the app handles the rest on first launch.

---

## STEP 2 — Set Up Google Cloud (Service Account)

This lets the app read/write your Google Sheet.

1. Go to [console.cloud.google.com](https://console.cloud.google.com)
2. Click **Select a project** → **New Project** → name it `HR Hub` → **Create**
3. In the search bar type **Google Sheets API** → Click it → Click **Enable**
4. In the search bar type **Google Drive API** → Click it → Click **Enable**
5. Go to **IAM & Admin** → **Service Accounts** → **+ Create Service Account**
6. Name it `hrhub-service` → Click **Create and Continue** → **Done**
7. Click on the service account you just created
8. Go to **Keys** tab → **Add Key** → **Create new key** → **JSON** → **Create**
9. A JSON file downloads automatically — **keep this file safe, do not share it**
10. Open that JSON file in Notepad/TextEdit — you'll need its contents in Step 4

### Share your Google Sheet with the service account

1. Open your `HR_Hub_Candidates` spreadsheet
2. Click **Share** (top right)
3. Paste the `client_email` value from the downloaded JSON file
   (it looks like: `hrhub-service@your-project.iam.gserviceaccount.com`)
4. Set permission to **Editor**
5. Click **Send**

---

## STEP 3 — Push to GitHub

1. Create a free account at [github.com](https://github.com) if you don't have one
2. Click **+** → **New repository** → name it `hrhub` → **Create repository**
3. On your computer, put all these files in one folder:
   - `app.py`
   - `requirements.txt`
   - `Procfile`
   - `railway.toml`
   - `.gitignore`
   - `README.md`
4. Open Terminal / Command Prompt in that folder and run:

```bash
git init
git add .
git commit -m "Initial commit"
git branch -M main
git remote add origin https://github.com/YOUR_USERNAME/hrhub.git
git push -u origin main
```

Replace `YOUR_USERNAME` with your GitHub username.

---

## STEP 4 — Deploy on Railway (Free Hosting)

1. Go to [railway.app](https://railway.app) → Sign up with GitHub
2. Click **New Project** → **Deploy from GitHub repo**
3. Select your `hrhub` repo → Click **Deploy Now**
4. Wait for the build to finish (1-2 minutes)
5. Go to **Settings** → **Networking** → **Generate Domain**
   — You get a URL like `https://hrhub-production.up.railway.app` 🎉

### Add the secret environment variable

This is the most important step — without it the app cannot access Google Sheets.

1. In Railway, go to your project → Click **Variables** tab
2. Click **+ New Variable**
3. Name: `GOOGLE_CREDENTIALS_JSON`
4. Value: Open the JSON file you downloaded in Step 2 → **select all text → copy → paste here**
5. Click **Add** → Railway will automatically redeploy

---

## STEP 5 — Configure the App

1. Open your Railway URL in the browser
2. Click **⚙️ Settings** in the sidebar
3. Under **Gmail** tab:
   - Enter your HR Gmail address
   - Enter your Gmail App Password (see below)
   - Enter sender name and company name
4. Click **Save Settings**
5. Click **Send Test Email** — if you get an email, everything works!

### How to get a Gmail App Password

1. Go to [myaccount.google.com](https://myaccount.google.com) → **Security**
2. Enable **2-Step Verification** (required)
3. Search **"App passwords"** at the top
4. Select app: **Mail** → Generate
5. Copy the 16-character password → paste it into Settings

---

## STEP 6 — How to Use the App

### Adding Candidates
- Go to **👥 Candidates** → **+ Add Candidate**
- Fill in name, email, contact, resume URL
- Resume URL = Google Drive link (make sure it's set to "Anyone with link can view")

### Shortlisting & Sending Interview Emails
1. Set candidate **Shortlisted = Shortlisted**
2. Add **Interview Date**, **Interview Time**, **Interview Type**
3. Go to **✅ Shortlisted** tab
4. Click **Send Email** → candidate gets interview invitation with date/time/mode

### Selecting & Sending Offer Letters
1. After interview, set candidate **Selected = Selected**
2. Edit the candidate → upload their **Offer Letter PDF** (drag & drop)
3. Go to **🎉 Selected** tab
4. Click **Send Offer** → candidate gets email with PDF attached

### Viewing a Resume
- In **👥 Candidates** table, click **👁 View CV**
- Opens in a modal viewer inside the app (no new tab)

### Editing Email Templates
- Go to **⚙️ Settings** → **Shortlist Email** or **Offer Email** tab
- Edit the HTML template with the editor
- Click variable chips (`{{name}}`, `{{interview_date}}`, etc.) to insert placeholders
- Live preview updates as you type
- Click **Save Template**

---

## Updating the App Later

Whenever you make changes to `app.py`:

```bash
git add app.py
git commit -m "Update app"
git push
```

Railway auto-deploys every time you push to GitHub.

---

## Troubleshooting

| Problem | Fix |
|---------|-----|
| "GOOGLE_CREDENTIALS_JSON env var not set" | Add the variable in Railway → Variables |
| "SpreadsheetNotFound" | Make sure sheet is named exactly `HR_Hub_Candidates` and shared with service account email |
| Email not sending | Check Gmail App Password is correct; make sure 2FA is enabled |
| CV viewer blank | Make sure Google Drive link sharing is set to "Anyone with link" |
| Offer letter not attaching | File must be PDF, max 5MB |
