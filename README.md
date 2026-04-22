# Fourzero Digital — Agency Command Centre

**Local agency management system. Runs on Mac, Windows, or Linux. Works across all devices on your WiFi.**

---

## 🍎 Mac Quick Start

1. Install Python 3 from https://www.python.org/downloads/ (or `brew install python`)
2. Extract this folder to `~/Documents/fourzero-system/`
3. **First run:** right-click `START.command` → **Open** → click **Open** in the warning dialog
4. From then on, double-click `START.command`
5. Browser opens at `http://localhost:5000`

## 🪟 Windows Quick Start

1. Install Python from https://www.python.org/downloads/ (tick "Add Python to PATH")
2. Double-click `START.bat`

## 🐧 Linux Quick Start

```bash
pip3 install flask openpyxl
python3 server.py
```

Access from other devices: find your computer's IP (`ipconfig getifaddr en0` on Mac, `ipconfig` on Windows), then on any device on the same WiFi, open `http://YOUR-IP:5000`.

---

## ✨ What's New in v5

### 1. Pipeline Board horizontal scroll — fixed
Proper scroll container with a visible styled scrollbar. All 10 stages scroll smoothly left↔right.

### 2. Email drafting with preview modal
Click **✉ Draft Email** on any lead and a preview modal opens:
- **To / Subject / Body** fully editable, pre-filled with stage-matched template (Email A for Cold, B for Emailed, C for FU1, etc.)
- Doctor name, practice, suburb, specialty auto-inserted
- **📋 Copy** button copies the full email for pasting into Gmail web
- **✉ Open in Email App** fires proper `mailto:` without leaving Claude
- Auto-advances stage (Cold → Emailed → FU1 → FU2 → Break-up) after sending

### 3. Client Fulfillment Hub

When a lead hits **Closed-Won**, click them on the Clients page to open the full fulfillment control centre:

**Header stats:** Progress % · Overdue · Due This Week · Contract Value

**4 tabs:**
- **📋 Tasks** — coloured priority pills, category tags, due-date indicators, check-off circles, grouped by contract month (click month tabs to navigate)
- **📦 Package** — pick Essential / Professional / Authority, set contract start and length (3/6/12 months), click Apply — all monthly tasks auto-generated
- **⚡ Activity** — every touch logged
- **👤 Details** — edit lead, email, WhatsApp

**Pre-built package templates from your 4-Week Playbook:**

| Tier | Fee | Monthly Tasks |
|------|-----|---------------|
| **Essential** | R4,950 | 6 tasks: GBP optimisation, 4 GBP posts, directory sync, review requests, Q&A, monthly report |
| **Professional** | R7,950 | 10 tasks: Essential + 2 blogs, 8 social posts, website updates, strategy call |
| **Authority** | R12,950 | 14 tasks: Professional + 4 blogs, 12 social posts, 2 videos, paid ads, referral programme, weekly stand-ups |

**Add your own tasks:** Full editor — title, description, auto-suggested category, priority, due date, contract month, status.

**Swap packages anytime** — existing auto-tasks replaced, custom tasks preserved.

**Progress on every client card:** coloured progress bar + "⚠ 3 overdue" or "✓ On track".

---

## 📅 Google Calendar Sync (Playbook)

1. Calendar page → set Day-1 start date
2. Click **⬇ Download .ics**
3. Go to https://calendar.google.com/calendar/u/0/r/settings/export
4. Import → select the .ics → pick your calendar

All 28 playbook days appear in Google Calendar.

---

## 📥 Import Existing Leads

1. **⬆ Import** → **Download Excel template**
2. Fill in, drag-drop back
3. Column headers auto-map: Name/Dr Name/Doctor, Specialty, Hospital, Suburb, Phone/Mobile, Email, Website, Instagram, Reviews, Stage, Tier/Package, Priority, Notes

---

## 🔒 Data Stays Local

Everything in `fourzero.db` (SQLite). No cloud, no subscriptions.

- **Backup:** ⬇ Export top bar (weekly recommended)
- **Move to new computer:** copy the whole folder including `fourzero.db`
- **Upgrade to new version:** drop old `fourzero.db` into new folder — data preserved

---

Built for Mfundo · Fourzero Digital · 4-Week Scale Playbook
