# 🚀 CFI Hiring Tracker Automation System

## Overview

The CFI Hiring Tracker is a lightweight hiring operations automation system built using Google Sheets, Google Forms, and Google Apps Script.

The system automates:
- Candidate intake
- Candidate tracking
- Status based workflows
- Automated email communication
- Hiring pipeline monitoring
- Dashboard analytics
- Operational alerts

The goal was to create a simple, scalable, and non technical workflow for fast moving startup teams without relying on a heavy ATS platform.

---

# ✨ Features

## 📋 Google Form Based Applications
Candidates apply through a Google Form that captures:
- Full Name
- Email Address
- Phone Number
- Role Applied For
- Resume / Portfolio Link
- Motivation Response

All submissions are automatically synced to the master tracker sheet.

---

## 📊 Candidate Pipeline Management

Supports the following hiring stages:
- Applied
- Shortlisted
- Interview Scheduled
- Offer Made
- Rejected

Each status is managed through dropdown based workflows.

---

## 📧 Automated Email Communication

Whenever a candidate's status changes:
- Relevant emails are automatically sent
- Communication stays standardized
- Manual outreach effort is reduced

Supported email automations:
- Application acknowledgement
- Shortlist notification
- Interview invitation
- Rejection update
- Offer communication

---

## 🧩 Editable Email Templates

A dedicated `Email Templates` sheet allows:
- Editing templates directly from Sheets
- Non technical workflow management
- Easy communication customization

No code changes required.

---

## ⚠️ Stale Candidate Alerts

If a candidate remains in the `Shortlisted` stage for more than 5 days:
- The system automatically notifies the hiring team
- Helps avoid pipeline delays
- Prevents candidate drop off

---

## 🗂️ Automatic Candidate Archiving

Rejected candidates are:
- Automatically moved to an `Archive` sheet
- Removed from the active pipeline
- Preserved for historical records

---

## 📈 Live Dashboard

The dashboard provides:
- Total candidate count
- Pipeline breakdown
- Recent applicants
- Hiring stage analytics
- Visual charts

---

# 🛠️ Tech Stack

- Google Sheets
- Google Forms
- Google Apps Script
- Gmail Automation
- Google Workspace APIs

---

# 📂 Project Structure

```plaintext
CFI-Hiring-Tracker/
│
├── Code.gs
├── appsscript.json
├── README.md
