# SmartLead — Google Sheets Lead Management Automation

A Google Apps Script-based lead management system that cleans client data, detects duplicate records, calculates lead scores, prioritizes prospects, and generates an automated dashboard.

## Features

- Automatic lead data cleaning
- Email normalization
- Duplicate detection using email and phone
- Budget-based lead scoring
- HIGH / MEDIUM / LOW lead prioritization
- Colour-coded spreadsheet formatting
- Custom Google Sheets menu
- New lead entry with validation
- Automated dashboard generation
- Lead distribution pie chart

## Technology Stack

- Google Sheets
- Google Apps Script
- JavaScript

## Lead Scoring

| Budget (USD) | Score | Priority |
|---|---:|---|
| $5,000+ | 100 | HIGH |
| $2,500–$4,999 | 80 | HIGH |
| $1,000–$2,499 | 60 | HIGH |
| $500–$999 | 40 | MEDIUM |
| Below $500 | 20 | LOW |

## Installation

1. Create a Google Spreadsheet.
2. Add the following columns:

   Name, Email, Phone, Company, Budget

3. Open Extensions → Apps Script.
4. Paste the complete Code.gs source code.
5. Save the project.
6. Refresh the spreadsheet.
7. Use the SmartLead menu to run the automation.

## Demo Results

Sample dataset:
- Original records: 7
- Unique leads: 6
- Duplicate records removed: 1
- High-priority leads: 3
- Medium-priority leads: 2
- Low-priority leads: 1
- Total pipeline budget: $10,300

## Screenshots

### Cleaned Lead Data
![Cleaned Leads](Cleaned%20Leads.png)

### Automated Dashboard
![Dashboard](Dashboard.png)

### New Lead Entry
![Lead Entry](Lead%20Entry.png)

## Project Purpose

This project demonstrates practical spreadsheet automation, data cleaning, duplicate detection, lead scoring and dashboard generation.

## Author

Yugendra

**Project status:** Working portfolio demonstration. Results should be validated in the deployed spreadsheet before production use.
