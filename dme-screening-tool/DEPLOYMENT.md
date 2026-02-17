# DME Screening Tool — Deployment & Usage Guide

## Overview

Automated Google Sheets prospecting system for identifying DME (Durable Medical Equipment) business acquisition targets in the Greater Denver metro area. Designed for succession-planning outreach to owner-operated DME companies.

---

## Quick Start

### Step 1: Create the Google Sheet

1. Go to [sheets.google.com](https://sheets.google.com) and create a new blank spreadsheet
2. Name it: **DME Acquisition Screening Tool**

### Step 2: Open Apps Script

1. In the spreadsheet menu: **Extensions → Apps Script**
2. This opens the script editor in a new tab

### Step 3: Add the Script Files

Delete the default `Code.gs` content and create the following files (use the `+` button next to "Files" in the Apps Script editor):

| File Name | Source File |
|---|---|
| `Code.gs` | `Code.gs` |
| `MasterSheet.gs` | `MasterSheet.gs` |
| `Formulas.gs` | `Formulas.gs` |
| `FilteredTabs.gs` | `FilteredTabs.gs` |
| `MarketIntelligence.gs` | `MarketIntelligence.gs` |
| `Automation.gs` | `Automation.gs` |
| `SampleData.gs` | `SampleData.gs` |

Copy the contents of each `.gs` file from this repository into the corresponding Apps Script file.

### Step 4: Run Setup

1. In the Apps Script editor, select `setupEntireSheet` from the function dropdown
2. Click **Run**
3. When prompted, click **Review Permissions** → select your Google account → **Allow**
4. Wait for the setup to complete (you'll see a confirmation alert in the spreadsheet)

### Step 5: Load Sample Data (Optional)

1. Return to the spreadsheet
2. Menu: **DME Screening Tool → Run Full Setup** (if menu doesn't appear, reload the page)
3. Back in Apps Script, run `insertSampleData()` to populate 5 example Denver DME targets

---

## Sheet Structure

### Tab 1: Master DME Target List
The primary data entry sheet with 39 columns covering:
- **Contact info** (A–L): Company, owner, phone, email, address
- **Business profile** (M–S): DME category, model, revenue, certifications
- **Retirement signals** (T–V): Indicators, readiness, competitive advantage
- **Workflow** (W–AD): Lead status, priority, dates, follow-up strategy
- **Auto-calculated** (AE–AH): Category flags, acquisition score, days since contact, alerts
- **Bonus intelligence** (AI–AM): Competitor proximity, Medicare supplier #, BBB, reviews, LinkedIn

### Tab 2: High Priority Targets
Auto-filtered view showing only records where:
- Priority = **High** AND Acquisition Readiness = **Hot** or **Warm**
- Sorted by retirement indicator count (descending), then years in business (descending)

### Tab 3: Outreach Queue
Auto-filtered view showing only records where:
- Lead Status = **Ready to Outreach**
- Sorted by priority level
- Shows essential outreach fields only

### Tab 4: Market Intelligence
Analytics dashboard with live formulas covering:
- Pipeline overview (total companies, averages)
- Breakdown by DME category, city, owner age, readiness, lead status, priority, business model, revenue

### Tab 5: Deal Pipeline
Auto-filtered view showing only records where:
- Lead Status = **In Discussion** or **Initial Contact Made**
- Sorted by acquisition score (descending)

---

## Automation Features

### Auto-Triggered on Edit
| Trigger | Behavior |
|---|---|
| Enter Company Name | Auto-populates Date Added |
| Change Owner Age / Retirement Indicators / Readiness | Auto-recalculates Priority Level |
| Set Follow-Up Strategy | Auto-suggests Next Action Date (if empty) |
| Edit Contact Notes | Updates Last Contact Date to today |
| Fill DME Category + Business Model + Revenue | Auto-advances status from "New Prospect" to "Researched" |

### Auto-Priority Logic
| Priority | Criteria |
|---|---|
| **High** | Owner 65+ OR 3+ retirement indicators OR "Hot" readiness |
| **Medium** | Owner 60-65 OR 1-2 retirement indicators OR "Warm" readiness |
| **Low** | Owner under 60 AND no retirement indicators |

### Acquisition Score (0–100)
Composite score based on:
- Owner age (0–30 pts)
- Years in business (0–20 pts)
- Revenue range (0–15 pts)
- Retirement indicators (0–20 pts, 5 per indicator)
- Acquisition readiness (0–15 pts)

### Auto-Category Flags
| Flag | Criteria |
|---|---|
| **Strong Succession Candidate** | Years in business >20 AND owner age 60+ |
| **Complex Transition** | Multiple locations AND owner age 65+ |
| **Urgent Timeline** | Single location AND owner age 70+ |

### Alert Flags
| Alert | Criteria |
|---|---|
| HIGH-VALUE NO CONTACT | Owner 70+ AND 20+ years AND no contact in 60 days |
| DEAL STALE | Status "In Discussion" or "Initial Contact Made" AND no contact in 14 days |
| OVERDUE ACTION | Next Action Date is in the past |

### Daily Routine (9 AM Mountain Time)
- Runs alert check and logs results
- Sends email reminders for rows where Next Action Date = today

---

## Data Validation Rules

| Field | Validation |
|---|---|
| Phone numbers | Must match `XXX-XXX-XXXX` format |
| Email | Must be valid email format |
| Years in Business | Must be number > 0 |
| Num Employees | Must be number ≥ 0 |
| Num Locations | Must be number ≥ 1 |
| Online Rep | Number between 0–5 |
| All dropdowns | Restricted to defined option lists |
| City | Dropdown with 25 Denver metro cities (allows custom entry) |

---

## Conditional Formatting

| Condition | Format |
|---|---|
| Acquisition Readiness = "Hot" | Red row highlight |
| Acquisition Readiness = "Warm" | Orange row highlight |
| Acquisition Readiness = "Cold" | Blue row highlight |
| Owner Age = 70+ | Bold red text |
| Years in Business ≥ 25 | Green cell highlight |
| Priority = High | Bold, red background |
| Priority = Medium | Orange background |
| Alert Flags not empty | Red background, bold |
| Auto-Category contains "Urgent" | Orange background |
| Acquisition Score ≥ 75 | Green background |
| Acquisition Score 50–74 | Yellow background |

---

## Data Population Strategies for DME Industry

### Primary Research Sources

1. **Medicare DMEPOS Supplier Directory**
   - CMS publishes the list of all Medicare-enrolled DME suppliers
   - Search: cms.gov → Medicare → DMEPOS supplier data
   - Filter by state (CO) and ZIP codes in the Denver metro

2. **Colorado DORA Business Licensing**
   - Colorado Department of Regulatory Agencies business lookup
   - Search for DME-related licenses in target ZIP codes

3. **Colorado Secretary of State**
   - Business entity search at sos.state.co.us
   - Look up incorporation dates to estimate years in business
   - Registered agent names often reveal owners

4. **Accreditation Body Directories**
   - **ACHC** (Accreditation Commission for Health Care): achc.org/find-a-provider
   - **CHAP** (Community Health Accreditation Partner): chapinc.org
   - **Joint Commission**: qualitycheck.org
   - Filter by DME/HME in Colorado

5. **Industry Associations**
   - AAHomecare (American Association for Homecare) member directory
   - Colorado Association of Medical Equipment Services (AMES)
   - National supplier directories

6. **Google Maps / Google Business Profiles**
   - Search: "DME supplier Denver CO", "medical equipment Denver", "oxygen supply Denver"
   - Collect: address, phone, website, Google review rating, years listed

7. **LinkedIn**
   - Search for DME company owners in Denver metro
   - Look for tenure (years at company), age signals, succession keywords
   - Note whether owner has an active profile (tech-savviness signal)

8. **BBB (Better Business Bureau)**
   - bbb.org search for medical equipment in Denver area
   - Collect: BBB rating, years in business, complaint history

### Owner Age Estimation Techniques

- **LinkedIn**: graduation dates, work history timeline
- **Colorado voter registration** (public record): includes date of birth
- **Secretary of State filings**: incorporation date + assumed ~30 yrs old at founding
- **Professional licenses**: DORA licensing records may include DOB
- **Social media**: Facebook often reveals age-related information
- **High school / college alumni directories**: graduation year → estimated birth year

### Retirement Signal Detection

- Job postings for "General Manager" or "Operations Director" (succession hire)
- Business listed for sale on BizBuySell, BusinessBroker.net, LoopNet
- Reduced Google Business hours
- Industry conference chatter / trade publication mentions
- Obituaries or health notices for owners (signals urgency)
- Website going stale (no updates, outdated copyright year)

---

## Menu Reference

Access via **DME Screening Tool** menu in the spreadsheet:

| Menu Item | Description |
|---|---|
| Run Full Setup | Complete sheet rebuild (headers, validation, formatting, formulas, triggers) |
| Refresh High Priority Tab | Re-filter and sort the High Priority Targets tab |
| Refresh Outreach Queue | Re-filter and sort the Outreach Queue tab |
| Refresh Deal Pipeline | Re-filter and sort the Deal Pipeline tab |
| Refresh Market Intelligence | Rebuild the Market Intelligence dashboard |
| Refresh All Tabs | Refresh all filtered tabs and dashboard |
| Run Daily Alerts Check | Manually run alert detection and log results |
| Send Reminder Emails | Manually send email reminders for today's action items |
| Recalculate Scores | Recalculate all priority levels from current data |
