# MediaMice Vendor Management

A vendor sourcing tool built inside Google Sheets with Apps Script. It covers the full process of hiring external video, photo, print and livestream crews for events: creating the event, finding vendors, requesting quotes, tracking replies, scoring candidates and saving the results for next time.

I designed and built it on my own as a Data & Operations Intern at MediaMice (Da Nang, Vietnam, June to September 2026).

> This is a public copy. Company data, document IDs and email addresses have been removed.

## The problem

Vendor records from five years of events were spread across 90+ spreadsheets. To book a crew, project managers searched old files, copied contact details by hand, wrote each email separately and checked the inbox for replies.

## The result

- Time per vendor fell from about **10 minutes to 2**
- **1,500+ vendors** in one database, with 200+ duplicates removed
- Used by two teams, project management and video production, as their main vendor tool

## How it works

```mermaid
flowchart TD
    A[Create event] --> B[Find vendors]
    B --> C[Send quote requests]
    C --> D[Vendor fills in form]
    C --> E[Track email replies]
    D --> F[Evaluate vendors]
    E --> F
    F --> G[Save scores and prices]
    G --> H[(Vendor database)]
    H --> B
```

1. **Create event.** One dialog creates the event sheet, a Drive folder, a quote request form and copies of the email templates.
2. **Find vendors.** A sidebar searches the database by name, type, country and city. Vendors selected most often in the past appear first, and one click fills in their details.
3. **Send emails.** Messages are built from Google Docs templates and sent through Gmail. Follow-ups stay in the same thread.
4. **Collect quotes.** Form answers go straight to the right event and category. A returning vendor's row is updated, not duplicated.
5. **Track replies.** New replies are found in Gmail and linked next to the vendor, on demand or on an hourly trigger during work hours.
6. **Evaluate.** Shortlisted videography vendors each get a scoring tab, pre-filled with their past prices. The average of the two teams' scores returns to the event sheet.
7. **Update the database.** Events, vendor changes and prices are sent to the central database. Vendor changes enter a review queue first.

## Design decisions

- **Vendor details are separate from event history.** Vendors, events and pricing sit in linked tables, so one vendor can have many events and prices without repeated records.
- **Columns are found by header name, not position.** Users can move columns in the vendor sections without breaking most features.
- **Form submissions use a lock.** Two vendors submitting at the same moment cannot overwrite each other.
- **Names are normalized before matching.** "ABC Studio" and "abc studio " are treated as the same vendor.
- **Vendor changes wait for review.** They are marked "Pending" so that one typo does not reach the shared database.

## Tech stack

Google Apps Script (JavaScript, V8), HTML and CSS, Google Sheets, Forms, Docs, Drive and Gmail.

## Project structure

| Path | What it does |
|---|---|
| `Menu.js` | Custom menus and autofill when a vendor name is typed |
| `Events/` | Event creation, Drive folders, forms, form submissions |
| `Vendors/` | Vendor search, matching and autofill |
| `Blocks/` | Vendor category sections on the event sheet |
| `Emails/` | Templates, sending and reply tracking |
| `Evaluation/` | Scoring sheets, scores and pricing |
| `Mdm/` | Sync with the central vendor database |
| `*.html` | Sidebar and dialogs |
| `Config_example.js` | Settings template with placeholder IDs |

## Setup

The code depends on private template sheets, documents and a vendor database, so it will not run as is. It is shared mainly to show the design. To adapt it:

1. Create a Google Sheet with the tabs named in `Config_example.js`, and open **Extensions > Apps Script**.
2. Add the project files. Rename `Config_example.js` to `Config.js` and fill in your own IDs. Do not keep both files in the project, because they declare the same constants.
3. Set `EMAIL.VENDOR` to an address you can send from in Gmail.
4. Add a form submit trigger for `onFormSubmit`.
5. Optional: run `createHourlyEmailCheckTrigger` once to check replies every hour.

## Limitations

- Scoring and price history currently support videography vendors only.
- Replies are matched by the sender's address, so a reply from a different address is missed.
- Cells are read one at a time in several places. Batch reads would make large events faster.

## Author

Theo Vo · [LinkedIn](https://www.linkedin.com/in/theovo45) · [GitHub](https://github.com/VoFedya)
