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

## Screenshots

![Custom menu in the event workbook](docs/event-tools-menu.png)

| Find vendors | Review changes before they reach the database |
|---|---|
| <img src="docs/vendor-finder.png" width="300" alt="Vendor Finder sidebar with filters for type, country and city"> | <img src="docs/vendor-review.png" width="300" alt="Vendor Review sidebar comparing master and submitted data field by field"> |

*Vendor names and contact details are replaced with sample data.*

## How it works

The system connects three Google Sheets: an **event workbook** where teams do the daily work, an **evaluation sheet** for scoring, and a central **vendor database**.

```mermaid
flowchart TD
    A[Create event] --> B[Find vendors]
    B --> C[Send quote requests]
    C --> D[Vendor fills in form]
    C --> E[Track email replies]
    D --> F[Evaluate vendors]
    E --> F
    F --> G[Choose vendor]
    G --> I[Review vendor changes]
    I --> H[(Vendor database)]
    H --> B
```

1. **Create event.** One dialog creates the event sheet, a Drive folder, a quote request form and copies of the email templates.
2. **Find vendors.** A sidebar searches the database by name, type, country and city. Vendors selected most often in the past appear first, and one click fills in their details.
3. **Send emails.** Messages are built from Google Docs templates and sent through Gmail. Follow-ups stay in the same thread.
4. **Collect quotes.** Form answers go straight to the right event and category. A returning vendor's row is updated, not duplicated.
5. **Track replies.** New replies are found in Gmail and linked next to the vendor, on demand or on an hourly trigger during work hours.
6. **Evaluate.** Shortlisted videography vendors each get a scoring tab, pre-filled with their past prices. The average of the two teams' scores returns to the event sheet.
7. **Review and update the database.** After the event, vendor changes go into a queue. A review sidebar looks for an existing record by vendor ID, website and email, flags similar names, and shows the differences field by field. A person decides what to keep. Prices are added or updated separately.

## Database design

```mermaid
erDiagram
    Master_Vendors ||--o{ Vendor_Categories : "offers"
    Master_Vendors ||--o{ Vendor_Event : "considered for"
    Master_Vendors ||--o{ Vendor_Pricing : "quoted"
    Events ||--o{ Vendor_Event : "includes"
    Events ||--o{ Vendor_Pricing : "source of"

    Master_Vendors {
        ID vendor_id PK
        Text vendor_name
        Text email
        Text website
        Text contact_person
        Text portfolio
    }
    Events {
        ID event_id PK
        ID spreadsheet_id
        ID sheet_id
        Text event_name
        Date event_dates
        Text country
        Text city
    }
    Vendor_Categories {
        ID vendor_id FK
        Text vendor_category
    }
    Vendor_Event {
        ID event_id FK
        ID vendor_id FK
        Text vendor_category
        Text vendor_name_used
        Text decision
        Number rating
        Text quotation_notes
        Text equipment_list
    }
    Vendor_Pricing {
        ID vendor_id FK
        ID source_event_id FK
        Text country
        Text city
        Text vendor_category
        Text quote_item
        Number price_usd
    }
```

Each vendor has one master record. Categories, event history and prices are stored separately and linked by `vendor_id`, so a vendor can work on many events without being entered twice.

Rules that keep the data clean:

- One master record per vendor
- One row per event, vendor and category in `Vendor_Event`
- One price per vendor, country, city, category and quote item, updated when a newer quote arrives

## Design decisions

- **The name used at each event is kept.** `vendor_name_used` records what a vendor was called at the time, even if the master name is later corrected.
- **Columns are found by header name, not position.** Users can move columns in the vendor sections without breaking most features.
- **Form submissions use a lock.** Two vendors submitting at the same moment cannot overwrite each other.
- **Names are normalized before matching.** "ABC Studio" and "abc studio " are treated as the same vendor.
- **A person approves vendor changes.** Automatic matching finds likely duplicates, but one typo in a form should not overwrite a good record.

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

The review sidebar runs in the vendor database's own script, which is not part of this repository.

## Documentation

I also wrote the team's guides: a user guide for project managers, a database guide for the data team, how-to pages for common maintenance tasks, and a troubleshooting section. They are internal, so they are not linked here.

## Setup

The code depends on private template sheets, documents and a vendor database, so it will not run as is. It is shared mainly to show the design. To adapt it:

1. Create a Google Sheet with the tabs named in `Config_example.js`, and open **Extensions > Apps Script**.
2. Add the project files. Rename `Config_example.js` to `Config.js` and fill in your own IDs. Do not keep both files in the project, because they declare the same constants.
3. Set `EMAIL.VENDOR` to an address you can send from in Gmail.
4. Add a form submit trigger for `onFormSubmit`.
5. Optional: run `createHourlyEmailCheckTrigger` once to check replies every hour.

## Limitations

- Scoring and price history currently support videography vendors only.
- Follow-up emails must come from the person who started the Gmail thread, so each vendor is assigned to one event manager.
- Event IDs are added by hand when an event is registered in the database.
- Replies are matched by the sender's address, so a reply from a different address is missed.
- Cells are read one at a time in several places. Batch reads would make large events faster.

## Author

Theo Vo · [LinkedIn](https://www.linkedin.com/in/theovo45) · [GitHub](https://github.com/VoFedya)
