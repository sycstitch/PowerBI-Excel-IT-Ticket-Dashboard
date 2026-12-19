# IT Ticket Tracker and Power BI Dashboard

A CRM-style IT ticket tracker built in Excel, with a Power BI dashboard on top of it. I built it to practice the full BI pipeline end to end: structured data entry, ETL in Power Query, a star-style data model, DAX measures, and a dashboard that refreshes when new rows are added.

> **All data in this repository is fictional sample data to mimic what I built at work.** Names, tickets, sites, and timestamps are made up. Nothing here comes from an employer or any real system.

### Dashboard Before Refresh

![Dashboard Before Refresh](screenshots/ITTicketDashboard1.png)

### Dashboard After Refresh
![Dashboard After Refresh](screenshots/ITTicketDashboard2.png)

The dashboard answers the questions a support manager would ask:

| Question | Visual |
|---|---|
| How much work is there, and how fast is it getting done? | KPI cards: total tickets, open tickets, average hours to resolve, SLA met % |
| Where is the pain? | Tickets by category |
| Who is affected? | Tickets by site (total vs. open) |
| Are we keeping up? | Opened vs. resolved per week |
| Are we hitting targets? | SLA met % by priority |
| What is the backlog doing? | Tickets by status |
| Where does my time go? | Hours logged by activity type |
| Can I slice it? | Slicers for site, category, and priority |

## What's in the repo

```
.
├── IT Ticket Tracker.xlsx      # source workbook (sample data)
├── IT Ticket Dashboard.pbix    # Power BI report
├── screenshots/                # dashboard images
└── README.md
```

## The Excel workbook

| Sheet | Purpose |
|---|---|
| **Guide** | How to use the workbook and a color legend |
| **Dashboard** | Excel-native version of the dashboard (formula-driven charts) |
| **Tickets** | Main log: one row per ticket |
| **Daily Log** | Time log: one row per chunk of work, optionally tied to a ticket |
| **Requesters** | CRM-style contact list with department, site, and notes |
| **Lists** | Dropdown values and SLA targets |

Highlights:

- Dropdown validation on category, priority, channel, status, and requester
- Department and site fill in automatically from the Requesters sheet
- Hours to resolve, SLA met, ticket age, and week start are calculated columns
- Conditional formatting for priority, status, and SLA misses
- Requester sheet counts each person's tickets and last ticket date

### SLA targets

These are placeholder targets I chose for the sample data. They are editable on the `Lists` sheet.

| Priority | Target (hours) |
|---|---|
| P1 - Critical | 4 |
| P2 - High | 8 |
| P3 - Medium | 24 |
| P4 - Low | 72 |

Hours to resolve is measured in calendar hours, not business hours.

## The Power BI report

### Pipeline

1. **Source:** Excel workbook (Tickets, Requesters, Daily Log)
2. **Power Query:** removed the blank pre-formatted rows (filter nulls on ID columns) and set column types (dates, decimals, whole numbers)
3. **Model:** relationships plus a calendar table
4. **DAX:** measures for the KPIs and the weekly trend
5. **Report:** one page with KPI cards, charts, and slicers

### Data model

```
Requesters (1) ──────< Tickets (many) >────── (1) Calendar   [active: Opened Date]
                          │  ^                      ^
                          │  └──────────────────────┘        [inactive: Resolved Date]
                          │
                  Tickets (1) ──────< Daily Log (many)
```

- `Requesters[Name]` to `Tickets[Requester]`, one to many
- `Tickets[Ticket ID]` to `Daily Log[Ticket ID]`, one to many
- `Calendar[Date]` to `Tickets[Opened Date]`, one to many, **active**
- `Calendar[Date]` to `Tickets[Resolved Date]`, one to many, **inactive** (activated inside a measure)

Each ticket has two dates, but only one relationship between two tables can be active. The opened date is the default, and the resolved date is switched on in the `Tickets Resolved` measure with `USERELATIONSHIP`. This is the standard role-playing date table pattern.

### DAX

Date helpers:

```dax
Opened Date =
DATE(YEAR(Tickets[Opened]), MONTH(Tickets[Opened]), DAY(Tickets[Opened]))

Resolved Date =
IF(
    ISBLANK(Tickets[Resolved]),
    BLANK(),
    DATE(YEAR(Tickets[Resolved]), MONTH(Tickets[Resolved]), DAY(Tickets[Resolved]))
)

Calendar =
CALENDAR(DATE(YEAR(MIN(Tickets[Opened])), 1, 1), DATE(YEAR(TODAY()), 12, 31))

Calendar Week = Calendar[Date] - WEEKDAY(Calendar[Date], 2) + 1
```

Measures:

```dax
Total Tickets = COUNTROWS(Tickets)

Open Tickets =
CALCULATE([Total Tickets], Tickets[Status] <> "Resolved")

Avg Hrs to Resolve = AVERAGE(Tickets[Hrs to Resolve])

SLA Met % =
DIVIDE(
    CALCULATE([Total Tickets], Tickets[SLA Met?] = "Yes"),
    CALCULATE([Total Tickets], Tickets[SLA Met?] <> "")
)

Tickets Resolved =
CALCULATE(
    [Total Tickets],
    USERELATIONSHIP(Calendar[Date], Tickets[Resolved Date]),
    NOT ISBLANK(Tickets[Resolved Date])
)

Hours Logged = SUM('Daily Log'[Minutes]) / 60
```

## Running it yourself

1. Download both files.
2. Open `IT Ticket Dashboard.pbix` in Power BI Desktop.
3. The report points to a data source path that will not exist on your machine. Go to **Transform data → Data source settings → Change source**, and point it at your local copy of `IT Ticket Tracker.xlsx`.
4. Click **Refresh**.

To use your own data, replace the sample rows on the `Tickets`, `Requesters`, and `Daily Log` sheets and keep the column names the same. Refreshing the report will pick up the new rows, and the charts, slicers, and calendar table update automatically.

## Skills this project demonstrates

- Excel data entry design: validation, lookups, calculated columns, conditional formatting
- Power Query: cleaning, filtering, and typing data
- Dimensional modeling: relationships, cardinality, and an inactive relationship used through DAX
- DAX: `CALCULATE`, `USERELATIONSHIP`, `DIVIDE`, and `ISBLANK`, plus calculated columns and tables
- Dashboard design: KPI cards, slicers, cross-filtering, and layout
- Verifying results: checked the Power BI numbers against the Excel formulas, and tested that a refresh with additional rows flows through the whole report

## Limitations

- All data is synthetic, so the trends and SLA numbers carry no real-world meaning.
- Hours to resolve uses calendar hours rather than business hours.
- The report has one page and no row-level security, since there is no sensitive data.
- In a real deployment with healthcare data, ticket summaries should be written to avoid PHI and the dataset should be governed by the organization's data policies.

## Tools

Excel, Power Query, Power BI Desktop, DAX
