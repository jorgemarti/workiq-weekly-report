# Work IQ weekly report

Turns your week in Microsoft 365 into a weekly report and a timesheet split (percentages and, optionally, hours). It asks Microsoft's **Work IQ CLI** (`@microsoft/workiq`, i.e. Microsoft 365 Copilot) what *you* actively did in your emails, Teams chats and channels, meetings and files from Monday to Friday. It keeps only actions backed by a Microsoft 365 source and groups them into workstreams. It then writes:

- a **detailed report**: every action with its date and a link to its source, open follow-ups, and a comparison with your previous week;
- a **timesheet**: one line per workstream with its share of the week and, if you set your daily hours, the hours;
- an **editable CSV** to adjust the split if you disagree with it.

Everything stays on your machine, in this project's `reports/` folder. The tool never sends email, posts messages or submits timesheets: you read the reports and copy what you need into your reporting system.

## Is it for you?

It is useful if you fill in a weekly report or timesheet split and most of your work leaves a trace in Outlook, Teams, OneDrive or SharePoint. It is not a time tracker: the split is an estimate of relative effort, and work done offline or outside Microsoft 365 is invisible to it.

## Prerequisites

- Python 3.12+ (standard library only, nothing to `pip install`).
- Node.js 18+ with `npx` (to run the Work IQ CLI).
- A Microsoft 365 work account with Microsoft 365 Copilot / Work IQ available to you. No app registration or admin action is needed from you. Check that it works for you with the one-minute test below.
- Linux, macOS or WSL. Each run makes 4 Work IQ queries (16 with `--per-day`), which may consume Copilot credits under your organization's billing.

## Setup

```bash
git clone <this repository> && cd workiq-weekly-report

# 1. One-minute access test: accept Microsoft's EULA and ask something simple (opens the browser to sign in the first time)
npx -y @microsoft/workiq@1 accept-eula
npx -y @microsoft/workiq@1 ask -q "List the meetings I attended yesterday"

# 2. Personal settings (optional but recommended)
cp .env.example .env && chmod 600 .env          # set your display name and timezone
cp workstreams.example.txt workstreams.txt      # list your usual workstreams
```

If step 1 prints a warning that your tenant "does not yet have the WorkIQ service configured" and then answers anyway, that is fine: the CLI fell back to a Microsoft Graph proxy endpoint, which is all this tool needs. Do not run the `workiq auth consent` it suggests unless you are a tenant administrator. If step 1 fails with a consent or licensing error, ask your IT team about Work IQ / Microsoft 365 Copilot access.

`.env`, `workstreams.txt` and `reports/` are gitignored because they are personal and contain business data.

### Settings (`.env`)

| Variable | Default | Purpose |
|---|---|---|
| `WORKIQ_REPORT_USER` | "the signed-in user" | Your display name as shown in Microsoft 365, so work is attributed to you |
| `WORKIQ_TIMEZONE` | machine timezone | IANA timezone for week boundaries and dates |
| `WORKIQ_DATA_DIR` | `./reports` | Where reports are written |
| `WORKIQ_CLI` | `npx -y @microsoft/workiq@1` | How to run the CLI; `workiq` if installed globally |
| `WORKIQ_ACCOUNT` | empty | Account email, if the CLI has several cached |
| `WORKIQ_CSV_DELIMITER` | `,` | Use `;` if your Excel uses regional settings with a decimal comma |
| `WORKIQ_HOURS_PER_DAY` | empty | Your daily hours (e.g. `7.5`); when set, the reports show hours per workstream |
| `WORKIQ_WORKDAYS` | `5` | Working days per week used for the hours; override a short week with `--days` |

### Workstreams (`workstreams.txt`)

Each query describes your work in its own words, so a final Work IQ call merges the project labels into workstreams. Listing your usual workstreams (one per line) makes the grouping reuse those names, which keeps weeks comparable and matches the categories of your timesheet. Without the file, the grouping invents names.

## Weekly use

Run it on Monday for the week that just ended (Copilot's index can lag a few hours, so late Friday work may be missing on Friday evening):

```bash
python3 weekly_report.py --week last
```

The reports are written to `reports/weeks/<monday>/`:

| File | Content |
|---|---|
| `timesheet.md` | Allocation table (share, hours, confidence) and a short description per workstream |
| `detailed.md` | Every action per workstream, with date, source link, status, open follow-ups and a comparison with the previous week |
| `allocation.csv` | Suggested percentages and an empty `percent` column for your adjustments |
| `grouping.json` | Which raw project label went into which workstream (editable) |
| `report.json` | The structured data behind the reports |
| `raw.json` | Raw Work IQ answers, to rebuild the reports without new queries |

If you disagree with the split, fill in `percent` in `allocation.csv` (blank keeps the suggestion; Excel and LibreOffice re-saves are fine, including `;` delimiters and values like `40%`). The values must add up to exactly 100. Then re-render the reports, without new queries:

```bash
python3 weekly_report.py --recalc --week last
```

Hours are `WORKIQ_HOURS_PER_DAY` × working days (5 unless `WORKIQ_WORKDAYS` or `--days` says otherwise), split by percentage in quarter hours so they always add up to the week's total. For a week with a day off: `--recalc --week last --days 4`. Because percentages are whole numbers, two workstreams with the same percentage can differ by a quarter hour.

### Options

| Option | Use |
|---|---|
| `--week last` / `--week YYYY-MM-DD` | Target week (any date inside it; a weekend date means the week just ended). Default: current week |
| `--recalc` | Re-render the reports after editing `allocation.csv` or the hours settings (no Work IQ queries) |
| `--days N` | Working days for this week's hours (e.g. `4` for a week with a day off) |
| `--force` | Query Work IQ again for a week that already has reports, keeping your `percent` edits where the workstreams still match |
| `--per-day` | One query per source per day (16 calls instead of 4). Use it for busy weeks that look incomplete, or if a query times out |
| `--fixture reports/weeks/<monday>/raw.json --force` | Rebuild the reports from saved answers and the saved grouping, without calling Work IQ |
| `--regroup` | Ask Work IQ again to merge labels into workstreams (one call), e.g. after editing `workstreams.txt` |
| `--no-group` | Keep each query's raw project labels |
| `--timeout N` | Seconds to wait for each Work IQ answer (default 600) |

To move one action to another workstream, edit `grouping.json` and rebuild with `--fixture ... --force`.

## How evidence is checked

Work IQ returns an AI-written answer plus a separate list of the sources it used, supplied by the service. Each action the model reports is classified as:

- **cited**: its link or its exact source title matches one of those sources;
- **uncited**: it has a Microsoft 365 link (Teams, Outlook, SharePoint, Loop) that is not among the sources. It is kept, counted at 50% weight and marked "Uncited link, check it";
- **dropped**: no Microsoft 365 source, a date outside the week, passive participation (CC only, an invitation, notifications) or a malformed entry. The report shows how many were dropped and why.

The suggested split weighs each action by its kind (implementation > investigation > review > coordination > administration) and by whether you contributed or coordinated, cap each workstream per day so that busy email threads do not dominate, and spread 100% across the workstreams found.

## Limitations

- Work IQ answers are AI-generated. A matching source proves the email or meeting exists, not that the description is right. Read the detailed report before using it.
- Search is not exhaustive. Meetings without a transcript or chat, and work outside Microsoft 365, tend to be under-represented. Add what is missing yourself.
- The source date is when the email or message was sent, not necessarily when you did the work.
- The split and hours are relative effort estimates derived from activity, not measured time.

## Can it email the report?

Not today. The only Work IQ CLI command that works without tenant-level admin consent is the read-only `ask`. The commands that could send mail (`do-action /me/sendMail`) need the direct Work IQ service, which an administrator must consent to. Copilot's chat API also cannot send email by design. The reports are Markdown files you can open, copy or attach yourself.

## Security and privacy

- Only the read-only `workiq ask` command is invoked. The CLI also has write commands (`do-action`, `create`, `update`, `delete`) that this tool never uses; a test enforces it.
- Reports contain business data. They are written with permissions 600 in folders with permissions 700, are gitignored, and nothing is sent anywhere except the Work IQ queries themselves.
- `.env` is read as plain `KEY=VALUE` lines and never executed.
- `@microsoft/workiq@1` pins the CLI's major version; check the release notes before moving to a new major version.

## Troubleshooting

| Symptom | Meaning |
|---|---|
| `WAM Error ... IncorrectConfiguration` followed by "Falling back to Graph proxy" | Harmless: the direct Work IQ service is not configured in your tenant and the fallback is used |
| `No source-backed active work found` | Look at `raw.json`; try `--per-day`, or check `WORKIQ_REPORT_USER` |
| `A report for this week already exists` | Use `--recalc` to apply edits, or `--force` to query Work IQ again |
| `Work IQ CLI timed out` | Use `--per-day` or a larger `--timeout` |
| `allocation.csv workstreams must match the report exactly` | A workstream row was renamed, duplicated or deleted; only edit `percent` |

## Tests

```bash
python3 -m unittest discover -s tests -v
```

The tests use fixtures shaped like real `workiq ask --json` output and need no Microsoft access. To check parsing against a real saved answer: `WORKIQ_SAMPLE=/path/to/output.json python3 -m unittest tests.test_weekly_report.RealSampleTest`.

## References

- [Microsoft Work IQ CLI](https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/cli)
- [Work IQ on GitHub](https://github.com/microsoft/work-iq)

## License

Apache License 2.0, see [LICENSE](LICENSE).
