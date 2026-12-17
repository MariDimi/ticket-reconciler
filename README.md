# ticket-reconciler

Reconciles two Excel files that describe the same entry/exit tickets:

- **File A** – one row per ticket (person, ticket number, type, status)
- **File B** – one row per person, with an entry ticket and an exit ticket

It matches tickets on the ticket number and writes an Excel report with one row per problem
(status different, wrong ticket number, entry/exit mixed up, missing tickets, duplicates, ...),
including the whole original row from both files.

## Install

```bash
pip install -r requirements.txt
```

## Use

```bash
python check_tickets.py --file-a path/to/A.xlsx --file-b path/to/B.xlsx
python check_tickets.py --file-a A.xlsx --file-b B.xlsx --report out.xlsx --config my_config.json
```

File names are **never stored in the config**, so the config can be shared. You can also use
environment variables: `TICKET_FILE_A`, `TICKET_FILE_B`, `TICKET_REPORT`.

Order of priority for file names: command line > environment variable > (legacy) `file_a`/`file_b` in the config.

## Configure

The config describes the *layout* of your spreadsheets. Everything is optional; missing keys use the
defaults in `check_tickets.py`.

1. `cp config.example.json config.json` (or start from `examples/config.greek.example.json`)
2. Edit column titles, header rows, type names, status equivalents and ignored statuses.

| Key | Meaning |
| --- | --- |
| `sheet_a`, `sheet_b` | Sheet index (0 = first) or sheet name |
| `header_row_a`, `header_row_b` | Excel row number holding the column titles |
| `columns_a` | `person`, `ticket`, `type`, `status` column titles in file A |
| `columns_b` | `person`, `entry_ticket`, `entry_status`, `exit_ticket`, `exit_status` in file B |
| `type_values` | How file A writes the two ticket types (`entry`, `exit`) |
| `value_equivalents` | Statuses that mean the same thing, e.g. `{"Submitted": "Was submitted"}` |
| `ignore_values_a` | A statuses that are never reported as problems |
| `report_file` | Default report name |

Column and value matching ignores case, extra spaces and accents (including Greek).

`config.json` is listed in `.gitignore`; only `config.example.json` is committed.

## Privacy

`.gitignore` excludes `config.json`, all spreadsheets and report folders, because inputs and reports
contain personal data. Keep input files outside the repository or in the git-ignored `data/` folder.
