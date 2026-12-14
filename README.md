# scheduling-agent

Agent to handle scheduling tasks.

## Scheduling benchmark

`data/dev/` contains eight businesses for development. `data/test/` contains two held-out businesses. The inputs span Excel, CSV, PDF, and PNG. All staff, patients, and insurance plans are fictional.

For a Pi run, copy the business's `schedule.*` and `memory.json` to a separate working directory and give Pi the selected task's `prompt`. Keep `tasks.json` out of Pi's inputs. It also contains the source records and checks used by the grader. Run each task from a fresh copy of the source.

### Output workbook

Give Pi this output contract separately from the manager's prompt. Use one Excel workbook for the full revised schedule, including unaffected rows.

- A `Schedule` sheet with columns `Date`, `Employee`, `Role`, `Shift Start`, `Shift End`, and `Unpaid Break (min)`. Include `Location` for shifts that have a site. Use native Excel dates and times, and whole minutes for breaks.
- An `Appointments` sheet when the source has bookings, jobs, or classes. Use columns `Appointment ID`, `Client ID`, `Assigned Staff`, `Location`, `Start`, and `End`. Keep the source IDs and use native Excel date-times. For a class use the source class name as its client label.

### Grade the result

```sh
uv run --no-project --with openpyxl python check_schedule.py \
  data/dev/Retail_Business saturday-callout data/fixed_retail_schedule.xlsx
```

The checker returns JSON with hard violations, missed preferences, and a diff against the source. Exit status 0 means the schedule met the hard requirements, 1 means it violated a requirement, and 2 means the checker could not read the inputs. Coverage uses scheduled shift windows. Paid hours deduct unpaid breaks.

The bundled example passes and reports Pi's extra Friday edit. Use dev cases for iteration and reserve test cases for holdout runs. The fixture files live in the repo's ignored `data/` directory.
