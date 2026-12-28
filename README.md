# invoice-tracker

Builds an Excel workbook that answers one question for a small business: who owes me money?

## Use it

Open `invoice-tracker.xlsx`, or build a fresh copy:

```
pip install -r requirements.txt
python build.py
```

The customers in it are made up. Delete their first seven columns to start your own.

## What it does

- Add one row per invoice. What's still owed, the status and the days late fill in on their own.
- Late rows turn red and paid rows fade to gray.
- The Summary sheet totals what's owed, what's late and what's been collected.
- The amount boxes only accept numbers.

## License

© 2026 James Stewart. All rights reserved. You can read it and try it, but please don't reuse or sell it. See [LICENSE](LICENSE).
