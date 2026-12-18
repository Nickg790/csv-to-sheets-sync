# 60-second walkthrough

**Before recording:** delete the `output` folder, open a terminal in this folder with large text, and open `fixtures/orders_messy.csv` in a second window.

| Time | Show | Say |
|---|---|---|
| 0:00 | The messy CSV | "This is a typical order export, with made-up data. Mixed date and phone formats, repeated orders, and a few rows that are just broken." |
| 0:12 | Run `python sync.py fixtures/orders_messy.csv` | "First I preview it. Nothing is saved yet. Out of 24 rows, 15 are clean and 3 were duplicates." |
| 0:24 | Point to the Rejected list | "It doesn't guess. These five rows need a person, so I get the line number and the reason for each." |
| 0:34 | Run it again with `--write`, then open `output/orders_clean.csv` | "Now I save it. Every date, phone number and amount is in one format." |
| 0:45 | Run the same `--write` command again | "Run it again tomorrow, and it adds nothing twice. Only changed orders get updated." |
| 0:53 | The "15 unchanged" line | "It reads Excel files and can write to a Google Sheet too. Send me a sample of your file and I'll tell you what it needs." |
