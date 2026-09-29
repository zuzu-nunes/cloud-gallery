# Cloud Gallery

A study game for the **AWS Certified Cloud Practitioner (CLF-C02)** exam. It works like a card-collecting game: you answer exam-style questions to collect and level up 170 AWS "cards", and a readiness meter estimates how close you are to passing.

I built it while studying for CLF-C02 after scoring 50% on my first cold practice attempt.

## Features

- **170 multiple-choice questions** covering all 19 task statements in the CLF-C02 exam guide, each with an explanation and an exam tip. Wrong answers are look-alike services (for example GuardDuty vs. Inspector vs. Detective), like on the real exam.
- **Spaced repetition through card levels.** Cards go Unseen → Bronze → Silver → Gold → Hero, and each card can level up only once per day, so reaching Hero takes four separate days of correct answers.
- **Match modes:**
  - **Quick match:** 10 questions that always cover all four exam domains, weighted toward your weakest cards.
  - **Weak spots:** only cards you've missed.
  - **Topic training:** one exam task at a time.
  - **Second leg:** replays only the questions you missed in the last match. Review only, so card levels don't change.
  - **Mock exam:** 65 questions in 90 minutes with a timer, weighted like the real exam. Includes flag-for-review and a question navigator, and shows no answers until you submit.
- **Exam readiness meter.** It predicts your exam score from your **first answer to each card each day**, so replaying cards can't inflate it. Domains are weighted 24 / 30 / 34 / 12 like the real exam. A three-item checklist decides when to book:
  1. Predicted score of 80% or higher
  2. At least 90% of the cards seen
  3. Latest full practice exam of 80% or higher

## Running it

Open `index.html` in any modern browser. Everything is in that one file (HTML, CSS and JavaScript) with no build step or dependencies besides Google Fonts.

Progress saves to the browser's `localStorage`. When the page runs as a Claude artifact, it also syncs progress to the artifact's database so it carries over between devices.

## Progress spreadsheet

`tools/build_progress_xlsx.py` builds an Excel workbook with a dashboard, progress bars, a predicted-score line chart and a book-the-exam checklist from exported progress data:

```bash
pip install openpyxl
python tools/build_progress_xlsx.py xl_data.json "CLF-C02 Progress.xlsx"
```

## Disclaimer

The questions are original study material written from the public CLF-C02 exam guide. They are not real exam questions. AWS service details change, so confirm facts against the official AWS documentation.
