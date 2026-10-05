# Cloud Gallery

A study game for the **AWS Certified Cloud Practitioner (CLF-C02)** exam. It works like a card-collecting game: you answer exam-style questions to collect and level up 170 AWS "cards", and a readiness meter estimates how close you are to passing.

I built it while studying for CLF-C02 after scoring 50% on my first cold practice attempt.

## Features

- **197 questions** covering all 19 task statements in the CLF-C02 exam guide, each with an explanation and an exam tip. Wrong answers are look-alike services (for example GuardDuty vs. Inspector vs. Detective), like on the real exam.
- **Choose-TWO questions**, the multiple-response format used on the real exam.
- **Reworded variants and rotating wrong answers** on key questions, so you learn the concept instead of memorizing one sentence or one option list.
- **"Why not" feedback:** when you pick a wrong service, it tells you what that service is actually for.
- **Spaced repetition through card levels.** Cards go Unseen → Bronze → Silver → Gold → Hero, and each card can level up only once per day, so reaching Hero takes four separate days of correct answers.
- **Match modes:**
  - **Quick match:** 10 questions that always cover all four exam domains, weighted toward your weakest cards.
  - **Weak spots:** only cards you've missed.
  - **Topic training:** one exam task at a time.
  - **Choose-TWO drill:** 10 multiple-response questions in a row, with a true/false method hint.
  - **Second leg:** replays only the questions you missed in the last match. Review only, so card levels don't change.
  - **Mock exam:** 65 questions in 90 minutes with a timer, weighted like the real exam. Includes flag-for-review and a question navigator, and shows no answers until you submit.
- **Exam readiness checklist.** The game score uses only your **first answer to each card each day**, weighted 24 / 30 / 34 / 12 like the real exam. Because repeated practice inflates any game score (mine read 91% the same day I scored 45% on AWS's official practice set), booking also requires outside proof. All four must be checked:
  1. Game first-try score of 80% or higher
  2. At least 90% of the cards seen
  3. In-game Mock exam of 80% or higher
  4. An outside practice exam (AWS official or third-party, not one already reviewed) of 80% or higher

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
