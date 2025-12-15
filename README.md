# 📊 Flixmedia AI vs Manual Comparison Automation

This project automates **product content comparison** between **FLIX
media pages** and **retailer URLs** using **Playwright** and an **ELS AI
(OpenAI-based) model**.\
It also compares **AI results vs Manual validation results** and
generates **Daily / Weekly / Monthly failure trend charts**.

------------------------------------------------------------------------

## 🚀 Features

-   🔍 Scrapes FLIX and retailer pages using Playwright
-   🤖 Uses **ELS AI model** to determine product match
-   📑 Writes AI results and reasoning back to Excel
-   🧑‍⚖️ Compares **AI Result vs Manual Result**
-   📊 Generates **failure trend bar charts**
    -   Daily
    -   Weekly
    -   Monthly
-   📁 Saves charts in a dedicated `Charts/` folder

------------------------------------------------------------------------

## 📂 Project Structure

    Automation/
    │── main.py
    │── input.xlsx
    │── output.xlsx
    │── report.html
    │
    ├── screenshots/
    │
    └── Charts/
        ├── daily_failure_trend.png
        ├── weekly_failure_trend.png
        └── monthly_failure_trnd.png

------------------------------------------------------------------------

## 📄 Input Excel Format (`input.xlsx`)

  Column           Description
  ---------------- ---------------------------------
  Product ID       FLIX product identifier
  URL              Retailer product URL
  Language Code    Language (default: `en`)
  Manual Result    Human validation result
  Execution Date   Optional (auto-filled if empty)

> `AI Result` and `AI Reasoning` columns are auto-generated.

------------------------------------------------------------------------

## 📊 Failure Definition

A failure is counted when:

    AI Result != Manual Result

Failures are grouped into **Daily, Weekly, and Monthly trends**.

------------------------------------------------------------------------

## ⚙️ Setup Instructions

### Install Dependencies

``` bash
pip install openpyxl playwright python-dotenv matplotlib elsai_model
```

### Install Playwright Browsers

``` bash
playwright install
```

------------------------------------------------------------------------

## 🔑 Environment Variables

Create a `.env` file:

``` env
OPENAI_API_KEY=your_openai_api_key
```

------------------------------------------------------------------------

## ▶️ Run the Script

``` bash
python main.py
```

------------------------------------------------------------------------

## 📈 Outputs

-   `output.xlsx` -- AI results and reasoning
-   `report.html` -- HTML report
-   `Charts/*.png` -- Failure trend charts

------------------------------------------------------------------------

## 🛠 Configuration

``` python
CONCURRENCY_LIMIT = 10
MAX_RETRIES = 3
```

------------------------------------------------------------------------

## 👤 Author

Rajalakshmi
