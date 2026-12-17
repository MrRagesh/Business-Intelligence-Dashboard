# Run Guide

## A. Run the dashboard (no coding, 1 minute)
1. Extract the ZIP (Windows: right-click > **Extract All**). Do not open files from inside the ZIP.
2. Open the `dashboard` folder.
3. Double-click `Business_Intelligence_Dashboard.xlsx`.
4. If Excel shows a yellow bar, click **Enable Editing**.
5. On the **Dashboard** sheet, click a yellow box (Year / Region / Category / Segment) and choose from the dropdown arrow.
6. KPIs, charts and insights update automatically. Set all boxes to **All** to reset.

If numbers do not change: **Formulas > Calculation Options > Automatic**, or press **F9**.

## B. What is in each sheet
| Sheet | Contents |
|---|---|
| Dashboard | Filters, 6 KPIs, 6 charts, key insights |
| Sales Analysis | Month, category and sub-category tables |
| Customer Analysis | Segments, top 10 customers, all customers |
| Regional Analysis | Region and state tables |
| Data | Cleaned dataset (4,000 rows) with filter flag |
| Cleaning Log | What was wrong in the raw data and how it was fixed |
| How to Use | Short instructions |

## C. Run the Python scripts (optional)
Not needed to use the dashboard. Requires Python 3.10+. From the project folder:
```bash
pip install -r requirements.txt
python scripts/1_generate_data.py    # creates data/raw/sales_raw.csv
python scripts/2_clean_data.py       # creates data/cleaned/sales_clean.csv
python scripts/3_build_dashboard.py  # rebuilds the Excel dashboard
```
On Mac/Linux use `python3` and `pip3`. After a rebuild, open the file in Excel once and save it so the calculated values are stored.

## D. Push to GitHub

### Option 1: Website (easiest)
1. Go to https://github.com/new, name the repo `Business-Intelligence-Dashboard`, click **Create repository**.
2. Click **uploading an existing file**.
3. Open the extracted project folder, select everything inside it, drag it into the page.
4. Click **Commit changes**.

### Option 2: Git commands
Create an empty repo on GitHub first (no README), then run inside the project folder:
```bash
git init
git add .
git commit -m "Business Intelligence Dashboard"
git branch -M main
git remote add origin https://github.com/YOUR_USERNAME/Business-Intelligence-Dashboard.git
git push -u origin main
```
Replace `YOUR_USERNAME` with your GitHub username.
