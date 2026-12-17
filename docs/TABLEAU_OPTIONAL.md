# Optional: recreate in Tableau Public

Tableau Public is free and also works in the browser, with no installation.

1. Sign up at https://public.tableau.com and click **Create > Web Authoring**.
2. Upload `data/cleaned/sales_clean.csv`.
3. Create these sheets:
   - **Monthly Trend**: Order Date (Month) to Columns, SUM(Sales) to Rows, Line
   - **Category Sales**: Category to Columns, SUM(Sales) to Rows, Bar
   - **Regional Sales**: Region to Columns, SUM(Sales) to Rows, Bar
   - **Top Customers**: Customer Name to Rows, SUM(Sales) to Columns, filter Top 10 by Sales
   - **Sub-Category Profit**: Sub-Category to Rows, SUM(Profit) to Columns
   - **Segment Sales**: Pie mark, Segment to Color, SUM(Sales) to Angle
4. Create a new **Dashboard** and drag the six sheets in.
5. Add Year, Region, Category and Segment filters; for each choose **Apply to Worksheets > All Using This Data Source**.
6. Publish, then add the public link to your README.
