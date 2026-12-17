<div align="center">

<img src="https://capsule-render.vercel.app/api?type=waving&color=0:0A1F44,100:1F6FEB&height=200&section=header&text=Auto%20Sales%20Summary%20Report&fontSize=40&fontColor=ffffff&fontAlignY=38&desc=Python%20automation%3A%20CSV%20in%2C%20Excel%20report%20out&descSize=18&descAlignY=60&animation=fadeIn" alt="Auto Sales Summary Report" width="100%" />

A Python automation project that reads sales data from a CSV file and automatically generates a formatted Excel summary report with KPIs, NumPy order statistics and charts, plus Matplotlib chart images.

![Python](https://img.shields.io/badge/Python-3776AB?style=for-the-badge&logo=python&logoColor=white)
![pandas](https://img.shields.io/badge/pandas-150458?style=for-the-badge&logo=pandas&logoColor=white)
![NumPy](https://img.shields.io/badge/NumPy-013243?style=for-the-badge&logo=numpy&logoColor=white)
![Matplotlib](https://img.shields.io/badge/Matplotlib-11557C?style=for-the-badge)
![openpyxl](https://img.shields.io/badge/openpyxl-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)

<br>

[What it does](#what-it-does) &nbsp;|&nbsp; [Charts](#charts) &nbsp;|&nbsp; [Sample results](#sample-results) &nbsp;|&nbsp; [How to run](#how-to-run) &nbsp;|&nbsp; [Tools used](#tools-used) &nbsp;|&nbsp; [Author](#author)

</div>

<br>

## What it does

<table width="100%">
  <tr>
    <td width="5%" align="center">1</td>
    <td>Reads <code>sales_data.csv</code> with pandas</td>
  </tr>
  <tr>
    <td align="center">2</td>
    <td>Calculates sales for every order (<code>Quantity x Unit_Price</code>)</td>
  </tr>
  <tr>
    <td align="center">3</td>
    <td>Builds product-wise, region-wise and daily sales summaries with <code>groupby</code></td>
  </tr>
  <tr>
    <td align="center">4</td>
    <td>Calculates KPIs: total sales, total orders, total quantity sold, average order value, top product and top region</td>
  </tr>
  <tr>
    <td align="center">5</td>
    <td>Calculates order value statistics with NumPy: mean, median, standard deviation, minimum and maximum</td>
  </tr>
  <tr>
    <td align="center">6</td>
    <td>Writes a formatted Excel report (<code>sales_summary_report.xlsx</code>) with four sheets: Summary, Product Sales, Region Sales and Daily Sales</td>
  </tr>
  <tr>
    <td align="center">7</td>
    <td>Adds three Excel charts: Sales by Product (bar), Sales by Region (bar) and Daily Sales Trend (line)</td>
  </tr>
  <tr>
    <td align="center">8</td>
    <td>Saves three Matplotlib charts as PNG images in the <code>images</code> folder</td>
  </tr>
</table>

---

## Charts

<img src="images/product_sales.png" alt="Sales by Product" width="100%" />

<img src="images/region_sales.png" alt="Sales by Region" width="100%" />

<img src="images/daily_sales.png" alt="Daily Sales Trend" width="100%" />

---

## Sample results

The included sample data has 30 orders from November 2026.

<table width="100%">
  <tr>
    <td align="center" width="33%"><h3>6,383,500</h3><b>Total Sales</b></td>
    <td align="center" width="33%"><h3>30</h3><b>Total Orders</b></td>
    <td align="center" width="33%"><h3>88</h3><b>Total Quantity Sold</b></td>
  </tr>
  <tr>
    <td align="center"><h3>212,783.33</h3><b>Average Order Value</b></td>
    <td align="center"><h3>Laptop</h3><b>Top Product</b><br>3,700,000</td>
    <td align="center"><h3>Faisalabad</h3><b>Top Region</b><br>2,142,000</td>
  </tr>
</table>

### Order value statistics (NumPy)

<table width="100%">
  <tr>
    <th align="left">Statistic</th>
    <th align="right" width="35%">Value</th>
  </tr>
  <tr><td>Mean</td><td align="right">212,783.33</td></tr>
  <tr><td>Median</td><td align="right">176,500</td></tr>
  <tr><td>Standard Deviation</td><td align="right">205,134.78</td></tr>
  <tr><td>Minimum Order</td><td align="right">8,500</td></tr>
  <tr><td>Maximum Order</td><td align="right">925,000</td></tr>
</table>

---

## How to run

**1. Install the required packages:**

```bash
python -m pip install -r requirements.txt
```

**2. Then run:**

```bash
python main.py
```

The report is created as `sales_summary_report.xlsx` in the same folder, and the chart images are saved in the `images` folder.

> [!WARNING]
> Close the report in Excel before running the script again, otherwise Windows locks the file and Python cannot overwrite it.

---

## Tools used

<table width="100%">
  <tr>
    <td align="center" width="20%"><b>Python</b></td>
    <td align="center" width="20%"><b>pandas</b></td>
    <td align="center" width="20%"><b>NumPy</b></td>
    <td align="center" width="20%"><b>Matplotlib</b></td>
    <td align="center" width="20%"><b>openpyxl</b></td>
  </tr>
</table>

---

> [!NOTE]
> `sales_data.csv` contains sample data created for learning and portfolio purposes.

---

## Author

<div align="center">

**Mubarak Sharif**

Data Analyst | Power BI, SQL, Excel, Python

[LinkedIn](https://www.linkedin.com/in/mubarak-sharif) &nbsp;|&nbsp; [GitHub](https://github.com/Mubarak-Sharif) &nbsp;|&nbsp; [Portfolio](https://mubarak-sharif.github.io/)

</div>
