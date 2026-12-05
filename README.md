
# Superstore Sales & Profitability Analysis | Microsoft Excel

![Excel](https://img.shields.io/badge/Tool-Microsoft%20Excel-217346?logo=microsoft-excel&logoColor=white)
![Dataset](https://img.shields.io/badge/Records-9%2C994-blue)
![Project](https://img.shields.io/badge/Project-Retail%20Analytics-orange)
![Status](https://img.shields.io/badge/Status-Completed-success)

##  Project Overview

This project is an end-to-end retail sales and profitability analysis developed using **Microsoft Excel**.

The analysis examines **9,994 transaction records** from the Sample Superstore dataset to evaluate business performance across product categories, sub-categories, discount levels, geographic regions, and customer segments.

The objective was to move beyond basic revenue reporting and investigate an important business question:

> Is the business generating sustainable profit, or are high sales being undermined by discounting practices and underperforming product categories?

Through data preparation, Excel formulas, profitability analysis, dashboard development, and business interpretation, this project identifies key profit contributors, loss-making areas, and opportunities for management review.

---

##  Business Problem

A retail business may generate significant revenue without achieving equally strong profitability.

High sales volumes, aggressive discounts, and differences in product performance can conceal underlying financial weaknesses.

Management needs to understand:

- Which product categories and sub-categories generate the greatest profit?
- Which products contribute to overall losses?
- How does profitability differ between standard and steeply discounted transactions?
- Which geographic regions demonstrate stronger or weaker profitability?
- How do customer segments contribute to sales and profit?
- What pricing and promotional practices should management investigate?

This analysis provides a structured, data-driven assessment to help address these questions.

##  Project Objectives

1. Assess overall sales, profit, profit margin, and units sold.
2. Compare revenue and profitability across product categories.
3. Identify the strongest and weakest sub-category contributors.
4. Investigate the relationship between discount levels and profitability.
5. Evaluate performance across the four geographic regions.
6. Examine customer-segment contributions.
7. Identify loss-making areas and potential commercial risks.
8. Translate analytical findings into practical management recommendations.

---

### Dashboard Visualizations

The executive dashboard includes four visual analyses:

- Sales versus profit by product category.
- Total profit comparison across the four geographic regions.
- Profitability analysis by discount tier.
- Profit contribution by customer segment.
![Superstore Executive Dashboard](Screenshots/executive-dashboard.png)

### Key Performance Indicators

| KPI | Result |
|---|---:|
| Total Sales | $2,401,336.67 |
| Total Profit | $408,121.04 |
| Overall Profit Margin | 17.0% |
| Units Sold | 37,881 |
| Average Discount | 14.3% |
| Unprofitable Transaction Lines | 961 |

### Dashboard Visualizations

The dashboard includes four visual analyses:

- Sales versus profit by product category.
- Regional sales and profit comparison.
- Profitability by discount tier.
- Sales versus profit by customer segment.

---

##  Tools and Technical Skills

**Primary Tool:** Microsoft Excel

### Excel Functions and Techniques

- `SUM` and `SUMIFS`
- `COUNTIF` and `COUNTIFS`
- `AVERAGE` and `AVERAGEIFS`
- `IF` and `IFERROR`
- `INDEX` and `MATCH`
- `RANK`
- Excel Tables and structured references
- Calculated columns
- Conditional formatting
- Data validation and quality checks
- Formula-driven KPI reporting
- Excel charts and dashboard development

### Analytical Techniques

- Data cleaning and validation
- Descriptive analysis
- Sales and profitability analysis
- Profit margin calculations
- Product and sub-category ranking
- Discount-tier segmentation
- Regional performance analysis
- Customer-segment analysis
- Business interpretation and recommendations

---

##  Dataset Description

The analysis uses 9,994 transaction records containing 13 original data fields.

### Original Data Fields

- Ship Mode
- Segment
- Country
- City
- State
- Postal Code
- Region
- Category
- Sub-Category
- Sales
- Quantity
- Discount
- Profit

### Engineered Analytical Fields

Four additional calculated columns were created:

| Calculated Field | Methodology |
|---|---|
| Profit Margin | Profit ÷ Sales |
| Average Selling Price per Unit | Sales ÷ Quantity |
| Discount Tier | Transactions grouped by discount percentage |
| Profitability Flag | Transaction lines classified by profitability |

The cleaned dataset is stored in an Excel Table named `SuperstoreTbl`, enabling structured formula references and easier workbook maintenance.

---

##  Methodology and Analytical Workflow

### 1. Data Preparation and Quality Assurance

The dataset was examined to assess completeness, duplication, and value consistency.

Checks included:

- Missing-value assessment across the 13 original fields.
- Exact duplicate-row checks.
- Sales and quantity validation.
- Discount-range validation.
- Postal-code formatting.
- Currency and percentage formatting.

### 2. Data Transformation

Four calculated fields were introduced to support deeper analysis.

- **Profit Margin:** Recorded profit divided by sales.
- **Average Selling Price per Unit:** Sales divided by quantity.
- **Discount Tier:** Transactions grouped into four discount categories.
- **Profitability Flag:** Transaction lines classified into profitability categories.

### 3. Category and Sub-Category Analysis

Sales, profit, profit margin, units sold, and average discounts were examined across three product categories and 17 sub-categories.

The analysis also ranked sub-categories by total profit to identify the strongest contributors and loss-making areas.

### 4. Discount-Tier Analysis

Transactions were divided into two principal groups:

- Standard discounts: 0%–20%.
- Steep discounts: Above 20%.

Profit, profit margin, and transaction counts were compared across these groups and at sub-category level.

### 5. Regional and Customer-Segment Analysis

Business performance was compared across West, East, Central, and South regions.

The Central region received additional investigation through a state-level breakdown, with particular attention to Texas and Illinois.

Customer performance was also assessed across Consumer, Corporate, and Home Office segments.

### 6. Executive Reporting

The findings were consolidated into an executive dashboard and a separate management recommendations sheet.

The objective was to translate spreadsheet calculations into commercially relevant insights and practical actions.

---

##  Key Business Findings

### 1. Revenue Leadership Does Not Necessarily Mean Profitability Leadership

Furniture generated the highest sales at approximately **$872,173**, but recorded a profit margin of only **7.7%**.

Technology generated approximately $183,632 in profit, while Office Supplies generated approximately $157,035.

Together, Technology and Office Supplies contributed approximately **83.5% of total profit**.

| Category | Sales | Profit | Profit Margin |
|---|---:|---:|---:|
| Technology | $867,161.28 | $183,631.93 | 21.2% |
| Office Supplies | $662,002.13 | $157,035.29 | 23.7% |
| Furniture | $872,173.25 | $67,453.83 | 7.7% |

**Business implication:** Management should evaluate product performance using profit and margin alongside revenue.

### 2. Phones and Accessories Are the Leading Profit Contributors

The five strongest sub-category profit contributors were:

| Sub-Category | Profit |
|---|---:|
| Phones | $82,252.39 |
| Accessories | $62,260.07 |
| Chairs | $50,969.62 |
| Paper | $37,776.90 |
| Storage | $35,473.16 |

Tables and Bookcases were the only two sub-categories with negative overall profit.

| Loss-Making Sub-Category | Total Profit |
|---|---:|
| Tables | -$9,680.95 |
| Bookcases | -$5,052.98 |

**Business implication:** Management should investigate the pricing, cost structures, and promotional practices associated with Tables and Bookcases.

### 3. Steep Discounts Are Associated with Substantial Profitability Losses

| Discount Tier | Transaction Lines | Profit | Profit Margin |
|---|---:|---:|---:|
| No Discount (0%) | 4,251 | $322,805.90 | 28.0% |
| Low Discount (1%–20%) | 4,719 | $139,859.58 | 13.3% |
| Moderate Discount (21%–40%) | 486 | -$7,112.66 | -5.6% |
| Heavy Discount (Above 40%) | 538 | -$47,431.79 | -63.8% |

Transactions with discounts above 20% collectively recorded a loss of approximately **$54,544.44**.

This indicates an association between higher discount tiers and weaker profitability in the analysed data. It does not establish that discounting alone caused every observed loss.

**Business implication:** Review steep discounts at product level rather than imposing an indiscriminate discount restriction.

### 4. Central Region Requires Further Profitability Investigation

| Region | Sales | Profit | Profit Margin |
|---|---:|---:|---:|
| West | $886,070.18 | $169,087.45 | 19.1% |
| East | $680,866.37 | $110,016.27 | 16.2% |
| Central | $480,447.07 | $62,592.19 | 13.0% |
| South | $353,953.04 | $66,425.13 | 18.8% |

West recorded the highest total profit, while Central had the lowest regional profit margin.

The Central region also recorded an average discount of approximately 20.2%. Texas and Illinois were particularly important areas in the state-level breakdown.

**Business implication:** Investigate regional discounting practices, product mix, and pricing conditions, particularly in Texas and Illinois.

### 5. Customer Segments Contribute Differently to Business Performance

| Customer Segment | Sales | Profit | Profit Margin |
|---|---:|---:|---:|
| Consumer | $1,248,192.28 | $203,485.63 | 16.3% |
| Corporate | $719,747.84 | $127,980.89 | 17.8% |
| Home Office | $433,396.47 | $76,654.52 | 17.7% |

Consumer generated the highest sales and total profit, while Corporate recorded the highest profit margin.

**Business implication:** Revenue and margin should both be considered when evaluating customer-segment performance.

---

##  Detailed Analysis Screenshots

### Sub-Category Profitability Analysis

This analysis ranks all 17 sub-categories by profitability, highlights the five leading and bottom-performing sub-categories, and provides a detailed profitability breakdown.

![Sub-Category Profit Ranking](Screenshots/subcategory-analysis.png)

### Discount and Central Region Analysis

This analysis compares profitability under standard and steep discount levels by sub-category and investigates state-level performance in the Central region.

![Discount and Central Region Analysis](Screenshots/discount-region-analysis.png)

---

##  Management Recommendations

Based on the findings, the following actions are recommended for further business investigation:

1. **Review steep discounting:** Investigate discounts above 20%, particularly where they coincide with loss-making transactions.
2. **Address loss-making sub-categories:** Examine pricing, costs, and promotional strategies for Tables and Bookcases.
3. **Investigate regional differences:** Review discounting and product mix in Central, especially Texas and Illinois.
4. **Protect profitable product lines:** Monitor the performance of high-contributing sub-categories such as Phones and Accessories.
5. **Improve performance measurement:** Evaluate product categories using profitability measures alongside revenue.
6. **Strengthen promotional controls:** Consider management approval for deeper discounts on products with a history of negative profitability.

### Discount-Loss Reduction Scenarios

The workbook includes illustrative scenarios showing the potential value of reducing losses associated with transactions discounted above 20%.

| Scenario | Illustrative Profit Recovery |
|---|---:|
| 25% reduction in losses | $13,636.11 |
| 50% reduction in losses | $27,272.22 |
| 75% reduction in losses | $40,908.33 |
| 100% elimination of losses | $54,544.44 |

These are scenario calculations based on the observed loss pool, not forecasts or guaranteed savings. Actual results would depend on changes in prices, sales volume, product mix, and customer behaviour.

---

##  Workbook Structure

The completed Excel workbook contains six worksheets:

| Worksheet | Description |
|---|---|
| `Overview` | Executive dashboard, KPIs, category, regional, discount, and customer-segment summaries |
| `SubCategories` | Profit rankings, top-five and bottom-five analysis, and detailed sub-category breakdown |
| `Discount_&_Region_Detail` | Discount comparison by sub-category and Central region state analysis |
| `Notes_&_Actions` | Key findings and management recommendations |
| `Data_Notes` | Data-quality checks, calculated-field definitions, and dataset limitations |
| `Cleaned_Data` | 9,994 transaction records with original and calculated fields |

---

##  Download the Excel Workbook

The complete Excel workbook is available in this repository.

**[Download the Superstore Sales & Profitability Analysis Workbook](Excel/Superstore_Sales_Profitability_Analysis_Final.xlsx)**

### How to Use the Project

1. Clone or download this repository.
2. Open the Excel workbook in Microsoft Excel.
3. Enable editing if prompted.
4. Allow Excel to recalculate the workbook formulas.
5. Explore the `Overview` sheet for executive insights.
6. Review `SubCategories` and `Discount_&_Region_Detail` for supporting analysis.
7. Consult `Notes_&_Actions` and `Data_Notes` for interpretation and methodology.

No additional software installation or programming environment is required.

---

##  Dataset Limitations

The available dataset contains 13 original fields but does not include Order ID, Order Date, Ship Date, Customer Name, or Product Name.

Consequently, this project does not claim to analyse:

- Monthly or annual sales trends.
- Delivery lead times or shipping delays.
- Individual customer rankings or unique customer counts.
- Individual product-name performance.

Profit margin is calculated as recorded Profit divided by Sales. It should not be interpreted as an independently audited operating or net profit margin.

The analysis identifies associations and patterns in the available records; it does not establish that discounting alone caused every observed loss.

---

##  Conclusion

This project demonstrates how Microsoft Excel can be used to transform transaction-level retail data into meaningful business insights.

By combining data preparation, formula-driven calculations, profitability segmentation, regional analysis, dashboard development, and management reporting, the project illustrates a practical approach to identifying commercial performance issues and supporting data-informed decisions.

**Revenue growth is valuable, but sustainable profitability is what makes business performance meaningful.**

---

##  Author

**Kweku Issaka**

Data Analyst | Business Intelligence & Reporting

- **GitHub:** [github.com/1i2s3s4a5k6a](https://github.com/1i2s3s4a5k6a)
- **LinkedIn:** [linkedin.com/in/kweku-issaka-196925213](https://linkedin.com/in/kweku-issaka-196925213)

