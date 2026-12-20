# Net Revenue Management: Case Study
Excel project by DataCamp

## EXERCISE 1
You are the Category Manager for the company HealthMax, market leader in the shampoo industry.   
You are being asked to analyze the available market and to come with actionable insights to grow the business.   
The first step of every analysis is to do a sense-check of the dataset.   
You can complete this exercise either on DataCamp in the in-browser Excel environment or locally on your own computer if you have Excel and Copilot.   
For working locally, you can download all the course datasets from here.

### INSTRUCTION
1. Import dataset_shampoo.csv from the Datasets folder.   
Rename the worksheet to "External Data".

2. Note that every line contains the unit and value sales for a Brand, sold in a specific Region, during a specific Month and Year.   
Every brand belongs to only one Subcategory and only one Supplier.   
Apparently, there is a hardcoded dollar sign ($) in the monthly sales values, which are in the Values Month column.
- Remove the dollar signs.
- Reformat the column into currency formatting.

3. Create a PivotTable to make an overview of the different Brands per Supplier.   
Rename the new worksheet to "Brands per Supplier".

4. How many brands on the market are owned by HealthMax? 2

## EXERCISE 2
Year-over-year growth
HealthMax's management wants to know how their brands evolved over the last couple of years. Your job is to calculate the year-over-year growth per brand.

You can complete this exercise either on DataCamp in the in-browser Excel environment or locally on your own computer if you have Excel and Copilot.

If you lost progress, close any open reports and load 1_2_growth_calculations.xlsx from the Workbooks folder.

### INSTRUCTION
1. Create a PivotTable in a new Worksheet.
2. Rename the new Worksheet to "HealthMax Growth".
3. Display the value sales per brand for all years.
4. Filter on HealthMax as a supplier.

### RESULT
<img width="337" height="590" alt="{5388B45C-4AE8-4515-80E7-D0BF952F58CE}" src="https://github.com/user-attachments/assets/94afb4d9-a473-485b-9860-c554cc2e9877" />   
<img width="330" height="127" alt="{78D71CE9-F1B1-4FA7-ACC1-B76174294342}" src="https://github.com/user-attachments/assets/e699e8e2-450b-4536-8046-14f1b8ec02ca" />

2. Change the displayed values to growth numbers compared to the previous year by right-clicking the values in the PivotTable and using the Show Values As section.
