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
<img width="268" height="638" alt="{BD925475-345A-4D5D-B8C4-E3600E4DF9E2}" src="https://github.com/user-attachments/assets/edf0a7ae-b60a-48be-bbc2-4c7fbe73b0ea" />
   
<img width="241" height="367" alt="{379DA297-4EB2-45AF-BF6D-6C4E2A7C9066}" src="https://github.com/user-attachments/assets/a862e0a9-740c-4104-add8-2c8c8174c6d0" />


2. Change the displayed values to growth numbers compared to the previous year by right-clicking the values in the PivotTable and using the Show Values As section.
### RESULT
<img width="269" height="608" alt="{391C3010-BA53-4BAC-8028-44339F09A98D}" src="https://github.com/user-attachments/assets/0bb65b1f-9983-43fe-9b2e-4659d63f6a40" />

3. We only have 3 months of data for 2023, so it doesn't make sense to compare it to 2022. Hide 2023 in your pivot table.
   <img width="268" height="611" alt="{84976585-469F-4F96-A01B-002BD0880F6E}" src="https://github.com/user-attachments/assets/7c095643-20b2-4f38-888e-eb8df888e4ff" />

4. In which year did HealthMax realize its strongest growth?
<img width="243" height="330" alt="{5CAF8B22-C84C-45F7-B084-7BF9B9028082}" src="https://github.com/user-attachments/assets/8dd69baa-ab0f-47fd-b9ad-62f0e70166d5" />
