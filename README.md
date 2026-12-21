# Net Revenue Management: Case Study
Excel project by DataCamp

## EXERCISE 1
### Investigating the dataset
You are the Category Manager for the company **HealthMax**, market leader in the shampoo industry.   
You are being asked to analyze the available market and to come with actionable insights to grow the business.   
The first step of every analysis is to do a sense-check of the dataset.   
You can complete this exercise either on DataCamp in the in-browser Excel environment or locally on your own computer if you have Excel and Copilot.   
For working locally, you can download all the course datasets from [here](https://assets.datacamp.com/production/repositories/6336/datasets/cd0be9d7a06fa0645b4ecee032bb96aacc5ecd68/Case%20Study_%20Net%20Revenue%20Management%20in%20Excel.pdf).

### INSTRUCTION
1. - Import dataset_shampoo.csv from the Datasets folder.
   - Rename the worksheet to "External Data".
   <img width="886" height="641" alt="{6A73C333-D8DD-4802-87AA-E84832F29BB1}" src="https://github.com/user-attachments/assets/a528e33a-b32a-4c49-b162-482bdf4b6c7c" />

2. Note that every line contains the unit and value sales for a Brand, sold in a specific Region, during a specific Month and Year.   
   Every brand belongs to only one Subcategory and only one Supplier.   
   Apparently, there is a hardcoded dollar sign ($) in the monthly sales values, which are in the Values Month column.   
   - Remove the dollar signs.
   - Reformat the column into currency formatting.
   <img width="889" height="647" alt="{EFB367FC-CF46-4634-95A9-25B188D535E2}" src="https://github.com/user-attachments/assets/2b350aad-0fc0-41a4-84a6-4f6a0ba05a11" />

3. - Create a PivotTable to make an overview of the different Brands per Supplier.
   - Rename the new worksheet to "Brands per Supplier".
   <img width="355" height="643" alt="{49714031-1BEB-4939-BC30-BC7B6BDB8E3E}" src="https://github.com/user-attachments/assets/c60108fe-5889-42ef-ae55-74769aee8aa5" />

4. How many brands on the market are owned by HealthMax? 2
   <img width="97" height="103" alt="{F3295635-5A65-4AFA-9D3E-587B5DB76F6F}" src="https://github.com/user-attachments/assets/3fbeabaf-dd40-4bf3-b3e4-e779f4c92d44" />

## EXERCISE 2
### Year-over-year growth
**HealthMax**'s management wants to know how their brands evolved over the last couple of years. Your job is to calculate the year-over-year growth per brand.   
You can complete this exercise either on DataCamp in the in-browser Excel environment or locally on your own computer if you have Excel and Copilot.   
*If you lost progress, close any open reports and load `1_2_growth_calculations.xlsx` from the Workbooks folder.*

### INSTRUCTION
1. - Create a PivotTable in a new Worksheet.
   - Rename the new Worksheet to "HealthMax Growth".
   - Display the value sales per brand for all years.   
     <img width="268" height="638" alt="{BD925475-345A-4D5D-B8C4-E3600E4DF9E2}" src="https://github.com/user-attachments/assets/edf0a7ae-b60a-48be-bbc2-4c7fbe73b0ea" />
   - Filter on HealthMax as a supplier.   
     <img width="241" height="367" alt="{379DA297-4EB2-45AF-BF6D-6C4E2A7C9066}" src="https://github.com/user-attachments/assets/a862e0a9-740c-4104-add8-2c8c8174c6d0" />

2. Change the displayed values to growth numbers compared to the previous year by right-clicking the values in the PivotTable and using the *Show Values As section.*
   <img width="269" height="608" alt="{391C3010-BA53-4BAC-8028-44339F09A98D}" src="https://github.com/user-attachments/assets/0bb65b1f-9983-43fe-9b2e-4659d63f6a40" />

3. We only have 3 months of data for 2023, so it doesn't make sense to compare it to 2022. Hide 2023 in your pivot table.
   <img width="268" height="611" alt="{84976585-469F-4F96-A01B-002BD0880F6E}" src="https://github.com/user-attachments/assets/7c095643-20b2-4f38-888e-eb8df888e4ff" />

4. In which year did HealthMax realize its strongest growth? 2020
   <img width="243" height="330" alt="{5CAF8B22-C84C-45F7-B084-7BF9B9028082}" src="https://github.com/user-attachments/assets/8dd69baa-ab0f-47fd-b9ad-62f0e70166d5" />

## EXERCISE 3
Year-to-Date
The dataset contains unit and value sales per month for all years from 2018 to 2023.   
You would however like to look at different time periods to calculate your KPI's.   
Let's calculate the Year-To-Date (YTD) for all the dataset points in this exercise.   
You can complete this exercise either on DataCamp in the in-browser Excel environment or locally on your own computer if you have Excel and Copilot.   
If you lost progress, close any open reports and load 1_3_year-to-date.xlsx from the Workbooks folder.

### INSTRUCTION
1. Go back to the External Data tab and add a new column to the table, call it "Units YTD".
   <img width="979" height="640" alt="{AEC15C93-B7AA-454C-8427-A93DBCC02312}" src="https://github.com/user-attachments/assets/771e7325-3b40-4e3c-8710-c804e0b0d4a3" />
2. Let's first calculate the yearly total on the most granular level: unit sales by brand by region by year.
   We'll adapt the formula to change the calculation to YTD in the next step.
   You can calculate the YTD numbers by using a SUMIFS() function:
   - Use Units Month as a sum range.
   - Add the column Brand as the first criteria_range and then the first cell in the column Brand as the criterium.
   - Repeat the previous step for the columns Region and Year.
   
