# Net Revenue Management: Case Study
Excel project by DataCamp

## Fast Moving Consumer Goods
In the first chapter, you will be working as a category manager for Healthmax, a FMCG company active in the shampoo business.   
You will calculate Key Performance Indicators (KPIs) such as market share and value growth on various time dimensions such as year-to-date (YTD) and moving annual total (MAT).

## Exercise 1: Investigating the dataset
You are the Category Manager for the company **HealthMax**, market leader in the shampoo industry.   
You are being asked to analyze the available market and to come with actionable insights to grow the business.
<br><br>
The first step of every analysis is to do a sense-check of the dataset.
<br><br>
You can complete this exercise either on DataCamp in the in-browser Excel environment or locally on your own computer if you have Excel and Copilot.   
For working locally, you can download all the course datasets from [here](https://assets.datacamp.com/production/repositories/6336/datasets/cd0be9d7a06fa0645b4ecee032bb96aacc5ecd68/Case%20Study_%20Net%20Revenue%20Management%20in%20Excel.pdf).

### INSTRUCTION
1. - Import `dataset_shampoo.csv` from the `Datasets` folder.
   - Rename the worksheet to "External Data".
   <br><br>
   <img width="886" height="641" alt="{6A73C333-D8DD-4802-87AA-E84832F29BB1}" src="https://github.com/user-attachments/assets/a528e33a-b32a-4c49-b162-482bdf4b6c7c" />

2. Note that every line contains the unit and value sales for a `Brand`, sold in a specific `Region`, during a specific `Month` and `Year`.   
   Every brand belongs to only one `Subcategory` and only one `Supplier`.   
   Apparently, there is a hardcoded dollar sign ($) in the monthly sales values, which are in the `Values Month` column.   
   - Remove the dollar signs.
   - Reformat the column into currency formatting.
   <br><br>
   <img width="889" height="647" alt="{EFB367FC-CF46-4634-95A9-25B188D535E2}" src="https://github.com/user-attachments/assets/2b350aad-0fc0-41a4-84a6-4f6a0ba05a11" />

3. - Create a PivotTable to make an overview of the different `Brands` per `Supplier`.
   - Rename the new worksheet to "Brands per Supplier".
   <br><br>
   <img width="355" height="643" alt="{49714031-1BEB-4939-BC30-BC7B6BDB8E3E}" src="https://github.com/user-attachments/assets/c60108fe-5889-42ef-ae55-74769aee8aa5" />

4. How many brands on the market are owned by HealthMax? 2
   <br><br>
   <img width="97" height="103" alt="{F3295635-5A65-4AFA-9D3E-587B5DB76F6F}" src="https://github.com/user-attachments/assets/3fbeabaf-dd40-4bf3-b3e4-e779f4c92d44" />

## Exercise 2: Year-over-year growth
**HealthMax**'s management wants to know how their brands evolved over the last couple of years.   
Your job is to calculate the year-over-year growth per brand.   
You can complete this exercise either on DataCamp in the in-browser Excel environment or locally on your own computer if you have Excel and Copilot.   
*If you lost progress, close any open reports and load `1_2_growth_calculations.xlsx` from the Workbooks folder.*

### INSTRUCTION
1. - Create a PivotTable in a new Worksheet.
   - Rename the new Worksheet to "HealthMax Growth".
   - Display the value sales per brand for all years.
     <br><br>
     <img width="268" height="638" alt="{BD925475-345A-4D5D-B8C4-E3600E4DF9E2}" src="https://github.com/user-attachments/assets/edf0a7ae-b60a-48be-bbc2-4c7fbe73b0ea" />
   - Filter on HealthMax as a supplier.
     <br><br>
     <img width="241" height="367" alt="{379DA297-4EB2-45AF-BF6D-6C4E2A7C9066}" src="https://github.com/user-attachments/assets/a862e0a9-740c-4104-add8-2c8c8174c6d0" />

2. Change the displayed values to growth numbers compared to the previous year by right-clicking the values in the PivotTable and using the *Show Values As section.*
   <br><br>
   <img width="269" height="608" alt="{391C3010-BA53-4BAC-8028-44339F09A98D}" src="https://github.com/user-attachments/assets/0bb65b1f-9983-43fe-9b2e-4659d63f6a40" />

3. We only have 3 months of data for 2023, so it doesn't make sense to compare it to 2022. Hide 2023 in your pivot table.
   <br><br>
   <img width="268" height="611" alt="{84976585-469F-4F96-A01B-002BD0880F6E}" src="https://github.com/user-attachments/assets/7c095643-20b2-4f38-888e-eb8df888e4ff" />

4. In which year did HealthMax realize its strongest growth? 2020
   <br><br>
   <img width="243" height="330" alt="{5CAF8B22-C84C-45F7-B084-7BF9B9028082}" src="https://github.com/user-attachments/assets/8dd69baa-ab0f-47fd-b9ad-62f0e70166d5" />

## Exercise 3: Year-to-Date
The dataset contains unit and value sales per month for all years from 2018 to 2023.   
You would however like to look at different time periods to calculate your KPI's.   
Let's calculate the Year-To-Date (YTD) for all the dataset points in this exercise.   
You can complete this exercise either on DataCamp in the in-browser Excel environment or locally on your own computer if you have Excel and Copilot.   
*If you lost progress, close any open reports and load `1_3_year-to-date.xlsx` from the Workbooks folder.*

### INSTRUCTION
1. Go back to the `External Data` tab and add a new column to the table, call it "Units YTD".
   <br><br>
   <img width="979" height="640" alt="{AEC15C93-B7AA-454C-8427-A93DBCC02312}" src="https://github.com/user-attachments/assets/771e7325-3b40-4e3c-8710-c804e0b0d4a3" />

2. Let's first calculate the yearly total on the most granular level: unit sales by brand by region by year.
   We'll adapt the formula to change the calculation to YTD in the next step.
   You can calculate the YTD numbers by using a `SUMIFS()` function:
   - Use `Units Month` as a sum range.
   - Add the column `Brand` as the first criteria_range and then the first cell in the column `Brand` as the criterium.
   - Repeat the previous step for the columns `Region` and `Year`.   
   `=SUMIFS(H:H,D:D,[@Brand],E:E,[@Region],F:F,[@Year])`
<br><br>
   <img width="974" height="613" alt="{37692753-6A41-4BDB-93D8-AF317FC2164F}" src="https://github.com/user-attachments/assets/0000affd-033d-43e5-bf9f-caefbfa1ac7c" />

3. Add `Month` as the last criteria_range to filter for YTD numbers to the `SUMIFS()` you just created. Your final criterium should look like this: `"<="&[____]`.   
   `=SUMIFS(H:H,D:D,[@Brand],E:E,[@Region],F:F,[@Year],G:G,"<="&[@Month])`
   <br><br>
   <img width="980" height="615" alt="{055EF361-E2FA-4D89-AD48-D16010306A7C}" src="https://github.com/user-attachments/assets/73757832-0610-42ec-a4ba-b2d13b420515" />

4. - Create a new column in your table and calculate the `Values YTD` using again the `SUMIFS()` formula.
   - Reformat the column into currency formatting.   
   `=SUMIFS(I:I,D:D,[@Brand],E:E,[@Region],F:F,[@Year],G:G,"<="&[@Month])`
<br><br>
   <img width="1080" height="614" alt="{5E37B347-0EE4-43D7-9440-28AFF02CB533}" src="https://github.com/user-attachments/assets/768c9891-c0de-4b62-ac60-af7433553f70" />

5. Manually verify in the first rows of your dataset whether your calculated `Units YTD` and `Values YTD` are correct.   

   Units YTD:   
   - 11560   +   10750 = 22,310
   - 22310   +   11020 = 33,330   
     ...
<br><br>
   Values YTD:   
   - 62800   +   58360 = 121,160
   - 121160   +   59840 = 181,000   
     ...

8. What are the YTD value sales for RedRose in 07/2018 for the central region? $452,940

## Exercise 4: Moving Annual Total
You calculated the YTD values in the previous exercise but would also like to look at a longer period than YTD.   
Let's calculate the Moving Annual Total (MAT) for all the dataset points in this exercise.   
Reminder: MAT is the sum of the latest 12 months.   
Table covering the months that are included in the MAT calculation
<br><br>
<img width="777" height="161" alt="image" src="https://github.com/user-attachments/assets/0eae7d81-6858-49d4-8ca5-56850a3c5184" />   

You can complete this exercise either on DataCamp in the in-browser Excel environment or locally on your own computer if you have Excel and Copilot.   
*If you lost progress, close any open reports and load `1_4_moving_annual_total.xlsx` from the Workbooks folder.*

### Instructions
1. Go back to the `External Data` tab and add a new column to the table, call it "Units MAT".
   <br><br>
   <img width="950" height="640" alt="{57DB2DD3-6B80-4EA5-89E0-D5D8A8DA6B9D}" src="https://github.com/user-attachments/assets/af7290fc-7351-42a6-9651-ac35fcfe9291" />

2. Calculate the `Units MAT` by using the reusing the calculated `Units YTD` and adding the remaining values with another `SUMIFS()` function.
   Your new `SUMIFS()` function should sum up the corresponding values for the months of the previous year that are still included in your current MAT.
   `Units MAT = ____ + SUMIFS(____,____,____,____,____,F:F,[@Year]-1,G:G,">"&____)`   
   `=SUMIFS(H:H,D:D,[@Brand],E:E,[@Region],F:F,[@Year],G:G,"<="&[@Month]) + SUMIFS(K:K,D:D,[@Brand],E:E,[@Region],F:F,[@Year]-1,G:G,">"&[@Month])`
   <br><br>
   <img width="1110" height="613" alt="{1679F7BB-9F69-4439-B639-A469AFA030B1}" src="https://github.com/user-attachments/assets/8d95621b-09de-4dbb-9a48-3c65ded92929" />

3. Create a new column in your table and calculate the `Values MAT`.   
   `=SUMIFS(I:I,D:D,[@Brand],E:E,[@Region],F:F,[@Year],G:G,"<="&[@Month]) + SUMIFS(K:K,D:D,[@Brand],E:E,[@Region],F:F,[@Year]-1,G:G,">"&[@Month])`
   <br><br>
   <img width="1211" height="616" alt="{A2E49EE5-B886-481C-9380-E5184FD016C2}" src="https://github.com/user-attachments/assets/60947399-9077-4eff-b51c-473c83d60c59" />

4. Manually verify in the first rows of your dataset if your calculated `Units MAT` and `Values MAT` are correct.   
   `=SUM(H2:H13)-dataset_shampoo[@[Units Month]]+H14`   -->   139.650 - 11.560 + 9.280 = 137.370

5. Calculate the total turnover (revenue) of the total shampoo category using a PivotTable using the MAT values you calculated.
   Make sure you only show the latest MAT values (March 2023).   
   Rename the new worksheet to "MAT Value Total Category".
   <br><br>
   <img width="229" height="129" alt="{532A9C18-4817-4A3F-A30E-FD71544F22D5}" src="https://github.com/user-attachments/assets/bead36e9-fe9e-4519-bc94-0a59dfa5eb03" />

6. What is the total turnover of the total shampoo category in the latest 12 months? $98,452,906

## Exercise 5: Market Share
You just calculated the size of the total annual category, let's now try to identify the market share of the biggest players on the market.   
We'd like to create a graph to see how our brands evolved over the years and see if there are regional differences.   

You can complete this exercise either on DataCamp in the in-browser Excel environment or locally on your own computer if you have Excel and Copilot.

If you lost progress, close any open reports and load `1_5_market_share.xlsx` from the Workbooks folder.

### Instructions
1. Create a new PivotTable to calculate the total value sales per year, per brand in a new worksheet called "Market Share".   
   As we would like to create a graph that shows an evolution over time, put your time-related data in the Rows field.
   <img width="1467" height="614" alt="{D65284FF-4328-47FE-9F80-6CEBA8A19AB3}" src="https://github.com/user-attachments/assets/5ab39172-f3db-4e99-8194-301bbc1d8c7f" />

2. - Change the displayed values in your PivotTable from the total sales to the market shares per year.
   - Sort the brands from big to small.
   - Delete the Grand Total for the columns, as we cannot use this calculation in this exercise.
   <br><br>
   <img width="1365" height="465" alt="{25536A88-A55C-4866-A2A5-887ECA501DB7}" src="https://github.com/user-attachments/assets/2a2a0768-7dc5-47f2-95e7-7c0f3002be87" />

3. Visualize the data by creating a line chart out of your PivotTable.
   <br><br>
   <img width="640" height="452" alt="{2E84628F-0DE3-424A-BE97-917CC1974DA4}" src="https://github.com/user-attachments/assets/a16cb57d-4d8d-4a76-956e-32a4137bb168" />

4. - Resize your chart to better see the difference between the different top suppliers.
   - Put the legend at the bottom of the chart.
   - Add the title "Shampoo Brands Market Share Value Evolution" above the chart.
   - Hide all field values on the chart.
   <br><br>
   <img width="796" height="592" alt="{288DCA63-AD84-4A47-8283-38B691E9D1A2}" src="https://github.com/user-attachments/assets/bc3b5320-ab7e-4ed6-841e-20e245c9a7cf" />

5. Add a slicer to see if the market share evolution of the brands is different in different regions of the country.
   <br><br>
   <img width="794" height="587" alt="{4A7D5EAA-CD21-4B97-A0FD-136E083218E2}" src="https://github.com/user-attachments/assets/54cebb92-e670-40ed-b21a-61cfe8d0d631" />

6. HealthMax owns Starbust and Shinez. In which region does Starbust have the biggest market share in 2023? South
   <br><br>
   <img width="802" height="591" alt="{3F194A08-D6FE-4AE5-AF74-98F475C41177}" src="https://github.com/user-attachments/assets/5de9ccb5-605f-4cc8-96ca-2ecd6035468c" />

## New strategy implementation
Your biggest competitor, FreshCo Industries, decided to stop their TV advertisements as from January 2023 and shift all investments to digital advertising. In March 2023 you see that:
- Their monthly market share is 26%
- Their YTD market share is 28%
- Their MAT market share is 30%

Would you, assuming that everything else stayed the same, recommend your management to also switch all investments from TV advertising to digital advertising?
Tip: understanding how the percentages change over time will help you solve this problem.

### Answer:   
No, the new strategy is not working well for FreshCo Industries.   
MAT values look at values of the last 12 months, or from April 2022 to March 2023.   
Their market share over that period is 30%, but both YTD an monthly values are lower: 28% and 26%, meaning their market share is declining.   
It is therefore not a good idea to shift all investments to digital advertising.
