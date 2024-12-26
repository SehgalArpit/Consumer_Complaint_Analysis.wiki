**Welcome to the Consumer Complaints Data Analysis Wiki!**

This project is designed to help analyze consumer complaints data using Excel. It focuses on tasks such as data cleaning, creating reports, and visualizing key metrics. The data is analyzed from multiple perspectives, including company-level performance, issue trends, and resolution times.

The key steps of this analysis are broken down into various tasks, and this wiki will guide you through each part of the process.

---

#### 2. **Table of Contents** (Navigation)
---

- Task 1: Data Preparation and Combining Datasets
- Task 2: Working with Dates
- Task 3: Reporting at Company Level
- Task 4: Reporting and Visualization
- Task 5: Dashboard Creation
- Data Files
- [[Tools and Techniques Used]
- [[Inferences and Key Takeaways]

---

#### 3. **Task 1: Data Preparation and Combining Datasets**
---

**Objective**: Combine the state codes with the consumer complaints dataset and clean the data.

##### Steps:

1. **Create Columns for STATE and CODE**  
   - Add two new columns in the `State_Code_Name` worksheet: `STATE` and `CODE`.
   - These columns will hold the names of the states and their corresponding codes.

2. **Extract Data from JSON**  
   - Convert JSON data into a tabular format using Excel's built-in **Power Query** tool.
   - Import the JSON data, extract the necessary state codes and names, and map them into the new `STATE` and `CODE` columns.

3. **Mapping State Codes to State Names**  
   - In the `Consumer_Complaints` worksheet, add a new column called `State_Name`.
   - Use Excel functions like `VLOOKUP` or `INDEX MATCH` to map the state codes to state names from the `State_Code_Name` worksheet.

4. **Count Missing Data**  
   - Use `COUNTIF` to count the number of rows where the `State_Name` is missing.

5. **Create Summary Table for Missing State Names**  
   - Filter and create a summary table showing complaints where the state names were not mapped successfully.

6. **Inferences**  
   - Analyze why some state names are missing. This could be due to errors in the data, missing state codes, or data formatting issues.

---

#### 4. **Task 2: Working with Dates**
---

**Objective**: Clean and manipulate the date data to calculate resolution time and extract year and fiscal quarter information.

##### Steps:

1. **Calculate Resolution Time**  
   - Use Excel's `DATEDIF` function to calculate the number of days between the complaint received date and the resolution date.

2. **Extract Year from Complaint Date**  
   - Add a new column `YEAR` to the dataset. Use Excel's `YEAR()` function to extract the year from the complaint received date.

3. **Determine Fiscal Quarter**  
   - Add a new column `QTR (US FY)`, which categorizes the complaint into a fiscal quarter (Q1, Q2, Q3, Q4) based on the month of the complaint received date.
   - Use `IF` or `CHOOSE` function to assign the fiscal quarter.

4. **Data Cleaning for Dates**  
   - Ensure that all date columns are correctly formatted as dates. If the dates are stored as text, use **Text to Columns** or **DATEVALUE** to convert them to proper date formats.

---

#### 5. **Task 3: Reporting at Company Level**
---

**Objective**: Generate a summary report showing company-level performance regarding complaints.

##### Steps:

1. **Company-wise Complaints**  
   - Create a summary table showing the total number of complaints per company using a **Pivot Table**.
   - Sort the table by the number of complaints in descending order.

2. **Timely Response**  
   - Calculate the percentage of complaints that did not receive a timely response using `COUNTIF` and `COUNTA`.

3. **Disputed Complaints**  
   - Count the number of disputed complaints and calculate the percentage for each company.

4. **Average Delay in Days**  
   - Calculate the average resolution time for complaints using the `AVERAGEIF` function.

---

#### 6. **Task 4: Reporting and Visualization**
---

**Objective**: Generate visual reports and analyze trends in complaints.

##### Steps:

1. **Top 5 Companies with Most Complaints**  
   - Use a **Pivot Table** to group by company and count complaints. Display the top 5 companies with the highest number of complaints.

2. **Top 5 Complaint Issues**  
   - Create a report showing the top 5 issues by complaint count using a **Pivot Table**.

3. **Monthly Complaint Trends**  
   - Create a **Line Chart** or **Area Chart** to visualize the monthly trends of complaints. Group the data by month and display the trends over time.

---

#### 7. **Task 5: Dashboard Creation**
---

**Objective**: Create an interactive dashboard displaying key performance indicators (KPIs) and trends for consumer complaints.

##### Steps:

1. **KPIs and YoY Change**  
   - Display KPIs like total complaints, complaints with timely responses, and average resolution time, along with the Year-over-Year (YoY) change in these numbers.

2. **Proportions by Product and Channel**  
   - Show the proportion of complaints by different products and channels using pie or bar charts.

3. **Priority Complaints**  
   - Display which complaints should be prioritized based on urgency, using conditional formatting or bar charts.

4. **Monthly Complaint Trends**  
   - Create a **Line Chart** or **Area Chart** to show the monthly complaint trends.

---

#### 8. **Data Files**
---

The project contains the following data files:

- `Consumer_Complaints.xlsx`: Contains the raw complaints data, including complaint issues, complaint status, dates, and company details.
- `State_Code_Name.xlsx`: Contains state codes and state names, which are used to map the state codes in the `Consumer_Complaints` dataset.

Ensure that the data is correctly formatted and cleaned before performing any analysis.

---

#### 9. **Tools and Techniques Used**
---

- **Excel Functions**:
  - `VLOOKUP`, `INDEX MATCH`, `COUNTIF`, `AVERAGEIF`, `DATEDIF`, `YEAR()`, `MONTH()`, `IF()`, `CHOOSE()`
- **Pivot Tables**: For summarizing data at different levels (company, issue, state).
- **Charts**: Line charts, bar charts, area charts for visualizing trends.
- **Power Query**: For importing and transforming JSON data into tabular form.
- **Conditional Formatting**: For identifying high-priority complaints.
- **Text to Columns**: To clean and convert date formats.

---

#### 10. **Inferences and Key Takeaways**
---

After completing the analysis, you may draw conclusions such as:

- **Top Performing Companies**: Identify which companies are handling complaints more efficiently based on response times and dispute rates.
- **Trends**: Understand seasonal or issue-based trends in complaints.
- **Actionable Insights**: Provide actionable insights for customer support teams, such as areas where improvement is needed or where urgent complaints should be prioritized.

<img width="701" alt="Dashboard" src="https://github.com/user-attachments/assets/e694c07f-17b4-472f-a89a-935901b47f54" />
<img width="701" alt="Dashboard2" src="https://github.com/user-attachments/assets/d862d17d-cdb0-41e5-90aa-ade68c0a7745" />
<img width="701" alt="Dashboard3" src="https://github.com/user-attachments/assets/9b6b1a7d-24d8-44c4-939d-783e78ba23a1" />

