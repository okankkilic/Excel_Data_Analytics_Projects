# Excel Salary Dashboard

![Excel Salary Dashboard](Resources/Images/Salary_Dashboard.gif)

## Introduction

This data jobs salary dashboard was developed to explore salary trends across different data-related job positions and help users compare compensation based on job titles, locations, and employment types.

The project focuses on analyzing real-world data science job information using Microsoft Excel. It provides an interactive way to explore salary distributions and identify differences across various roles and countries.

### Dashboard File

My completed dashboard is available in [Salary_Dashboard.xlsx](Project_1-Dashboard/Salary_Dashboard_Platform.xlsx).

### Excel Skills Used

The following Excel skills and features were utilized throughout this project:

- **📉 Charts and Data Visualization**
- **🧮 Formulas and Functions**
- **❎ Data Validation**
- **📊 Data Analysis**
- **🎛️ Interactive Dashboard Design**

### Data Jobs Dataset

The dataset used for this project contains real-world data science job information from 2023. It includes detailed information on:

- **👨‍💼 Job Titles**
- **💰 Salaries**
- **📍 Locations**
- **🛠️ Skills**

The dataset is included in the repository under the [Resources/Datasets](Resources/Datasets/) folder.

## Dashboard Build

### 📉 Charts

#### 📊 Data Science Job Salaries - Bar Chart

![Salary Dashboard Chart 1](Resources/Images/Salary_Dashboard_Chart1.png)

- 🛠️ **Excel Features:** Created a bar chart with formatted salary values and an optimized layout for clarity.
- 🎨 **Design Choice:** Used a horizontal bar chart to compare median salaries across different job titles.
- 📉 **Data Organization:** Sorted job titles by descending median salary for better readability.
- 💡 **Insights Gained:** The visualization makes it easier to identify salary differences between job roles and highlights higher-paying positions.

#### 🗺️ Country Median Salaries - Map Chart

![Country Median Salaries Map](Resources/Images/Salary_Dashboard_Map.gif)

- 🛠️ **Excel Features:** Used Excel's Map Chart feature to visualize median salaries across countries.
- 🎨 **Design Choice:** Applied color-coded geographical visualization to distinguish salary levels.
- 📊 **Data Representation:** Displayed median salaries for countries with available data.
- 👁️ **Visual Enhancement:** Improved the readability of geographical salary comparisons.
- 💡 **Insights Gained:** Provides a clear overview of global salary differences and geographical trends.

#### 📊 Additional Chart Visualizations

![Salary Dashboard Chart 2](Resources/Images/Salary_Dashboard_Chart2.png)

![Salary Dashboard Chart 3](Resources/Images/Salary_Dashboard_Chart3.png)

### 🧮 Formulas and Functions

#### 💰 Median Salary by Job Title

```excel
=MEDIAN(
IF(
    (jobs[job_title_short]=A2)*
    (jobs[job_country]=country)*
    (ISNUMBER(SEARCH(type,jobs[job_schedule_type])))*
    (jobs[salary_year_avg]<>0),
    jobs[salary_year_avg]
)
)
```

- 🔍 **Multi-Criteria Filtering:** Evaluates job title, country, employment type, and excludes zero salary values.
- 📊 **Array Formula:** Combines `MEDIAN()` and `IF()` functions to calculate median salaries based on multiple conditions.
- 🎯 **Dynamic Analysis:** Returns salary information according to the selected job title, country, and employment type.
- **🔢 Formula Purpose:** Calculates the median annual salary for each job title based on the selected dashboard filters.

**🍽️ Background Table**

![Salary Dashboard Background Table](Resources/Images/Salary_Dashboard_Screen1.png)

**📉 Dashboard Implementation**

![Salary Dashboard Job Type](Resources/Images/Salary_Dashboard_Job_Type.gif)

![Salary Dashboard Job Title Details](Resources/Images/Salary_Dashboard_JobTitle.png)

#### ⏰ Filtered Job Schedule Types

```excel
=FILTER(I2#;(NOT(ISNUMBER(SEARCH("and";I2#))))*(I2#<>0))
```

- 🔍 **Dynamic List Generation:** Uses the `FILTER()` function to exclude entries containing "and" and remove zero values.
- **🔢 Formula Purpose:** Generates a filtered list of job schedule types for use in the dashboard dropdown selections.

**🍽️ Background Table**

![Job Schedule Type Background Table](Resources/Images/Salary_Dashboard_Screen2.png)

**📉 Dashboard Implementation**

![Salary Dashboard Type](Resources/Images/Salary_Dashboard_Type.png)

### ❎ Data Validation

#### 🔍 Filtered Lists

- 🔒 **Interactive Data Validation:** Implemented dropdown lists using Data Validation for the `Job Title`, `Country`, and `Type` selections. This ensures:
  - 🎯 Users can select from predefined options.
  - 🚫 Invalid or inconsistent inputs are prevented.
  - 👥 Dashboard usability and filtering flexibility are improved.
    
![Salary Dashboard Job Title](Resources/Images/Salary_Dashboard_Job_Title.gif)

## Conclusion

This project demonstrates how Microsoft Excel can be used to transform raw job market data into an interactive salary dashboard. By combining formulas, data validation, and visualization techniques, I developed a dashboard that allows users to explore salary trends across different job titles, countries, and employment types.

The project provided practical experience in Excel-based data analysis, dynamic formulas, and interactive dashboard development.
