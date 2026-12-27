# Healthcare-Data-Analysis-Project
Healthcare data analytics project using Excel for data cleaning and preprocessing, with Power BI dashboards planned to visualize patient trends and hospital resource utilization.
## Dataset Overview

The dataset contains patient-level healthcare records covering the following areas:

Patient Demographics: Age, gender, and age categories.
Medical Information: Disease types and severity levels.
Hospital Admissions: Admission types and length of hospital stay.
Healthcare Resources: Bed availability, ICU occupancy, oxygen consumption, and ventilator requirements.
Time-Based Information: Visit dates, months, seasons, and days of the week.
Department Information: Hospital departments associated with patient visits.
Patient Readmissions: Readmission status within 30 days.

These variables provide opportunities to analyze patient demographics, hospital resource utilization, admission trends, and healthcare service patterns.

## Data Preprocessing

Data cleaning and transformation were performed using Microsoft Excel to improve the accuracy, consistency, and usability of the dataset.

### 1. Removing Invalid Age Records
Identified and removed 2 records where patient age was 0.
These records represented a negligible portion of the overall dataset.
This step was performed to exclude records considered invalid for the project's age-based analysis.
### 2. Removing Duplicate Records
Identified and removed 49 duplicate records.
This helped prevent duplicate entries from affecting the analysis and ensured more accurate record counts.
### 3. Standardizing Column Headers
Replaced underscores (_) with spaces in all column headers.
This improved readability and maintained consistent naming conventions throughout the dataset.
### 4. Handling Missing Categorical Values
Identified blank cells in the Gender and Department columns.
Replaced missing values with "Unknown".
This helped preserve patient records without making assumptions about missing categorical information.
### 5. Standardizing Categorical Values
Replaced "OPD" with "Outpatient" to improve clarity and ease of understanding.
This ensured more consistent terminology within the dataset.
### 6. Formatting Visit Dates
Changed the Visit Date column from General format to Date format.
This standardized the presentation of dates and improved readability for further analysis.

###  7. Extracting Month Names

**Description:**

Created a new column named `Month` using the `Visit Date` column to extract the full month name from each patient's visit date.

**Excel Formula:**

```excel
=TEXT(B2,"mmmm")
```

**Explanation:**

- `B2` refers to the cell containing the patient's visit date.
- `TEXT()` converts the date into a formatted text value.
- `"mmmm"` returns the full month name, such as January, February, or March.

**Purpose:**

This transformation enables:

- Monthly comparisons of patient admissions.
- Identification of seasonal patterns in hospital visits.
- Analysis of healthcare trends across different months.

---

### 8. Creating Age Categories

**Description:**

Created a new column named `Age Category` to classify patients into five age groups based on their recorded age.

**Excel Formula:**

```excel
=IFS(C2<18,"Children",C2<=29,"Young Adults",C2<=44,"Adults",C2<=59,"Middle-Aged Adults",TRUE,"Senior Citizens")
```

**Explanation:**

The `IFS()` function evaluates multiple conditions and assigns an age category based on the patient's age.

**Age Group Classification:**

| Age Range | Age Category |
|:---:|:---|
| 0–17 | Children |
| 18–29 | Young Adults |
| 30–44 | Adults |
| 45–59 | Middle-Aged Adults |
| 60+ | Senior Citizens |

**Purpose:**

This categorization supports:

- Analysis of patient distribution across different age groups.
- Comparison of disease severity among age categories.
- Identification of age-related healthcare requirements.
- Visualization of disease severity distribution by age group in Power BI.

**Dashboard Application:**

The `Age Category` column was used in a **100% Stacked Column Chart** to compare the percentage distribution of disease severity across different age groups.

---
### 9. Handling Missing Oxygen Usage Values
Identified missing values in the Oxygen Units Used column.
Cross-checked these records against the Oxygen Required column to determine the appropriate treatment of missing values.
Where Oxygen Required = "No", blank values in Oxygen Units Used were replaced with 0, indicating no oxygen consumption.
Where Oxygen Required = "Yes", approximately 35 records had missing Oxygen Units Used values.
These missing values were retained as blanks because the actual oxygen consumption was not recorded.
This approach avoided introducing estimated or inaccurate oxygen usage values while preserving the original patient records.

Reason for this approach:

Oxygen Units Used is a numerical variable, and replacing missing values with text such as "Unknown" could affect numerical calculations.

Retaining genuinely missing values as blanks helps maintain data integrity and prevents inaccurate assumptions about oxygen consumption.
# Power BI Dashboard Development
### 1. Data Import and Integration
After completing the initial data preprocessing in Microsoft Excel, the cleaned healthcare dataset was imported into Microsoft Power BI Desktop for further analysis and visualization.

Steps Performed
Imported the preprocessed healthcare dataset from Excel into Power BI.
Used Power Query Editor to inspect the imported data.
Configured the data source connection to the Excel workbook.
Updated the source file path after relocating the original dataset.
Verified that the required columns were available for analysis.
Loaded the transformed dataset into Power BI for dashboard development.

### 2. Data Transformation Using Power Query

Power Query was used to perform additional data cleaning and ensure consistency across categorical variables.

Disease Severity Standardization

During dashboard development, duplicate categories were identified in the Disease Severity column.

These duplicates resulted from inconsistent formatting of category values.

The following transformations were applied:

Selected the Disease Severity column in Power Query Editor.
Applied Trim to remove unnecessary leading and trailing spaces.
Applied Clean to remove non-printable characters.
Standardized category formatting to maintain consistency.
Applied the changes to the Power BI data model.

After cleaning, the Disease Severity column contained four distinct categories:

.Mild
.Moderate
.Severe
.Critical

This ensured that the severity categories were represented consistently in the dashboard.

## 3. DAX Measures and KPI Development

DAX (Data Analysis Expressions) measures were created in Power BI to calculate key healthcare performance indicators.

###  KPI 1: Total Patients

**Description:** Calculates the total number of unique patients in the dataset.

**DAX Measure:**

```dax
Total Patients =
DISTINCTCOUNT(Healthcare[Patient ID])
```

** Dashboard Result: 4,998 Patients**

**Explanation:**
The `DISTINCTCOUNT()` function ensures that patients with multiple visits are counted only once.

---

###  KPI 2: Average Length of Stay

**Description:** Calculates the average number of days patients stayed in the hospital.

**DAX Measure:**

```dax
Average Length of Stay =
AVERAGE(Healthcare[Length of Stay])
```

** Dashboard Result: 5 Days**

**Explanation:**
The `AVERAGE()` function calculates the average hospitalization duration across patient visit records.

---

###  KPI 3: Average Patient Age

**Description:** Calculates the average age recorded across patient visits.

**DAX Measure:**

```dax
Average Patient Age =
AVERAGE(Healthcare[Age])
```

** Dashboard Result: 50 Years**

**Explanation:**
The `AVERAGE()` function calculates the average age of patients based on the recorded visit data.

---

###  KPI 4: Readmission Rate

**Description:** Calculates the percentage of eligible admissions associated with readmission within 30 days.

**DAX Measure:**

```dax
Readmission Rate =
DIVIDE(
    CALCULATE(
        COUNTROWS(Healthcare),
        Healthcare[Readmission Within 30 Days] = "Yes"
    ),
    CALCULATE(
        COUNTROWS(Healthcare),
        Healthcare[Readmission Within 30 Days] IN {"Yes", "No"}
    ),
    0
)
```

** Dashboard Result: 13.83%**

**Explanation:**

- `COUNTROWS()` counts admission records.
- `CALCULATE()` applies the required filter conditions.
- `"Yes"` identifies readmitted admissions.
- `IN {"Yes", "No"}` excludes records with unknown readmission status.
- `DIVIDE()` calculates the readmission proportion.

The final measure was formatted as a percentage in Power BI.
### Oxygen Yes Count

Counts the records where oxygen is required.

```DAX
Oxygen Yes Count =
CALCULATE(
    COUNTROWS('YourTable'),
    'YourTable'[Oxygen Required] = "Yes"
)
```

###  KPI Summary

| KPI | Dashboard Result |
|:---|---:|
|  Total Patients | **4,998** |
| Average Length of Stay | **5 Days** |
|  Average Patient Age | **50 Years** |
|  Readmission Rate | **13.83%** |

---

These cards provide a quick overview of the most important healthcare metrics.
# 4. Dashboard Visualizations

An interactive healthcare analytics dashboard was developed using different Power BI visuals.

## 4.1 KPI Cards

Four Card visuals were created to display:

Total Patients
Average Length of Stay
Average Patient Age
Readmission Rate

These cards provide a quick overview of the most important healthcare metrics.

## 4.2 Disease Severity Distribution by Age Category

Visual Used: 100% Stacked Column Chart

Fields Used:

Field	Column
X-axis	Age Category
Y-axis	Count of Patient ID
Legend	Disease Severity

Purpose:

To analyze how disease severity is distributed across different age categories.

The chart compares the percentage distribution of Mild, Moderate, Severe, and Critical cases within each age group.

Age Categories Analyzed:

Children
Young Adults
Adults
Middle-Aged Adults
Senior Citizens

Key Analytical Objective:

Identify differences in disease severity distribution across age groups.

## 4.3 Disease Type vs Readmission Analysis

Visual Used: Horizontal Bar Chart

Fields Used:

Field	Column
Y-axis	Disease Type
X-axis	Readmission-related metric

Purpose:

To compare readmission patterns across different disease types.

The visualization helps identify diseases associated with a higher number or proportion of readmissions.

Note: The current dashboard screenshot shows an axis ranging approximately from 0 to 400. The exact metric used in this visual should be verified before describing it as a readmission rate. If it represents a count, the chart should be titled accordingly.

## 4.4 Oxygen Requirement by Department

Visual Used: Pie Chart

Fields Used:

Field	Column
Legend	Department
Values	Count of Oxygen Required

Purpose:

To visualize the distribution of oxygen requirement records across hospital departments.

The chart provides an overview of how oxygen-related records are distributed among departments.

Note: A count of the Oxygen Required column may include both Yes and No values. To measure actual oxygen demand, the visual should be filtered to Oxygen Required = "Yes".

# 5. Interactive Season Slicer

A Season slicer was added to make the dashboard interactive.

Season Categories
Autumn
Monsoon
Spring
Summer
Winter
Implementation
Inserted a Slicer visual.
Added the Season column to the slicer field.
Enabled season selection.
Configured the slicer to filter the dashboard visuals.
Functionality

The slicer allows users to analyze healthcare metrics for specific seasons.

When a season is selected, the connected KPI cards and charts update based on the filtered dataset.

This enables seasonal comparisons of:

Patient counts
Average length of stay
Average patient age
Readmission rate
Disease severity
Oxygen requirements
# 6. Dashboard Design and Formatting

The dashboard was designed with a consistent blue-themed layout.

Design Elements

Dashboard Title:

Healthcare Analytics Dashboard

KPI Section:

Four KPI cards were arranged horizontally across the top section of the dashboard.

Chart Section:

The lower section contains:

Disease Severity Distribution by Age Category
Disease Type vs Readmission Analysis
Oxygen Requirement by Department

Interactive Filters:

A Season slicer was positioned on the right side of the dashboard.

Formatting Applied
Dark-blue dashboard background
Rounded corners for visual containers
Consistent card sizes
Large KPI values for readability
White text for contrast
Percentage labels for disease severity distribution
Color-coded disease severity categories
Consistent spacing between visuals

The layout was designed to provide a clear overview of healthcare metrics while allowing users to explore patterns interactively.

# 7. Dashboard Preview

![Healthcare Analytics](Images/Dashboard-Image.png)

The completed dashboard includes:

Four healthcare KPI cards
Disease severity analysis by age category
Disease-specific readmission analysis
Department-wise oxygen requirement visualization
Interactive seasonal filtering

# 8. Key Dashboard Insights

Based on the values visible in the dashboard:

Metric	Result
Total Patients	4,998
Average Length of Stay	5 Days
Average Patient Age	50 Years
Readmission Rate	13.83%
Observations

Patient Demographics

The dashboard shows an average recorded patient age of approximately 50 years.

Hospital Stay

The average length of hospitalization is approximately five days.

Readmissions

The reported readmission rate is 13.83%, based on admissions with recorded Yes/No readmission outcomes.

Disease Severity

The severity distribution chart shows differences in the proportions of severity categories across age groups.

Seasonal Analysis

The interactive Season slicer enables users to explore how healthcare metrics vary across different seasons.

# 9. Tools and Technologies Used
Tool	Purpose
Microsoft Excel	Initial data cleaning and preprocessing
Power BI Desktop	Dashboard development
Power Query	Data transformation and standardization
DAX	KPI calculations
Power BI Slicers	Interactive data filtering
GitHub	Project documentation and portfolio hosting

# 10. Project Outcome

This project demonstrates the process of transforming a healthcare dataset into an interactive analytical dashboard.

The project involved:

Preparing and cleaning healthcare data using Microsoft Excel.
Importing the dataset into Power BI.
Performing additional data transformations using Power Query.
Creating DAX measures to calculate healthcare KPIs.
Developing interactive visualizations to analyze patient demographics, disease severity, readmissions, and oxygen requirements.
Implementing seasonal filtering for interactive analysis.
Designing a structured dashboard with consistent formatting and visual hierarchy.

The final dashboard provides an accessible overview of healthcare data and supports exploratory analysis of patient characteristics, hospital utilization, and readmission patterns.
