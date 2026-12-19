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
### 7. Extracting Month Names
Created a new column named Month using the Visit Date column.
Applied the following Excel formula to extract the full month name:
=TEXT(B2,"mmmm")

This formula converts date values into month names such as January, February, and March.

The new column supports monthly comparisons and the identification of seasonal patterns in patient visits.

### 8. Creating Age Categories
Created a new column named Age Category to classify patients into different age groups.
Used the following Excel formula:
=IFS(C2<18,"Children",C2<=29,"Young Adults",C2<=44,"Adults",C2<=59,"Middle-Aged Adults",TRUE,"Senior Citizens")

The age groups were categorized as follows:

Age Range	Age Category
0–17	Children
18–29	Young Adults
30–44	Adults
45–59	Middle-Aged Adults
60+	Senior Citizens

This categorization helps analyze patient distribution and healthcare requirements across different age groups.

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
