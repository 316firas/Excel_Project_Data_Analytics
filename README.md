# Excel Salary Dashboard

![Salary Dashboard Screenshot](Excel_Dashboard.png)

## Introduction  
This Excel Salary Dashboard was created to analyze and visualize salary trends across data-related job roles. The goal of this project is to help job seekers and analysts understand how salaries vary by **job title**, **location**, and **job schedule type**, enabling more informed career and compensation decisions.

This project was built as part of my learning journey in Excel-based data analysis and dashboarding using real-world job market data.

> 🙌 **Shout-out:** This project was inspired by **Luke Barousse** and his Excel course. I followed his walkthrough to build this dashboard while adding my own understanding and implementation. Huge thanks to Luke for creating clear, practical, and industry-relevant content for aspiring analysts.

---

## 📁 Dashboard File  
The final Excel dashboard can be found here:  
**1_Salary_Dashboard.xlsx**

---

## 🧠 Excel Skills Used  

The following Excel skills and features were used in this project:

- 📉 Charts & Data Visualization  
- 🧮 Formulas and Functions  
- ❎ Data Validation  
- 🗂️ Data Cleaning & Organization  

---

## 📊 Dataset Overview  

The dataset used for this project contains real-world data science job information from 2023. It includes detailed information such as:

- 👨‍💼 Job titles  
- 💰 Annual salaries  
- 📍 Job locations (countries)  
- 🛠️ Required skills  
- ⏰ Job schedule types  

This dataset was provided as part of Luke Barousse’s Excel course and serves as a strong foundation for practicing real-world analytics.

---

## 🛠️ Dashboard Build  

### 📉 Median Salary by Job Title (Bar Chart)

- **Excel Feature Used:** Bar chart with formatted salary values  
- **Design Choice:** Horizontal bar chart for easier comparison  
- **Data Organization:** Job titles sorted by descending median salary  
- **Insight:** Senior and engineering roles generally offer higher median salaries compared to analyst roles  

---

### 🗺️ Median Salary by Country (Map Chart)

- **Excel Feature Used:** Excel Map Chart  
- **Design Choice:** Color-coded map for clear regional comparison  
- **Data Representation:** Median salary plotted for each country  
- **Insight:** Highlights global salary differences and high/low paying regions at a glance  

---

## 🧮 Formulas and Functions  

### 💰 Median Salary Calculation

```excel
=MEDIAN(
IF(
    (jobs[job_title_short]=A2)*
    (jobs[job_country]=country)*
    (ISNUMBER(SEARCH(type,jobs[job_schedule_type])))*
    (jobs[salary_year_avg]<>0),
    jobs[salary_year_avg]
)
)### 💰 What This Formula Does

- Filters salaries based on **job title**, **country**, and **schedule type**  
- Excludes missing or zero salary values  
- Uses an **array formula** to return accurate median salaries  

---

### ⏰ Job Schedule Type List

```excel
=FILTER(J2#,(NOT(ISNUMBER(SEARCH("and",J2#))+ISNUMBER(SEARCH(",",J2#))))*(J2#<>0))
```

### ⏰ What This Formula Does

- Generates a clean list of valid job schedule types  
- Removes combined or invalid entries  
- Feeds dropdowns and validation rules  

---

## ❎ Data Validation

Filtered dropdown lists were added for **Job Title**, **Country**, and **Job Schedule Type** to:

- Restrict inputs to valid values  
- Prevent inconsistent or incorrect selections  
- Improve usability and interactivity of the dashboard  

---

## 📌 Conclusion

This Excel Salary Dashboard demonstrates how Excel can be used to analyze real-world job market data and extract meaningful insights. The dashboard allows users to explore how **role, location, and job type** influence compensation in data-related careers.

This project strengthened my skills in **Excel analytics, dashboard design, and business-focused data storytelling**, and serves as a portfolio-ready example of applied data analysis.

---

## **🙏 Acknowledgment**

Special thanks to **Luke Barousse** for the guidance and learning resources that inspired this project. If you're interested in Excel, SQL, or data analytics, I highly recommend checking out his work.

=FILTER(J2#,(NOT(ISNUMBER(SEARCH("and",J2#))+ISNUMBER(SEARCH(",",J2#))))*(J2#<>0))
