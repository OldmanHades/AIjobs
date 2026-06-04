# AI Impact on Jobs 2030

This project analyzes a dataset of 3,000 job records to explore how AI exposure, automation probability, salary, experience, education, and skill indicators relate to projected job risk by 2030.

## Files

- `AI_Impact_on_Jobs_2030.csv` - source dataset with job-level records.
- `outputs/ai_jobs_dashboard/AI_Jobs_2030_Dashboard.xlsx` - Excel dashboard workbook with charts, filters, and exploration tabs.
- `analysis_build/build_dashboard.mjs` - dashboard build script used to generate the workbook.

## Dashboard Tabs

- `Dashboard` - executive summary with headline KPIs, risk category breakdowns, top automation-risk roles, and education-level charts.
- `Risk Detail` - comparison of high, medium, and low automation-risk groups, including education-level slices.
- `Job Explorer` - filterable role-level summary table with automation probability, salary, AI exposure, growth factor, and risk shares.
- `Education` - education-level breakdowns across record count, salary, experience, AI exposure, and automation probability.
- `Skills` - average synthetic skill scores overall and by risk category.
- `Notes` - key takeaways and data dictionary.
- `Raw Data` - complete source data formatted as an Excel table for filtering and sorting.

## Key Findings

- The dataset contains 3,000 complete records with no missing values.
- Risk is concentrated in the middle: medium-risk jobs make up about half the dataset, while high-risk and low-risk jobs each account for about one quarter.
- Automation probability is the main driver of risk category. High-risk roles average about 83% automation probability, compared with about 18% for low-risk roles.
- Salary, years of experience, AI exposure, and education level have very weak correlation with automation probability in this dataset.
- The highest average automation-risk roles include Retail Worker, Security Guard, Construction Worker, Customer Support, and Truck Driver.
- The lowest average automation-risk roles include AI Engineer, Research Scientist, Nurse, Teacher, and Doctor.

## How to Use

Open `outputs/ai_jobs_dashboard/AI_Jobs_2030_Dashboard.xlsx` in Excel or a compatible spreadsheet viewer. Start with the `Dashboard` tab, then use `Job Explorer` and `Raw Data` to filter by role, education level, risk category, or numeric indicators.

## Dataset Columns

- `Job_Title` - job role name.
- `Average_Salary` - annual salary in dollars.
- `Years_Experience` - years of work experience.
- `Education_Level` - highest education level listed for the record.
- `AI_Exposure_Index` - 0 to 1 score indicating exposure to AI-enabled change.
- `Tech_Growth_Factor` - growth factor associated with the role or technical context.
- `Automation_Probability_2030` - projected automation probability by 2030.
- `Risk_Category` - Low, Medium, or High automation-risk category.
- `Skill_1` to `Skill_10` - synthetic skill indicator scores from 0 to 1.
