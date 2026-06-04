import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const sourcePath = path.resolve("../AI_Impact_on_Jobs_2030.csv");
const outputDir = path.resolve("../outputs/ai_jobs_dashboard");
const outputPath = path.join(outputDir, "AI_Jobs_2030_Dashboard.xlsx");

function parseCsv(text) {
  const lines = text.trim().split(/\r?\n/);
  const headers = lines[0].split(",");
  return lines.slice(1).map((line) => {
    const cells = line.split(",");
    const row = {};
    headers.forEach((header, i) => {
      const value = cells[i];
      row[header] = [
        "Average_Salary",
        "Years_Experience",
        "AI_Exposure_Index",
        "Tech_Growth_Factor",
        "Automation_Probability_2030",
        "Skill_1",
        "Skill_2",
        "Skill_3",
        "Skill_4",
        "Skill_5",
        "Skill_6",
        "Skill_7",
        "Skill_8",
        "Skill_9",
        "Skill_10",
      ].includes(header)
        ? Number(value)
        : value;
    });
    return row;
  });
}

function avg(values) {
  return values.reduce((sum, value) => sum + value, 0) / values.length;
}

function median(values) {
  const sorted = [...values].sort((a, b) => a - b);
  const mid = Math.floor(sorted.length / 2);
  return sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
}

function groupBy(rows, key) {
  const map = new Map();
  for (const row of rows) {
    const groupKey = row[key];
    if (!map.has(groupKey)) map.set(groupKey, []);
    map.get(groupKey).push(row);
  }
  return map;
}

function summarize(rows) {
  return {
    jobs: rows.length,
    avgSalary: avg(rows.map((r) => r.Average_Salary)),
    avgExperience: avg(rows.map((r) => r.Years_Experience)),
    avgAI: avg(rows.map((r) => r.AI_Exposure_Index)),
    avgGrowth: avg(rows.map((r) => r.Tech_Growth_Factor)),
    avgAutomation: avg(rows.map((r) => r.Automation_Probability_2030)),
  };
}

function byField(rows, field, order = null) {
  const entries = [...groupBy(rows, field).entries()].map(([name, group]) => ({
    name,
    ...summarize(group),
  }));
  if (order) {
    const orderMap = new Map(order.map((name, index) => [name, index]));
    entries.sort((a, b) => orderMap.get(a.name) - orderMap.get(b.name));
  } else {
    entries.sort((a, b) => b.jobs - a.jobs);
  }
  return entries;
}

function jobSummary(rows) {
  return [...groupBy(rows, "Job_Title").entries()]
    .map(([name, group]) => {
      const counts = Object.fromEntries(["High", "Medium", "Low"].map((risk) => [risk, group.filter((r) => r.Risk_Category === risk).length]));
      return {
        name,
        ...summarize(group),
        highShare: counts.High / group.length,
        mediumShare: counts.Medium / group.length,
        lowShare: counts.Low / group.length,
      };
    })
    .sort((a, b) => b.avgAutomation - a.avgAutomation);
}

function riskEducation(rows) {
  const riskOrder = ["High", "Medium", "Low"];
  const educationOrder = ["High School", "Bachelor's", "Master's", "PhD"];
  const out = [];
  for (const risk of riskOrder) {
    for (const education of educationOrder) {
      const group = rows.filter((r) => r.Risk_Category === risk && r.Education_Level === education);
      out.push({ risk, education, ...summarize(group) });
    }
  }
  return out;
}

function skillSummary(rows) {
  const skills = Array.from({ length: 10 }, (_, i) => `Skill_${i + 1}`);
  return skills.map((skill) => {
    const row = { skill, overall: avg(rows.map((r) => r[skill])) };
    for (const risk of ["High", "Medium", "Low"]) {
      row[risk] = avg(rows.filter((r) => r.Risk_Category === risk).map((r) => r[skill]));
    }
    return row;
  });
}

function corr(rows, a, b) {
  const xs = rows.map((r) => r[a]);
  const ys = rows.map((r) => r[b]);
  const mx = avg(xs);
  const my = avg(ys);
  const numerator = xs.reduce((sum, x, i) => sum + (x - mx) * (ys[i] - my), 0);
  const denX = Math.sqrt(xs.reduce((sum, x) => sum + (x - mx) ** 2, 0));
  const denY = Math.sqrt(ys.reduce((sum, y) => sum + (y - my) ** 2, 0));
  return numerator / (denX * denY);
}

function valuesFromObjects(objects, columns) {
  return [columns.map((c) => c.label), ...objects.map((o) => columns.map((c) => o[c.key]))];
}

function setTitle(sheet, range, title, subtitle = "") {
  sheet.getRange(range).merge();
  sheet.getRange(range).values = [[title]];
  sheet.getRange(range).format = {
    fill: "#17324D",
    font: { color: "#FFFFFF", bold: true, size: 18 },
    horizontalAlignment: "left",
    verticalAlignment: "center",
  };
  if (subtitle) {
    sheet.getRange("A2:J2").merge();
    sheet.getRange("A2").values = [[subtitle]];
    sheet.getRange("A2:J2").format = {
      fill: "#EAF0F5",
      font: { color: "#17324D", italic: true, size: 10 },
      horizontalAlignment: "left",
    };
  }
}

function styleTable(sheet, range, headerFill = "#D9E7F2") {
  const block = sheet.getRange(range);
  block.format = {
    borders: { preset: "inside", style: "thin", color: "#D7DEE6" },
    verticalAlignment: "center",
  };
  block.getRow(0).format = {
    fill: headerFill,
    font: { bold: true, color: "#17324D" },
    horizontalAlignment: "center",
    wrapText: true,
    borders: { preset: "outside", style: "thin", color: "#9FB4C7" },
  };
}

function addChart(sheet, type, sourceRange, targetRange, title, width = 520, height = 270) {
  const chart = sheet.charts.add(type, sheet.getRange(sourceRange), "Auto");
  chart.title.text = title;
  chart.setPosition(sheet.getRange(targetRange));
  chart.width = width;
  chart.height = height;
  chart.hasLegend = true;
  return chart;
}

const csv = await fs.readFile(sourcePath, "utf8");
const rows = parseCsv(csv);
const headers = Object.keys(rows[0]);
const riskOrder = ["High", "Medium", "Low"];
const educationOrder = ["High School", "Bachelor's", "Master's", "PhD"];
const riskRows = byField(rows, "Risk_Category", riskOrder);
const educationRows = byField(rows, "Education_Level", educationOrder);
const jobs = jobSummary(rows);
const riskEduRows = riskEducation(rows);
const skills = skillSummary(rows);

const workbook = Workbook.create();
const dashboard = workbook.worksheets.add("Dashboard");
const riskSheet = workbook.worksheets.add("Risk Detail");
const jobSheet = workbook.worksheets.add("Job Explorer");
const educationSheet = workbook.worksheets.add("Education");
const skillSheet = workbook.worksheets.add("Skills");
const notesSheet = workbook.worksheets.add("Notes");
const rawSheet = workbook.worksheets.add("Raw Data");

for (const sheet of [dashboard, riskSheet, jobSheet, educationSheet, skillSheet, notesSheet, rawSheet]) {
  sheet.showGridlines = false;
}

setTitle(dashboard, "A1:J1", "AI Impact on Jobs 2030 - Dashboard", "Source: AI_Impact_on_Jobs_2030.csv | 3,000 records | all fields complete");
dashboard.getRange("A4:J7").format = { fill: "#F7FAFC", borders: { preset: "outside", style: "thin", color: "#CAD6E0" } };
dashboard.getRange("A4:B4").values = [["Records", rows.length]];
dashboard.getRange("C4:D4").values = [["Distinct job titles", new Set(rows.map((r) => r.Job_Title)).size]];
dashboard.getRange("E4:F4").values = [["Avg automation", avg(rows.map((r) => r.Automation_Probability_2030))]];
dashboard.getRange("G4:H4").values = [["Median salary", median(rows.map((r) => r.Average_Salary))]];
dashboard.getRange("I4:J4").values = [["High-risk share", riskRows.find((r) => r.name === "High").jobs / rows.length]];
dashboard.getRange("A6:B6").values = [["Automation-salary corr.", corr(rows, "Automation_Probability_2030", "Average_Salary")]];
dashboard.getRange("C6:D6").values = [["Automation-AI exposure corr.", corr(rows, "Automation_Probability_2030", "AI_Exposure_Index")]];
dashboard.getRange("E6:F6").values = [["Avg tech growth", avg(rows.map((r) => r.Tech_Growth_Factor))]];
dashboard.getRange("G6:H6").values = [["Avg experience", avg(rows.map((r) => r.Years_Experience))]];
dashboard.getRange("I6:J6").values = [["Low-risk share", riskRows.find((r) => r.name === "Low").jobs / rows.length]];
dashboard.getRange("B4:J6").format.numberFormat = [["#,##0", "", "", "", "", "", "", "", ""], ["", "", "", "", "", "", "", "", ""]];
dashboard.getRange("B4").format.numberFormat = "#,##0";
dashboard.getRange("D4").format.numberFormat = "#,##0";
dashboard.getRange("F4").format.numberFormat = "0.0%";
dashboard.getRange("H4").format.numberFormat = "$#,##0";
dashboard.getRange("J4").format.numberFormat = "0.0%";
dashboard.getRange("B6:D6").format.numberFormat = "0.000";
dashboard.getRange("F6").format.numberFormat = "0.00";
dashboard.getRange("H6").format.numberFormat = "0.0";
dashboard.getRange("J6").format.numberFormat = "0.0%";
dashboard.getRange("A4:J6").format.font = { bold: true, color: "#17324D" };

dashboard.getRange("A9:F12").values = valuesFromObjects(riskRows, [
  { key: "name", label: "Risk Category" },
  { key: "jobs", label: "Records" },
  { key: "avgAutomation", label: "Avg Automation" },
  { key: "avgSalary", label: "Avg Salary" },
  { key: "avgAI", label: "Avg AI Exposure" },
  { key: "avgGrowth", label: "Avg Tech Growth" },
]);
styleTable(dashboard, "A9:F12");
dashboard.getRange("B10:B12").format.numberFormat = "#,##0";
dashboard.getRange("C10:C12").format.numberFormat = "0.0%";
dashboard.getRange("D10:D12").format.numberFormat = "$#,##0";
dashboard.getRange("E10:F12").format.numberFormat = "0.00";

const topHigh = jobs.slice(0, 8);
dashboard.getRange("A15:F23").values = valuesFromObjects(topHigh, [
  { key: "name", label: "Highest Avg Automation Roles" },
  { key: "jobs", label: "Records" },
  { key: "avgAutomation", label: "Avg Automation" },
  { key: "highShare", label: "High Share" },
  { key: "avgSalary", label: "Avg Salary" },
  { key: "avgGrowth", label: "Avg Growth" },
]);
styleTable(dashboard, "A15:F23", "#F4D8D8");
dashboard.getRange("C16:D23").format.numberFormat = "0.0%";
dashboard.getRange("E16:E23").format.numberFormat = "$#,##0";
dashboard.getRange("F16:F23").format.numberFormat = "0.00";
addChart(dashboard, "ColumnClustered", "A9:C12", "H9:J23", "Risk Category Distribution and Automation", 440, 315);

const eduChartStart = 27;
dashboard.getRange(`A${eduChartStart}:C${eduChartStart + educationRows.length}`).values = valuesFromObjects(educationRows, [
  { key: "name", label: "Education Level" },
  { key: "jobs", label: "Records" },
  { key: "avgAutomation", label: "Avg Automation" },
]);
styleTable(dashboard, `A${eduChartStart}:C${eduChartStart + educationRows.length}`, "#E0ECD9");
dashboard.getRange(`C${eduChartStart + 1}:C${eduChartStart + educationRows.length}`).format.numberFormat = "0.0%";
addChart(dashboard, "ColumnClustered", `A${eduChartStart}:C${eduChartStart + educationRows.length}`, `E${eduChartStart}:J${eduChartStart + 12}`, "Education Mix and Automation", 650, 285);

setTitle(riskSheet, "A1:I1", "Risk Detail", "Use this tab to compare risk categories and education slices.");
riskSheet.getRange("A4:G7").values = valuesFromObjects(riskRows, [
  { key: "name", label: "Risk Category" },
  { key: "jobs", label: "Records" },
  { key: "avgSalary", label: "Avg Salary" },
  { key: "avgExperience", label: "Avg Experience" },
  { key: "avgAI", label: "Avg AI Exposure" },
  { key: "avgGrowth", label: "Avg Tech Growth" },
  { key: "avgAutomation", label: "Avg Automation" },
]);
styleTable(riskSheet, "A4:G7");
riskSheet.getRange("C5:C7").format.numberFormat = "$#,##0";
riskSheet.getRange("D5:F7").format.numberFormat = "0.00";
riskSheet.getRange("G5:G7").format.numberFormat = "0.0%";
riskSheet.getRange("A10:H22").values = valuesFromObjects(riskEduRows, [
  { key: "risk", label: "Risk Category" },
  { key: "education", label: "Education Level" },
  { key: "jobs", label: "Records" },
  { key: "avgSalary", label: "Avg Salary" },
  { key: "avgExperience", label: "Avg Experience" },
  { key: "avgAI", label: "Avg AI Exposure" },
  { key: "avgGrowth", label: "Avg Tech Growth" },
  { key: "avgAutomation", label: "Avg Automation" },
]);
styleTable(riskSheet, "A10:H22");
riskSheet.getRange("D11:D22").format.numberFormat = "$#,##0";
riskSheet.getRange("E11:G22").format.numberFormat = "0.00";
riskSheet.getRange("H11:H22").format.numberFormat = "0.0%";
addChart(riskSheet, "ColumnClustered", "A4:G7", "J4:P18", "Risk Profiles", 650, 330);

setTitle(jobSheet, "A1:I1", "Job Explorer", "Sort and filter the table to compare role-level automation exposure, salary, and risk mix.");
jobSheet.getRange(`A4:I${4 + jobs.length}`).values = valuesFromObjects(jobs, [
  { key: "name", label: "Job Title" },
  { key: "jobs", label: "Records" },
  { key: "avgAutomation", label: "Avg Automation" },
  { key: "highShare", label: "High Share" },
  { key: "mediumShare", label: "Medium Share" },
  { key: "lowShare", label: "Low Share" },
  { key: "avgSalary", label: "Avg Salary" },
  { key: "avgAI", label: "Avg AI Exposure" },
  { key: "avgGrowth", label: "Avg Tech Growth" },
]);
styleTable(jobSheet, `A4:I${4 + jobs.length}`);
jobSheet.tables.add(`A4:I${4 + jobs.length}`, true).name = "JobExplorer";
jobSheet.freezePanes.freezeRows(4);
jobSheet.getRange(`C5:F${4 + jobs.length}`).format.numberFormat = "0.0%";
jobSheet.getRange(`G5:G${4 + jobs.length}`).format.numberFormat = "$#,##0";
jobSheet.getRange(`H5:I${4 + jobs.length}`).format.numberFormat = "0.00";
jobSheet.getRange(`C5:C${4 + jobs.length}`).conditionalFormats.add("colorScale", {
  criteria: [
    { type: "lowestValue", color: "#DCECCF" },
    { type: "percentile", value: 50, color: "#F6E6A8" },
    { type: "highestValue", color: "#E8A5A5" },
  ],
});
addChart(jobSheet, "BarClustered", `A4:C${Math.min(14, 4 + jobs.length)}`, "K4:P20", "Highest Automation Roles", 650, 360);

setTitle(educationSheet, "A1:G1", "Education Breakdown", "Education levels are evenly represented; automation differences are small across education groups.");
educationSheet.getRange("A4:F8").values = valuesFromObjects(educationRows, [
  { key: "name", label: "Education Level" },
  { key: "jobs", label: "Records" },
  { key: "avgSalary", label: "Avg Salary" },
  { key: "avgExperience", label: "Avg Experience" },
  { key: "avgAI", label: "Avg AI Exposure" },
  { key: "avgAutomation", label: "Avg Automation" },
]);
styleTable(educationSheet, "A4:F8", "#E0ECD9");
educationSheet.getRange("C5:C8").format.numberFormat = "$#,##0";
educationSheet.getRange("D5:E8").format.numberFormat = "0.00";
educationSheet.getRange("F5:F8").format.numberFormat = "0.0%";
addChart(educationSheet, "ColumnClustered", "A4:F8", "H4:N19", "Education Summary", 660, 345);

setTitle(skillSheet, "A1:F1", "Skill Breakdown", "Scores are synthetic skill indicators; compare averages by risk category.");
skillSheet.getRange("A4:E14").values = valuesFromObjects(skills, [
  { key: "skill", label: "Skill" },
  { key: "overall", label: "Overall Avg" },
  { key: "High", label: "High Risk Avg" },
  { key: "Medium", label: "Medium Risk Avg" },
  { key: "Low", label: "Low Risk Avg" },
]);
styleTable(skillSheet, "A4:E14", "#DDE8EF");
skillSheet.getRange("B5:E14").format.numberFormat = "0.00";
skillSheet.getRange("B5:E14").conditionalFormats.add("colorScale", {
  criteria: [
    { type: "lowestValue", color: "#EFF6FF" },
    { type: "percentile", value: 50, color: "#D7E7F2" },
    { type: "highestValue", color: "#6EA3C4" },
  ],
});
addChart(skillSheet, "ColumnClustered", "A4:E14", "G4:N20", "Skill Score Averages by Risk", 760, 380);

setTitle(notesSheet, "A1:H1", "Overview and Data Dictionary", "Narrative takeaways and field definitions.");
notesSheet.getRange("A4:B13").values = [
  ["Takeaway", "Detail"],
  ["Risk split", "Medium-risk records make up about half of the dataset, with high and low risk each close to one quarter."],
  ["Automation pattern", "Risk category is driven primarily by automation probability; high-risk roles average about 83% automation probability versus about 18% for low-risk roles."],
  ["Salary relationship", "Salary has almost no relationship with automation probability in this dataset; the correlation is slightly negative and near zero."],
  ["Education relationship", "Education groups are similarly distributed and show only small differences in automation probability."],
  ["AI exposure relationship", "AI exposure is not strongly correlated with automation probability here, which means exposure and replacement risk are distinct fields in the dataset."],
  ["Highest automation roles", "Retail Worker, Security Guard, Construction Worker, Customer Support, and Truck Driver have the highest average automation probability."],
  ["Lowest automation roles", "AI Engineer, Research Scientist, Nurse, Teacher, and Doctor have the lowest average automation probability."],
  ["Explore", "Use Job Explorer and Raw Data filters to drill into specific roles, education levels, and risk categories."],
  ["Source", "AI_Impact_on_Jobs_2030.csv"],
];
styleTable(notesSheet, "A4:B13", "#D9E7F2");
notesSheet.getRange("A16:B25").values = [
  ["Field", "Definition"],
  ["Average_Salary", "Annual salary in dollars."],
  ["Years_Experience", "Years of work experience for the record."],
  ["Education_Level", "Highest education level listed for the record."],
  ["AI_Exposure_Index", "0 to 1 score indicating exposure to AI-enabled change."],
  ["Tech_Growth_Factor", "Growth factor associated with the role or technical context."],
  ["Automation_Probability_2030", "0 to 1 probability estimate of automation by 2030."],
  ["Risk_Category", "Low, Medium, or High automation risk category."],
  ["Skill_1 to Skill_10", "Synthetic skill indicator scores from 0 to 1."],
  ["Job_Title", "Role name."],
];
styleTable(notesSheet, "A16:B25", "#E0ECD9");
notesSheet.getRange("B4:B25").format.wrapText = true;

rawSheet.getRange(`A1:R${rows.length + 1}`).values = [headers, ...rows.map((row) => headers.map((header) => row[header]))];
styleTable(rawSheet, `A1:R${rows.length + 1}`);
rawSheet.tables.add(`A1:R${rows.length + 1}`, true).name = "RawAIJobs";
rawSheet.freezePanes.freezeRows(1);
rawSheet.getRange(`B2:B${rows.length + 1}`).format.numberFormat = "$#,##0";
rawSheet.getRange(`C2:C${rows.length + 1}`).format.numberFormat = "0";
rawSheet.getRange(`E2:G${rows.length + 1}`).format.numberFormat = "0.00";
rawSheet.getRange(`I2:R${rows.length + 1}`).format.numberFormat = "0.00";
rawSheet.getRange(`G2:G${rows.length + 1}`).conditionalFormats.add("colorScale", {
  criteria: [
    { type: "lowestValue", color: "#DCECCF" },
    { type: "percentile", value: 50, color: "#F6E6A8" },
    { type: "highestValue", color: "#E8A5A5" },
  ],
});

for (const sheet of [dashboard, riskSheet, jobSheet, educationSheet, skillSheet, notesSheet, rawSheet]) {
  sheet.getUsedRange().format.font = { name: "Aptos", size: 10, color: "#243746" };
  sheet.getUsedRange().format.autofitColumns();
  sheet.getUsedRange().format.autofitRows();
}

dashboard.getRange("A1:J1").format.font = { name: "Aptos Display", color: "#FFFFFF", bold: true, size: 18 };
riskSheet.getRange("A1:I1").format.font = { name: "Aptos Display", color: "#FFFFFF", bold: true, size: 18 };
jobSheet.getRange("A1:I1").format.font = { name: "Aptos Display", color: "#FFFFFF", bold: true, size: 18 };
educationSheet.getRange("A1:G1").format.font = { name: "Aptos Display", color: "#FFFFFF", bold: true, size: 18 };
skillSheet.getRange("A1:F1").format.font = { name: "Aptos Display", color: "#FFFFFF", bold: true, size: 18 };
notesSheet.getRange("A1:H1").format.font = { name: "Aptos Display", color: "#FFFFFF", bold: true, size: 18 };

await fs.mkdir(outputDir, { recursive: true });

for (const check of [
  ["Dashboard", "A1:J40"],
  ["Risk Detail", "A1:P25"],
  ["Job Explorer", "A1:P25"],
  ["Education", "A1:N20"],
  ["Skills", "A1:N22"],
  ["Notes", "A1:H27"],
  ["Raw Data", "A1:R30"],
]) {
  await workbook.render({ sheetName: check[0], range: check[1], scale: 1 });
}

const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 300 },
  summary: "final formula error scan",
});
if (errors.ndjson.trim()) {
  console.log(errors.ndjson);
}

const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outputPath);
console.log(outputPath);
