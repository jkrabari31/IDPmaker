const XLSX = require('xlsx');
const fs = require('fs');

const data = [
  { "Emp name": "Jk", "Learning path": "Java", "Team Name": "Java Practice", "EmailID": "jk@gmail.com", "skills": "Spring", "Start Quarter": "Q1", "End Quarter": "Q3", "Instructor": "Abc" },
  { "Emp name": "Jk", "Learning path": "Java", "Team Name": "Java Practice", "EmailID": "jk@gmail.com", "skills": "Java", "Start Quarter": "Q1", "End Quarter": "Q3", "Instructor": "Abc" },
  { "Emp name": "Jk", "Learning path": "Java", "Team Name": "Java Practice", "EmailID": "jk@gmail.com", "skills": "SQL", "Start Quarter": "Q1", "End Quarter": "Q4", "Instructor": "Abc" },
  { "Emp name": "Mahesh", "Learning path": "Node", "Team Name": "Frontend & Node Team", "EmailID": "Ms@gmail.com", "skills": "Node", "Start Quarter": "Q1", "End Quarter": "Q3", "Instructor": "Cda" },
  { "Emp name": "Mahesh", "Learning path": "Node", "Team Name": "Frontend & Node Team", "EmailID": "Ms@gmail.com", "skills": "React", "Start Quarter": "Q1", "End Quarter": "Q2", "Instructor": "CDa" },
  { "Emp name": "Sarah", "Learning path": "Python Data Science", "Team Name": "Data Science Practice", "EmailID": "sarah@gmail.com", "skills": "Pandas", "Start Quarter": "Q2", "End Quarter": "Q2", "Instructor": "XYZ" },
  { "Emp name": "Sarah", "Learning path": "Python Data Science", "Team Name": "Data Science Practice", "EmailID": "sarah@gmail.com", "skills": "Scikit-Learn", "Start Quarter": "Q3", "End Quarter": "Q4", "Instructor": "XYZ" }
];

const wb = XLSX.utils.book_new();
const ws = XLSX.utils.json_to_sheet(data);
XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
XLSX.writeFile(wb, "Sample_IDP_Data.xlsx");
console.log("Sample Excel created!");
