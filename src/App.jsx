import React, { useState } from 'react';
import * as XLSX from 'xlsx';
import { Upload, FileText, Printer, AlertCircle } from 'lucide-react';
import './App.css';

function App() {
  const [employees, setEmployees] = useState([]);
  const [fileName, setFileName] = useState('');
  const [error, setError] = useState('');

  const handleFileUpload = (e) => {
    const file = e.target.files[0];
    if (!file) return;

    setFileName(file.name);
    setError('');

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const bstr = evt.target.result;
        const wb = XLSX.read(bstr, { type: 'binary' });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const data = XLSX.utils.sheet_to_json(ws);

        if (data.length === 0) {
          setError('The uploaded Excel file is empty.');
          return;
        }

        // Group by EmailID
        const grouped = {};
        data.forEach(row => {
          // Normalize keys to handle case-sensitivity or whitespace in Excel headers
          const getVal = (keyStr) => {
            const key = Object.keys(row).find(k => k.trim().toLowerCase() === keyStr.toLowerCase());
            return key ? row[key] : '';
          };

          const email = getVal('EmailID') || getVal('Email ID') || getVal('Email');
          const name = getVal('Emp name') || getVal('Employee Name') || getVal('Name');
          const path = getVal('Learning path') || getVal('Learning Path');
          const skill = getVal('skills') || getVal('Skill');
          const startQ = getVal('Start Quarter');
          const endQ = getVal('End Quarter');
          const instructor = getVal('Instructor');

          if (!email) return; // Skip rows without email

          if (!grouped[email]) {
            grouped[email] = {
              name,
              email,
              learningPath: path,
              courses: []
            };
          }

          grouped[email].courses.push({
            skill,
            startQ,
            endQ,
            instructor
          });
        });

        const empList = Object.values(grouped);
        if (empList.length === 0) {
          setError('Could not find any valid employee records. Ensure "EmailID" column exists.');
        } else {
          setEmployees(empList);
        }
      } catch (err) {
        setError('Error reading the Excel file. Please make sure it is a valid format.');
        console.error(err);
      }
    };
    reader.readAsBinaryString(file);
  };

  const handlePrint = () => {
    window.print();
  };

  return (
    <div className="app-container">
      {/* Non-printable Header / Upload Area */}
      <div className="no-print header-section">
        <div className="header-content">
          <div className="app-branding">
            <div className="logo-icon">
              <FileText size={32} />
            </div>
            <h1>IDP Maker</h1>
          </div>
          <p className="subtitle">Upload employee learning data to generate beautifully formatted Individual Development Plans.</p>
          
          <div className="upload-box">
            <input 
              type="file" 
              id="file-upload" 
              accept=".xlsx, .xls" 
              onChange={handleFileUpload} 
            />
            <label htmlFor="file-upload" className="upload-label">
              <Upload size={36} className="upload-icon" />
              <span className="upload-text">
                {fileName ? fileName : "Drag & Drop or Click to Upload Excel File"}
              </span>
              <span className="upload-hint">Supports .xlsx and .xls</span>
            </label>
          </div>

          {error && (
            <div className="error-message">
              <AlertCircle size={20} />
              <span>{error}</span>
            </div>
          )}

          {employees.length > 0 && (
            <div className="action-buttons">
              <button className="btn-primary" onClick={handlePrint}>
                <Printer size={20} />
                Generate & Print PDFs
              </button>
            </div>
          )}
        </div>
      </div>

      {/* Printable Area */}
      <div className="print-container">
        {employees.map((emp, index) => (
          <div key={emp.email} className="idp-page">
            <div className="idp-header">
              <div className="idp-header-left">
                <div className="header-title">Individual Development Plan</div>
                <div className="emp-details">
                  <div className="detail-item">
                    <span className="detail-label">Employee Name</span>
                    <span className="detail-value">{emp.name}</span>
                  </div>
                  <div className="detail-item">
                    <span className="detail-label">Email ID</span>
                    <span className="detail-value">{emp.email}</span>
                  </div>
                  <div className="detail-item">
                    <span className="detail-label">Learning Path</span>
                    <span className="detail-value">{emp.learningPath}</span>
                  </div>
                </div>
              </div>
              <div className="idp-header-right">
                <div className="corporate-badge">
                  <span className="corporate-text">CONFIDENTIAL</span>
                </div>
              </div>
            </div>

            <div className="idp-body">
              <h3 className="section-title">Assigned Curriculums & Skills</h3>
              <table className="idp-table">
                <thead>
                  <tr>
                    <th>Skill / Topic</th>
                    <th>Start Quarter</th>
                    <th>End Quarter</th>
                    <th>Instructor</th>
                  </tr>
                </thead>
                <tbody>
                  {emp.courses.map((course, idx) => {
                    return (
                      <tr key={idx}>
                        <td className="fw-semibold">{course.skill || 'N/A'}</td>
                        <td>
                          <span className="badge">{course.startQ || 'N/A'}</span>
                        </td>
                        <td>
                          <span className="badge">{course.endQ || 'N/A'}</span>
                        </td>
                        <td>{course.instructor || 'N/A'}</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            <div className="idp-footer">
              <div className="footer-line"></div>
              <div className="footer-content">
                <p>Generated via IDP Maker • {new Date().toLocaleDateString()}</p>
                <p className="page-num">Page 1 of 1</p>
              </div>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

export default App;
