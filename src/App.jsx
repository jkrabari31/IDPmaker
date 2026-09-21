import React, { useState } from 'react';
import * as XLSX from 'xlsx';
import { Upload, FileText, Printer, AlertCircle, Download, Archive } from 'lucide-react';
import html2canvas from 'html2canvas';
import { jsPDF } from 'jspdf/dist/jspdf.umd.min.js';
import JSZip from 'jszip';
import logo2Img from './assets/logo2.png';
import './App.css';

function App() {
  const [employees, setEmployees] = useState([]);
  const [fileName, setFileName] = useState('');
  const [error, setError] = useState('');
  const [isDownloading, setIsDownloading] = useState(false);
  const [downloadType, setDownloadType] = useState('');
  const [downloadProgress, setDownloadProgress] = useState('');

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
          const team = getVal('team') || getVal('Team') || getVal('Team Name') || getVal('Department') || getVal('BU');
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
              team,
              learningPath: path,
              courses: []
            };
          } else if (!grouped[email].team && team) {
            grouped[email].team = team;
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

  const handleDownloadPDF = async () => {
    const pageElements = document.querySelectorAll('.idp-page');
    if (!pageElements || pageElements.length === 0) return;

    setIsDownloading(true);
    setDownloadType('pdf');
    setDownloadProgress(`Preparing 0 of ${pageElements.length}...`);

    try {
      const pdf = new jsPDF({
        orientation: 'portrait',
        unit: 'mm',
        format: 'a4'
      });

      const total = pageElements.length;

      for (let i = 0; i < total; i++) {
        const pageEl = pageElements[i];
        setDownloadProgress(`Rendering page ${i + 1} of ${total}...`);

        // Give browser a frame to update progress text
        await new Promise(r => setTimeout(r, 10));

        const canvas = await html2canvas(pageEl, {
          scale: 2,
          useCORS: true,
          logging: false,
          windowWidth: pageEl.scrollWidth,
          windowHeight: pageEl.scrollHeight
        });

        const imgData = canvas.toDataURL('image/jpeg', 0.95);
        const imgWidth = 210;
        const imgHeight = (canvas.height * imgWidth) / canvas.width;
        const renderHeight = Math.min(imgHeight, 297);

        if (i > 0) {
          pdf.addPage('a4', 'portrait');
        }

        // Fit image preserving exact aspect ratio (no vertical distortion)
        pdf.addImage(imgData, 'JPEG', 0, 0, imgWidth, renderHeight);
      }

      const pdfFileName = fileName
        ? fileName.replace(/\.[^/.]+$/, "") + '_IDPs.pdf'
        : 'Employee_IDPs.pdf';

      setDownloadProgress('Saving PDF file...');
      pdf.save(pdfFileName);
    } catch (err) {
      console.error("PDF download error:", err);
      setError("Error generating PDF download. Try using the Print button instead.");
    } finally {
      setIsDownloading(false);
      setDownloadType('');
      setDownloadProgress('');
    }
  };

  const handleDownloadZIP = async () => {
    const pageElements = document.querySelectorAll('.idp-page');
    if (!pageElements || pageElements.length === 0) return;

    setIsDownloading(true);
    setDownloadType('zip');
    setDownloadProgress(`Preparing 0 of ${pageElements.length}...`);

    try {
      const zip = new JSZip();
      const total = pageElements.length;

      for (let i = 0; i < total; i++) {
        const pageEl = pageElements[i];
        const emp = employees[i];

        setDownloadProgress(`Rendering page ${i + 1} of ${total}...`);

        await new Promise(r => setTimeout(r, 10));

        const canvas = await html2canvas(pageEl, {
          scale: 2,
          useCORS: true,
          logging: false,
          windowWidth: pageEl.scrollWidth,
          windowHeight: pageEl.scrollHeight
        });

        const singlePdf = new jsPDF({
          orientation: 'portrait',
          unit: 'mm',
          format: 'a4'
        });

        const imgData = canvas.toDataURL('image/jpeg', 0.95);
        const imgWidth = 210;
        const imgHeight = (canvas.height * imgWidth) / canvas.width;
        const renderHeight = Math.min(imgHeight, 297);

        singlePdf.addImage(imgData, 'JPEG', 0, 0, imgWidth, renderHeight);
        const pdfBlob = singlePdf.output('blob');

        // Format name: EmployeeName_TeamName.pdf
        const empName = (emp?.name || `Employee_${i + 1}`).trim().replace(/[/\\?%*:|"<>]/g, '');
        const empTeam = (emp?.team || 'General').trim().replace(/[/\\?%*:|"<>]/g, '');
        const individualFileName = `${empName}_${empTeam}.pdf`;

        zip.file(individualFileName, pdfBlob);
      }

      setDownloadProgress('Creating ZIP archive...');
      const zipBlob = await zip.generateAsync({ type: 'blob' });

      const zipFileName = fileName
        ? fileName.replace(/\.[^/.]+$/, "") + '_Individual_IDPs.zip'
        : 'Employee_IDPs_Individual.zip';

      const link = document.createElement('a');
      link.href = URL.createObjectURL(zipBlob);
      link.download = zipFileName;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(link.href);
    } catch (err) {
      console.error("ZIP download error:", err);
      setError("Error generating ZIP file download.");
    } finally {
      setIsDownloading(false);
      setDownloadType('');
      setDownloadProgress('');
    }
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
              <button className="btn-primary" onClick={handlePrint} disabled={isDownloading}>
                <Printer size={20} />
                Generate & Print PDFs
              </button>
              <button className="btn-secondary" onClick={handleDownloadPDF} disabled={isDownloading}>
                <Download size={20} />
                {isDownloading && downloadType === 'pdf' ? (downloadProgress || "Generating PDF...") : "Download Combined PDF"}
              </button>
              <button className="btn-zip" onClick={handleDownloadZIP} disabled={isDownloading}>
                <Archive size={20} />
                {isDownloading && downloadType === 'zip' ? (downloadProgress || "Generating ZIP...") : "Download Individual PDFs (.ZIP)"}
              </button>
            </div>
          )}
        </div>
      </div>

      {/* Printable Area */}
      <div className="print-container">
        {employees.map((emp, index) => {
          const courseCount = emp.courses.length;
          let layoutClass = '';
          if (courseCount > 14) {
            layoutClass = 'ultra-dense-mode';
          } else if (courseCount > 9) {
            layoutClass = 'dense-mode';
          } else if (courseCount > 5) {
            layoutClass = 'compact-mode';
          }

          return (
            <div key={emp.email} className={`idp-page ${layoutClass}`}>
            <div className="idp-header">
              <div className="idp-header-left">
                <div className="header-title">Individual Development Plan 2026-27</div>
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
                <img
                  src={logo2Img}
                  alt="Company Logo"
                  className="corporate-logo"
                  style={{ opacity: 0.5 }}
                />
                {emp.team && (
                  <div className="header-team-text">
                    {emp.team}
                  </div>
                )}
              </div>
            </div>

            <div className="idp-body">
              <h3 className="section-title">Assigned Skills</h3>
              <table className="idp-table">
                <thead>
                  <tr>
                    <th>Skills</th>
                    <th>Start Quarter</th>
                    <th>End Quarter</th>
                    <th>Mentor</th>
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
                {/* <p>Rishabh Software</p> */}
                <p className="page-num">Talent Development</p>
              </div>
            </div>
          </div>
        );
      })}
      </div>
    </div>
  );
}

export default App;
