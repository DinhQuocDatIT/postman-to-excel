import React, { useState } from "react";
import Header from "./components/common/Header";
import FileUploader from "./components/common/FileUploader";
import ReportTypeSelector, {
  REPORT_TYPES,
} from "./components/reports/ReportTypeSelector";
import PostmanReport from "./components/reports/PostmanReport";
import UnitTestReport from "./components/reports/UnitTestReport";
import { exportPostmanReport, exportUnitTestReport } from "./utils/excelExport";
import "./App.css";

function App() {
  const [jsonData, setJsonData] = useState(null);
  const [fileName, setFileName] = useState("");
  const [reportType, setReportType] = useState(REPORT_TYPES.POSTMAN);
  const [nameOption, setNameOption] = useState("default");
  const [customFileName, setCustomFileName] = useState("");
  const [activeTab, setActiveTab] = useState("config");

  const handleFileUpload = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    setFileName(file.name);

    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const parsedJson = JSON.parse(event.target.result);
        setJsonData(parsedJson);
        if (parsedJson.name) {
          setCustomFileName(`Bao_Cao_${parsedJson.name}`);
        }
      } catch (error) {
        alert("File không đúng định dạng JSON. Vui lòng kiểm tra lại!");
      }
    };
    reader.readAsText(file);
  };

  // Hàm export Postman Report
  const handleExportPostman = () => {
    if (!jsonData) return;
    let finalName = "";
    if (nameOption === "custom" && customFileName.trim() !== "") {
      finalName = customFileName.trim().replace(/[/\\?%*:|"<>]/g, "-");
    } else {
      finalName = `Bao_Cao_Automation_Postman_${jsonData.name || "API"}_${new Date().toISOString().slice(0, 10)}`;
    }
    exportPostmanReport(jsonData, finalName);
  };

  // Hàm export Unit Test Report
  const handleExportUnitTest = () => {
    if (!jsonData) return;
    let finalName = "";
    if (nameOption === "custom" && customFileName.trim() !== "") {
      finalName = customFileName.trim().replace(/[/\\?%*:|"<>]/g, "-");
    } else {
      finalName = `Unit_Test_Report_${jsonData.name || "API"}_${new Date().toISOString().slice(0, 10)}`;
    }
    exportUnitTestReport(jsonData, finalName);
  };

  const renderReport = () => {
    if (!jsonData) return null;

    switch (reportType) {
      case REPORT_TYPES.POSTMAN:
        return (
          <PostmanReport
            jsonData={jsonData}
            nameOption={nameOption}
            customFileName={customFileName}
            onNameOptionChange={setNameOption}
            onCustomFileNameChange={setCustomFileName}
          />
        );
      case REPORT_TYPES.UNIT_TEST:
        return (
          <UnitTestReport
            jsonData={jsonData}
            nameOption={nameOption}
            customFileName={customFileName}
            onNameOptionChange={setNameOption}
            onCustomFileNameChange={setCustomFileName}
          />
        );
      default:
        return null;
    }
  };

  return (
    <div className="app-container">
      <div className={`app-card ${jsonData ? "wide" : ""}`}>
        <Header />

        <FileUploader fileName={fileName} onFileUpload={handleFileUpload} />

        {jsonData && (
          <>
            <ReportTypeSelector
              selectedType={reportType}
              onTypeChange={setReportType}
            />
            {renderReport()}

            {/* HAI NÚT EXPORT Ở ĐÂY */}
            <div
              className="export-actions-container"
              style={{
                display: "flex",
                gap: "12px",
                justifyContent: "center",
                marginTop: "24px",
              }}
            >
              <button onClick={handleExportPostman} className="btn-export">
                Tải Báo Cáo Chi Tiết
              </button>
              <button onClick={handleExportUnitTest} className="btn-export">
                Tải Báo Cáo Trạng thái Kiểm thử
              </button>
            </div>
          </>
        )}
      </div>
    </div>
  );
}

export default App;
