import React, { useState } from 'react';
import NamingConfig from '../config/NamingConfig';
import DashboardStats from '../config/DashboardStats';
import ResultTable from '../preview/ResultTable';
import { getRenderRows, calculateStats } from '../../utils/dataTransform';
import { exportPostmanReport } from '../../utils/excelExport';

function PostmanReport({ jsonData, nameOption, customFileName, onNameOptionChange, onCustomFileNameChange }) {
  const [activeTab, setActiveTab] = useState("config");

  const stats = calculateStats(jsonData);
  const tableRows = getRenderRows(jsonData);

  const handleExport = () => {
    let finalName = "";
    if (nameOption === "custom" && customFileName.trim() !== "") {
      finalName = customFileName.trim().replace(/[/\\?%*:|"<>]/g, "-");
    } else {
      finalName = `Bao_Cao_Automation_Postman_${jsonData.name || "API"}_${new Date().toISOString().slice(0, 10)}`;
    }
    exportPostmanReport(jsonData, finalName);
  };

  return (
    <div className="report-container">
      <div className="tabs-container">
        <button
          className={`tab-btn ${activeTab === "config" ? "active" : ""}`}
          onClick={() => setActiveTab("config")}
        >
          Cấu hình & Dashboard
        </button>
        <button
          className={`tab-btn ${activeTab === "preview" ? "active" : ""}`}
          onClick={() => setActiveTab("preview")}
        >
          Xem bảng kết quả chi tiết
        </button>
      </div>

      {activeTab === "config" && (
        <>
          <NamingConfig
            nameOption={nameOption}
            customFileName={customFileName}
            onNameOptionChange={onNameOptionChange}
            onCustomFileNameChange={onCustomFileNameChange}
          />
          <DashboardStats stats={stats} executionTime={jsonData?.startedAt || jsonData?.timestamp} />
        </>
      )}

      {activeTab === "preview" && <ResultTable rows={tableRows} />}
    </div>
  );
}

export default PostmanReport;