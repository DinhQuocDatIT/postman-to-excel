import React from 'react';
import NamingConfig from '../config/NamingConfig';
import { exportUnitTestReport } from '../../utils/excelExport';

function UnitTestReport({ jsonData, nameOption, customFileName, onNameOptionChange, onCustomFileNameChange }) {

  const handleExport = () => {
    let finalName = "";
    if (nameOption === "custom" && customFileName.trim() !== "") {
      finalName = customFileName.trim().replace(/[/\\?%*:|"<>]/g, "-");
    } else {
      finalName = `Unit_Test_Report_${jsonData.name || "API"}_${new Date().toISOString().slice(0, 10)}`;
    }
    exportUnitTestReport(jsonData, finalName);
  };

  return (
    <div className="report-container">
      <div className="coming-soon-banner">
        <div className="coming-soon-content">
          <span className="coming-soon-icon">🚀</span>
          <h3>Tính năng đang phát triển</h3>
          <p>Chúng tôi đang làm việc để hỗ trợ định dạng JSON tổng hợp cho Unit Test Report</p>
          <p className="coming-soon-note">Hiện tại bạn có thể tải báo cáo với dữ liệu mẫu</p>
        </div>
      </div>
      
      <NamingConfig
        nameOption={nameOption}
        customFileName={customFileName}
        onNameOptionChange={onNameOptionChange}
        onCustomFileNameChange={onCustomFileNameChange}
      />

      <div className="export-actions-container">
        <button onClick={handleExport} className="btn-export">
          🧪 Tải Unit Test Report (Mẫu)
        </button>
      </div>
    </div>
  );
}

export default UnitTestReport;