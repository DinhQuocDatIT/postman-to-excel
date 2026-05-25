import React from 'react';

function NamingConfig({ nameOption, customFileName, onNameOptionChange, onCustomFileNameChange }) {
  return (
    <div className="naming-section">
      <div className="naming-title">Cấu hình tên file Excel xuất ra:</div>
      <div className="options-group">
        <label className="option-label">
          <input
            type="radio"
            name="nameType"
            value="default"
            checked={nameOption === "default"}
            onChange={() => onNameOptionChange("default")}
          />
          Mặc định hệ thống đặt
        </label>
        <label className="option-label">
          <input
            type="radio"
            name="nameType"
            value="custom"
            checked={nameOption === "custom"}
            onChange={() => onNameOptionChange("custom")}
          />
          Đặt tên tùy chỉnh
        </label>
      </div>
      <input
        type="text"
        className="filename-input"
        placeholder="Nhập tên file (không cần thêm đuôi .xlsx)..."
        value={customFileName}
        onChange={(e) => onCustomFileNameChange(e.target.value)}
        disabled={nameOption === "default"}
      />
    </div>
  );
}

export default NamingConfig;