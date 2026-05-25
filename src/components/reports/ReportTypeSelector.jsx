import React from "react";

const REPORT_TYPES = {
  POSTMAN: "postman",
  UNIT_TEST: "unit_test",
};

function ReportTypeSelector({ selectedType, onTypeChange }) {
  return (
    <div className="report-type-selector">
      <h3 className="selector-title">Chọn loại báo cáo:</h3>
      <div className="selector-options">
        <button
          className={`selector-btn ${selectedType === REPORT_TYPES.POSTMAN ? "active" : ""}`}
          onClick={() => onTypeChange(REPORT_TYPES.POSTMAN)}
        >
          Xuất báo cáo từ Postman
          <span className="selector-desc">Từ file JSON của Postman Runner</span>
        </button>
        <button
          className={`selector-btn ${selectedType === REPORT_TYPES.UNIT_TEST ? "active" : ""}`}
          onClick={() => onTypeChange(REPORT_TYPES.UNIT_TEST)}
        >
          Báo cáo Postman Collection
          <span className="selector-desc">
            Từ file JSON của Postman Runner(Sắp ra mắt)
          </span>
        </button>
      </div>
    </div>
  );
}

export { REPORT_TYPES };
export default ReportTypeSelector;
