import React, { useState } from "react";
import ExcelJS from "exceljs";
import { saveAs } from "file-saver";
import "./App.css";

function App() {
  const [jsonData, setJsonData] = useState(null);
  const [fileName, setFileName] = useState("");
  const [nameOption, setNameOption] = useState("default");
  const [customFileName, setCustomFileName] = useState("");

  // State quản lý tab hiện tại: "config" hoặc "preview"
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

  const formatDate = (isoString) => {
    if (!isoString) return "N/A";
    try {
      const date = new Date(isoString);
      const pad = (num) => String(num).padStart(2, "0");
      const day = pad(date.getDate());
      const month = pad(date.getMonth() + 1);
      const year = date.getFullYear();
      const hours = pad(date.getHours());
      const minutes = pad(date.getMinutes());
      const seconds = pad(date.getSeconds());
      return `${day}/${month}/${year} - ${hours}:${minutes}:${seconds}`;
    } catch (e) {
      return isoString;
    }
  };

  const totalPass = jsonData?.totalPass || 0;
  const totalFail = jsonData?.totalFail || 0;
  const totalTests = totalPass + totalFail;
  const passRate = totalTests > 0 ? totalPass / totalTests : 0;
  const totalRequests = jsonData?.results ? jsonData.results.length : 0;
  const executionTime = jsonData
    ? formatDate(jsonData.startedAt || jsonData.timestamp)
    : "";

  const radius = 50;
  const circumference = 2 * Math.PI * radius;
  const strokeDashoffset = circumference - passRate * circumference;

  // --- HÀM BIẾN ĐỔI DATA PHỤC VỤ RENDER TABLE GỘP DÒNG (ROWSPAN) TỰ ĐỘNG ---
  const getRenderRows = () => {
    if (!jsonData || !jsonData.results) return [];
    const rows = [];

    jsonData.results.forEach((req) => {
      const reqName = req.name || "N/A";
      const url = req.url || "N/A";
      const code = req.responseCode
        ? `${req.responseCode.code} ${req.responseCode.name}`
        : "N/A";
      const time = req.time || 0;
      const method =
        jsonData.collection && jsonData.collection.requests
          ? jsonData.collection.requests.find((r) => r.id === req.id)?.method ||
            "POST"
          : "POST";

      const testCounts = req.testPassFailCounts || {};
      const testNames = Object.keys(testCounts);

      if (testNames.length === 0) {
        const isError = req.responseCode && req.responseCode.code >= 400;
        rows.push({
          reqName,
          method,
          url,
          code,
          time,
          testName: "No Test Cases Written",
          status: isError ? "FAIL" : "PASS",
          log: isError
            ? "Request lỗi hệ thống (Không có test script)"
            : "Chạy thành công (Không có test script)",
          isFirst: true,
          rowSpan: 1,
        });
      } else {
        testNames.forEach((tName, index) => {
          const detail = testCounts[tName];
          const isTestFail = detail.fail > 0;
          rows.push({
            reqName,
            method,
            url,
            code,
            time,
            testName: tName,
            status: isTestFail ? "FAIL" : "PASS",
            log: isTestFail ? "Assertion thất bại" : "Assertion hợp lệ",
            isFirst: index === 0, // Chỉ dòng đầu tiên của cụm Request được hiển thị cột thông tin chung
            rowSpan: testNames.length,
          });
        });
      }
    });
    return rows;
  };

  const tableRows = getRenderRows();

  const exportToExcel = async () => {
    if (!jsonData) return;
    try {
      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet("Detailed Test Report");

      const titleRow = worksheet.addRow([
        "BÁO CÁO CHI TIẾT KẾT QUẢ KIỂM THỬ AUTOMATION",
      ]);
      titleRow.font = {
        name: "Arial",
        size: 16,
        bold: true,
        color: { argb: "FFFFFFFF" },
      };
      worksheet.mergeCells("A1:H1");
      titleRow.getCell(1).fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FF1F4E78" },
      };
      titleRow.getCell(1).alignment = {
        horizontal: "center",
        vertical: "middle",
      };
      titleRow.height = 40;

      worksheet.addRow([]);
      const dTitle = worksheet.addRow(["THỐNG KÊ CHI TIẾT KPI"]);
      dTitle.getCell(1).font = {
        bold: true,
        size: 12,
        color: { argb: "FF1F4E78" },
      };

      const rTime = worksheet.addRow([
        "Thời gian chạy kiểm thử:",
        executionTime,
      ]);
      rTime.getCell(2).font = {
        bold: true,
        italic: true,
        color: { argb: "FF595959" },
      };

      worksheet.addRow(["Tổng số API Requests đã chạy:", totalRequests]);
      worksheet.addRow(["Tổng số Assertion kiểm thử:", totalTests]);

      const rPass = worksheet.addRow(["Số Test Case ĐẠT (PASS):", totalPass]);
      rPass.getCell(2).font = { color: { argb: "FF385723" }, bold: true };

      const rFail = worksheet.addRow(["Số Test Case TẠCH (FAIL):", totalFail]);
      rFail.getCell(2).font = { color: { argb: "FFC00000" }, bold: true };

      const rRate = worksheet.addRow([
        "Tỷ lệ Test thành công (Pass Rate):",
        passRate,
      ]);
      rRate.getCell(2).numberFormat = "0.0%";
      rRate.getCell(2).font = {
        bold: true,
        color: { argb: passRate >= 0.9 ? "FF385723" : "FFC00000" },
      };

      for (let i = 4; i <= 10; i++) {
        const firstCell = worksheet.getRow(i).getCell(1);
        if (firstCell.value) {
          firstCell.font = {
            name: "Arial",
            size: 10,
            color: { argb: "FF595959" },
          };
        }
      }

      worksheet.addRow([]);
      worksheet.addRow([]);

      const headerRow = worksheet.addRow([
        "Tên Request (API)",
        "Method",
        "Đường dẫn (URL)",
        "Response Code",
        "Thời gian (ms)",
        "Nội dung câu Test (Assertion)",
        "Kết quả",
        "Ghi chú log",
      ]);
      headerRow.height = 28;
      headerRow.font = {
        bold: true,
        color: { argb: "FFFFFFFF" },
        name: "Arial",
        size: 11,
      };
      headerRow.eachCell((cell) => {
        cell.fill = {
          type: "pattern",
          pattern: "solid",
          fgColor: { argb: "FF2F5597" },
        };
        cell.alignment = { horizontal: "center", vertical: "middle" };
        cell.border = {
          top: { style: "thin" },
          left: { style: "thin" },
          bottom: { style: "thin" },
          right: { style: "thin" },
        };
      });

      const results = jsonData.results || [];
      results.forEach((req) => {
        const reqName = req.name || "N/A";
        const url = req.url || "N/A";
        const code = req.responseCode
          ? `${req.responseCode.code} ${req.responseCode.name}`
          : "N/A";
        const time = req.time || 0;
        const method =
          jsonData.collection && jsonData.collection.requests
            ? jsonData.collection.requests.find((r) => r.id === req.id)
                ?.method || "POST"
            : "POST";

        const testCounts = req.testPassFailCounts || {};
        const testNames = Object.keys(testCounts);
        const startRowIndex = worksheet.lastRow.number + 1;

        if (testNames.length === 0) {
          const isError = req.responseCode && req.responseCode.code >= 400;
          worksheet.addRow([
            reqName,
            method,
            url,
            code,
            time,
            "No Test Cases Written",
            isError ? "FAIL" : "PASS",
            isError
              ? "Request lỗi hệ thống (Không có test script)"
              : "Chạy thành công (Không có test script)",
          ]);
        } else {
          testNames.forEach((tName) => {
            const detail = testCounts[tName];
            const isTestFail = detail.fail > 0;
            worksheet.addRow([
              reqName,
              method,
              url,
              code,
              time,
              tName,
              isTestFail ? "FAIL" : "PASS",
              isTestFail ? "Assertion thất bại" : "Assertion hợp lệ",
            ]);
          });
        }

        const endRowIndex = worksheet.lastRow.number;
        if (startRowIndex < endRowIndex) {
          worksheet.mergeCells(`A${startRowIndex}:A${endRowIndex}`);
          worksheet.mergeCells(`B${startRowIndex}:B${endRowIndex}`);
          worksheet.mergeCells(`C${startRowIndex}:C${endRowIndex}`);
          worksheet.mergeCells(`D${startRowIndex}:D${endRowIndex}`);
          worksheet.mergeCells(`E${startRowIndex}:E${endRowIndex}`);
        }

        for (let r = startRowIndex; r <= endRowIndex; r++) {
          const currentRow = worksheet.getRow(r);
          currentRow.height = 22;
          currentRow.eachCell({ includeEmpty: true }, (cell) => {
            cell.border = {
              top: { style: "thin", color: { argb: "FFD9D9D9" } },
              left: { style: "thin", color: { argb: "FFD9D9D9" } },
              bottom: { style: "thin", color: { argb: "FFD9D9D9" } },
              right: { style: "thin", color: { argb: "FFD9D9D9" } },
            };
            cell.font = { name: "Arial", size: 10 };
            cell.alignment = { vertical: "middle" };
          });
          currentRow.getCell(1).alignment = {
            horizontal: "left",
            vertical: "middle",
            wrapText: true,
          };
          currentRow.getCell(2).alignment = {
            horizontal: "center",
            vertical: "middle",
          };
          currentRow.getCell(3).alignment = {
            horizontal: "left",
            vertical: "middle",
          };
          currentRow.getCell(4).alignment = {
            horizontal: "center",
            vertical: "middle",
          };
          currentRow.getCell(5).alignment = {
            horizontal: "right",
            vertical: "middle",
          };
          currentRow.getCell(7).alignment = {
            horizontal: "center",
            vertical: "middle",
          };

          const statusValue = currentRow.getCell(7).value;
          const testNameValue = currentRow.getCell(6).value;
          if (statusValue === "FAIL") {
            currentRow.getCell(7).fill = {
              type: "pattern",
              pattern: "solid",
              fgColor: { argb: "FFFCE4D6" },
            };
            currentRow.getCell(7).font = {
              color: { argb: "FFC00000" },
              bold: true,
              name: "Arial",
              size: 10,
            };
            currentRow.getCell(6).font = {
              color: { argb: "FFC00000" },
              name: "Arial",
              size: 10,
            };
          } else if (testNameValue === "No Test Cases Written") {
            currentRow.getCell(7).font = {
              color: { argb: "FF7F7F7F" },
              italic: true,
            };
            currentRow.getCell(6).font = {
              color: { argb: "FF7F7F7F" },
              italic: true,
            };
          } else {
            currentRow.getCell(7).fill = {
              type: "pattern",
              pattern: "solid",
              fgColor: { argb: "FFE2EFDA" },
            };
            currentRow.getCell(7).font = {
              color: { argb: "FF385723" },
              bold: true,
              name: "Arial",
              size: 10,
            };
          }
        }
      });

      worksheet.columns.forEach((column) => {
        let maxLen = 0;
        column.eachCell({ includeEmpty: true }, (cell) => {
          const valLen = cell.value ? cell.value.toString().length : 0;
          if (valLen > maxLen) maxLen = valLen;
        });
        column.width = maxLen < 12 ? 12 : maxLen > 45 ? 45 : maxLen + 3;
      });

      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      });

      let finalName = "";
      if (nameOption === "custom" && customFileName.trim() !== "") {
        finalName = customFileName.trim().replace(/[/\\?%*:|"<>]/g, "-");
      } else {
        finalName = `Bao_Cao_Automation_Postman_${jsonData.name || "API"}_${new Date().toISOString().slice(0, 10)}`;
      }
      saveAs(blob, `${finalName}.xlsx`);
    } catch (err) {
      console.error(err);
      alert("Lỗi hệ thống: " + err.message);
    }
  };

  return (
    <div className="app-container">
      {/* Tự động mở rộng giao diện khi người dùng xem tab bảng chi tiết dữ liệu */}
      <div
        className={`app-card ${activeTab === "preview" && jsonData ? "wide" : ""}`}
      >
        <div className="app-header">
          <h2>Postman Converter Pro</h2>
          <p>
            Chuyển đổi file JSON từ Postman Runner thành báo cáo kiểm thử Excel
            chuyên nghiệp
          </p>
        </div>

        <div className={`upload-zone ${fileName ? "has-file" : ""}`}>
          <input type="file" accept=".json" onChange={handleFileUpload} />
          <p className="upload-text">
            {fileName
              ? `📂 Đã chọn: ${fileName}`
              : "Kéo thả file JSON hoặc Click để tải lên"}
          </p>
        </div>

        {/* Thanh Điều Hướng Tabs */}
        {jsonData && (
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
        )}

        {/* NỘI DUNG TAB 1: CẤU HÌNH & DASHBOARD THỐNG KÊ */}
        {jsonData && activeTab === "config" && (
          <>
            <div className="naming-section">
              <div className="naming-title">
                Cấu hình tên file Excel xuất ra:
              </div>
              <div className="options-group">
                <label className="option-label">
                  <input
                    type="radio"
                    name="nameType"
                    value="default"
                    checked={nameOption === "default"}
                    onChange={() => setNameOption("default")}
                  />
                  Mặc định hệ thống đặt
                </label>
                <label className="option-label">
                  <input
                    type="radio"
                    name="nameType"
                    value="custom"
                    checked={nameOption === "custom"}
                    onChange={() => setNameOption("custom")}
                  />
                  Đặt tên tùy chỉnh
                </label>
              </div>
              <input
                type="text"
                className="filename-input"
                placeholder="Nhập tên file (không cần thêm đuôi .xlsx)..."
                value={customFileName}
                onChange={(e) => setCustomFileName(e.target.value)}
                disabled={nameOption === "default"}
              />
            </div>

            <div className="dashboard-section">
              <div className="dashboard-title">Tổng quan kết quả kiểm thử</div>
              <div className="dashboard-layout">
                <div className="chart-container">
                  <svg width="110" height="110" className="chart-svg">
                    <circle cx="55" cy="55" r={radius} className="chart-bg" />
                    <circle
                      cx="55"
                      cy="55"
                      r={radius}
                      className={`chart-progress ${passRate < 0.5 ? "fail-dominant" : ""}`}
                      strokeDasharray={circumference}
                      strokeDashoffset={strokeDashoffset}
                    />
                  </svg>
                  <div className="chart-text">
                    <span className="chart-percentage">
                      {(passRate * 100).toFixed(0)}%
                    </span>
                    <span className="chart-label">Thành công</span>
                  </div>
                </div>

                <div className="stats-list">
                  <div className="stats-item">
                    <span className="stats-label">Thời gian chạy:</span>
                    <span className="stats-value">{executionTime}</span>
                  </div>
                  <div className="stats-item">
                    <span className="stats-label">Số API Requests:</span>
                    <span className="stats-value">{totalRequests}</span>
                  </div>
                  <div className="stats-item">
                    <span className="stats-label">Trạng thái kiểm thử:</span>
                    <span className="stats-value">
                      <span
                        className="badge badge-pass"
                        style={{ marginRight: "6px" }}
                      >
                        {totalPass} Pass
                      </span>
                      <span className="badge badge-fail">{totalFail} Fail</span>
                    </span>
                  </div>
                </div>
              </div>
            </div>
          </>
        )}

        {/* NỘI DUNG TAB 2: TRANG XEM TRƯỚC KẾT QUẢ DẠNG BẢNG CHUYÊN NGHIỆP */}
        {jsonData && activeTab === "preview" && (
          <div className="preview-section">
            <div className="table-wrapper">
              <table className="preview-table">
                <thead>
                  <tr>
                    <th>Tên Request (API)</th>
                    <th>Method</th>
                    <th>Đường dẫn (URL)</th>
                    <th>Response Code</th>
                    <th>Thời gian (ms)</th>
                    <th>Nội dung câu Test (Assertion)</th>
                    <th>Kết quả</th>
                    <th>Ghi chú log</th>
                  </tr>
                </thead>
                <tbody>
                  {tableRows.map((row, idx) => (
                    <tr
                      key={idx}
                      className={row.status === "FAIL" ? "row-fail" : ""}
                    >
                      {row.isFirst && (
                        <td rowSpan={row.rowSpan}>{row.reqName}</td>
                      )}
                      {row.isFirst && (
                        <td
                          rowSpan={row.rowSpan}
                          style={{ textAlign: "center" }}
                        >
                          <span className={`method-badge method-${row.method}`}>
                            {row.method}
                          </span>
                        </td>
                      )}
                      {row.isFirst && (
                        <td
                          rowSpan={row.rowSpan}
                          style={{
                            maxWidth: "200px",
                            overflowWrap: "break-word",
                          }}
                        >
                          {row.url}
                        </td>
                      )}
                      {row.isFirst && (
                        <td
                          rowSpan={row.rowSpan}
                          style={{ textAlign: "center" }}
                        >
                          {row.code}
                        </td>
                      )}
                      {row.isFirst && (
                        <td
                          rowSpan={row.rowSpan}
                          style={{ textAlign: "right" }}
                        >
                          {row.time}
                        </td>
                      )}

                      <td>{row.testName}</td>
                      <td style={{ textAlign: "center" }}>
                        <span
                          className={
                            row.status === "PASS"
                              ? "status-text-pass"
                              : "status-text-fail"
                          }
                        >
                          {row.status}
                        </span>
                      </td>
                      <td>{row.log}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        <div className="export-actions-container">
          <button
            onClick={exportToExcel}
            disabled={!jsonData}
            className="btn-export"
          >
            Tải Xuống Báo Cáo Excel
          </button>
        </div>
      </div>
    </div>
  );
}

export default App;
