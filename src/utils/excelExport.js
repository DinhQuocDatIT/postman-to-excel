import ExcelJS from "exceljs";
import { saveAs } from "file-saver";
import { formatDate } from "./formatters";

export const exportPostmanReport = async (jsonData, fileName) => {
  try {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("Detailed Test Report");

    // Title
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

    const executionTime = jsonData
      ? formatDate(jsonData.startedAt || jsonData.timestamp)
      : "";
    const totalRequests = jsonData.results ? jsonData.results.length : 0;
    const totalPass = jsonData.totalPass || 0;
    const totalFail = jsonData.totalFail || 0;
    const totalTests = totalPass + totalFail;
    const passRate = totalTests > 0 ? totalPass / totalTests : 0;

    worksheet.addRow(["Thời gian chạy kiểm thử:", executionTime]);
    worksheet.getRow(worksheet.lastRow.number).getCell(2).font = {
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

    worksheet.addRow([]);
    worksheet.addRow([]);

    // Header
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

    // Data rows
    const results = jsonData.results || [];
    results.forEach((req) => {
      const reqName = req.name || "N/A";
      const url = req.url || "N/A";
      const code = req.responseCode
        ? `${req.responseCode.code} ${req.responseCode.name}`
        : "N/A";
      const time = req.time || 0;
      const method =
        jsonData.collection?.requests?.find((r) => r.id === req.id)?.method ||
        "POST";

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

      // Format rows - BỎ MÀU NỀN, CHỈ GIỮ MÀU CHỮ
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
          // Đặt nền trắng cho tất cả các cell
          cell.fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: "FFFFFFFF" },
          };
        });

        // Căn chỉnh riêng cho từng cột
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

        // XỬ LÝ MÀU CHỮ THEO KẾT QUẢ - KHÔNG MÀU NỀN
        const statusValue = currentRow.getCell(7).value;
        const testNameValue = currentRow.getCell(6).value;

        if (statusValue === "FAIL") {
          // Chỉ màu chữ đỏ, không màu nền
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
          // Màu chữ xám cho trường hợp không có test
          currentRow.getCell(7).font = {
            color: { argb: "FF7F7F7F" },
            italic: true,
            name: "Arial",
            size: 10,
          };
          currentRow.getCell(6).font = {
            color: { argb: "FF7F7F7F" },
            italic: true,
            name: "Arial",
            size: 10,
          };
        } else if (statusValue === "PASS") {
          // Chỉ màu chữ xanh, không màu nền
          currentRow.getCell(7).font = {
            color: { argb: "FF385723" },
            bold: true,
            name: "Arial",
            size: 10,
          };
          // Không đổi màu chữ cho cột test name khi PASS
        }
      }
    });

    // Set column widths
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
    saveAs(blob, `${fileName}.xlsx`);
  } catch (err) {
    console.error(err);
    alert("Lỗi hệ thống: " + err.message);
  }
};

export const exportUnitTestReport = async (jsonData, fileName) => {
  try {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("Unit Test Report");

    // Title
    const titleRow = worksheet.addRow(["UNIT TEST REPORT"]);
    titleRow.font = { name: "Arial", size: 20, bold: true };
    titleRow.getCell(1).alignment = { horizontal: "center" };
    worksheet.mergeCells("A1:I1");
    worksheet.addRow([]);

    // Lấy thông tin từ JSON Postman
    const projectName = jsonData?.projectName || "Postman API Testing";
    const creator = "Postman Runner";
    const projectCode =
      jsonData?.collection_id?.substring(0, 8) || "POSTMAN_API";
    const reviewer = "System Generated";
    const documentCode = `Postman_Report_${new Date().toISOString().slice(0, 10)}`;

    worksheet.addRow(["Project Name", projectName, "Creator", creator]);
    worksheet.addRow([
      "Project Code",
      projectCode,
      "Reviewer/Approver",
      reviewer,
    ]);
    worksheet.addRow([
      "Document Code",
      documentCode,
      "Issue Date",
      formatDate(new Date().toISOString()),
    ]);

    worksheet.addRow([]);

    // Notes
    const notesRow = worksheet.addRow(["Notes"]);
    notesRow.font = { bold: true };
    const totalApis = jsonData?.results?.length || 0;
    const totalPass = jsonData?.totalPass || 0;
    const totalFail = jsonData?.totalFail || 0;
    const passRate =
      totalPass + totalFail > 0
        ? ((totalPass / (totalPass + totalFail)) * 100).toFixed(1)
        : 0;

    const notesContent = worksheet.addRow([
      `- Tổng số API: ${totalApis}\n` +
        `- Tổng số Test Cases: ${totalPass + totalFail}\n` +
        `- Passed: ${totalPass} | Failed: ${totalFail}\n` +
        `- Pass Rate: ${passRate}%\n` +
        `- Thời gian chạy: ${formatDate(jsonData?.startedAt || jsonData?.timestamp)}`,
    ]);
    notesContent.getCell(1).alignment = { wrapText: true };
    worksheet.addRow([]);

    // Table header
    const tableHeader = [
      "No",
      "Function Name",
      "Passed",
      "Failed",
      "Untested",
      "N",
      "A",
      "B",
      "Total Test Cases",
    ];
    const headerRow = worksheet.addRow(tableHeader);
    headerRow.eachCell((cell) => {
      cell.font = { bold: true, color: { argb: "FFFFFFFF" } };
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
    headerRow.height = 25;

    // HÀM CHUYỂN ĐỔI TỪ JSON POSTMAN SANG UNIT TEST DATA
    const convertPostmanToUnitTest = (postmanData) => {
      const results = postmanData?.results || [];
      const unitTestData = [];

      let no = 1;
      results.forEach((req) => {
        const functionName = req.name || "Unnamed API";
        const testCounts = req.testPassFailCounts || {};
        const testNames = Object.keys(testCounts);

        if (testNames.length === 0) {
          // Không có test case
          unitTestData.push({
            no: no++,
            name: functionName,
            passed: 0,
            failed: 1,
            untested: 0,
            N: 0,
            A: 0,
            B: 0,
            total: 1,
            hasError: true,
          });
        } else {
          // Đếm số test pass và fail
          let passed = 0;
          let failed = 0;

          testNames.forEach((tName) => {
            const detail = testCounts[tName];
            if (detail.fail > 0) {
              failed++;
            } else {
              passed++;
            }
          });

          // Phân loại mức độ (N, A, B) dựa trên độ phức tạp của test
          // Có thể tùy chỉnh logic này theo nhu cầu
          let N = 0,
            A = 0,
            B = 0;
          const totalTests = passed + failed;

          // Logic phân loại đơn giản:
          // - N (Normal): test status code cơ bản
          // - A (Advanced): test response body
          // - B (Business): test business logic
          testNames.forEach((tName) => {
            if (
              tName.toLowerCase().includes("status") ||
              tName.toLowerCase().includes("code")
            ) {
              N++;
            } else if (
              tName.toLowerCase().includes("message") ||
              tName.toLowerCase().includes("field") ||
              tName.toLowerCase().includes("trường")
            ) {
              A++;
            } else {
              B++;
            }
          });

          unitTestData.push({
            no: no++,
            name: functionName,
            passed: passed,
            failed: failed,
            untested: 0,
            N: N,
            A: A,
            B: B,
            total: totalTests,
            hasError: failed > 0,
          });
        }
      });

      return unitTestData;
    };

    // Chuyển đổi dữ liệu
    let testData = convertPostmanToUnitTest(jsonData);

    // Thêm dữ liệu vào bảng
    testData.forEach((item) => {
      const row = worksheet.addRow([
        item.no,
        item.name,
        item.passed,
        item.failed,
        item.untested,
        item.N,
        item.A,
        item.B,
        item.total,
      ]);

      row.eachCell((cell) => {
        cell.border = {
          top: { style: "thin" },
          left: { style: "thin" },
          bottom: { style: "thin" },
          right: { style: "thin" },
        };
        cell.alignment = { horizontal: "center", vertical: "middle" };

        // Tô màu đỏ nhạt cho dòng có failed > 0
        if (item.failed > 0) {
          cell.fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: "FFFFCCCC" },
          };
        } else {
          cell.fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: "FFFFFFFF" },
          };
        }
      });
    });

    // Tính tổng
    const totalPassed = testData.reduce((sum, item) => sum + item.passed, 0);
    const totalFailed = testData.reduce((sum, item) => sum + item.failed, 0);
    const totalUntested = testData.reduce(
      (sum, item) => sum + item.untested,
      0,
    );
    const totalTestCases = testData.reduce((sum, item) => sum + item.total, 0);
    const totalN = testData.reduce((sum, item) => sum + item.N, 0);
    const totalA = testData.reduce((sum, item) => sum + item.A, 0);
    const totalB = testData.reduce((sum, item) => sum + item.B, 0);

    worksheet.addRow([]);

    // Dòng tổng kết
    const summaryRow = worksheet.addRow([
      "TOTAL",
      "",
      totalPassed,
      totalFailed,
      totalUntested,
      totalN,
      totalA,
      totalB,
      totalTestCases,
    ]);

    summaryRow.eachCell((cell) => {
      cell.font = { bold: true };
      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFE0E0E0" },
      };
      cell.border = {
        top: { style: "thin" },
        left: { style: "thin" },
        bottom: { style: "thin" },
        right: { style: "thin" },
      };
      cell.alignment = { horizontal: "center" };
    });

    // Độ rộng cột
    worksheet.getColumn(1).width = 5;
    worksheet.getColumn(2).width = 35;
    worksheet.getColumn(3).width = 8;
    worksheet.getColumn(4).width = 8;
    worksheet.getColumn(5).width = 8;
    worksheet.getColumn(6).width = 6;
    worksheet.getColumn(7).width = 6;
    worksheet.getColumn(8).width = 6;
    worksheet.getColumn(9).width = 15;

    // Xuất file
    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    saveAs(blob, `${fileName}.xlsx`);
  } catch (err) {
    console.error(err);
    alert("Lỗi hệ thống: " + err.message);
  }
};
