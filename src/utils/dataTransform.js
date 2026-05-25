export const getRenderRows = (jsonData) => {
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
          isFirst: index === 0,
          rowSpan: testNames.length,
        });
      });
    }
  });
  return rows;
};

export const calculateStats = (jsonData) => {
  if (!jsonData) return null;
  
  const totalPass = jsonData.totalPass || 0;
  const totalFail = jsonData.totalFail || 0;
  const totalTests = totalPass + totalFail;
  const passRate = totalTests > 0 ? totalPass / totalTests : 0;
  const totalRequests = jsonData.results ? jsonData.results.length : 0;
  
  return {
    totalPass,
    totalFail,
    totalTests,
    passRate,
    totalRequests
  };
};