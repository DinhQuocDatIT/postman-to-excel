import React from 'react';
import { getMethodBadgeClass } from '../../utils/formatters';

function ResultTable({ rows }) {
  return (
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
            {rows.map((row, idx) => (
              <tr key={idx} className={row.status === "FAIL" ? "row-fail" : ""}>
                {row.isFirst && <td rowSpan={row.rowSpan}>{row.reqName}</td>}
                {row.isFirst && (
                  <td rowSpan={row.rowSpan} style={{ textAlign: "center" }}>
                    <span className={`method-badge ${getMethodBadgeClass(row.method)}`}>
                      {row.method}
                    </span>
                  </td>
                )}
                {row.isFirst && (
                  <td rowSpan={row.rowSpan} style={{ maxWidth: "200px", overflowWrap: "break-word" }}>
                    {row.url}
                  </td>
                )}
                {row.isFirst && (
                  <td rowSpan={row.rowSpan} style={{ textAlign: "center" }}>
                    {row.code}
                  </td>
                )}
                {row.isFirst && (
                  <td rowSpan={row.rowSpan} style={{ textAlign: "right" }}>
                    {row.time}
                  </td>
                )}
                <td>{row.testName}</td>
                <td style={{ textAlign: "center" }}>
                  <span className={row.status === "PASS" ? "status-text-pass" : "status-text-fail"}>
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
  );
}

export default ResultTable;