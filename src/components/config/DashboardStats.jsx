import React from 'react';
import { formatDate } from '../../utils/formatters';

function DashboardStats({ stats, executionTime }) {
  if (!stats) return null;

  const radius = 50;
  const circumference = 2 * Math.PI * radius;
  const strokeDashoffset = circumference - stats.passRate * circumference;

  return (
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
              className={`chart-progress ${stats.passRate < 0.5 ? "fail-dominant" : ""}`}
              strokeDasharray={circumference}
              strokeDashoffset={strokeDashoffset}
            />
          </svg>
          <div className="chart-text">
            <span className="chart-percentage">
              {(stats.passRate * 100).toFixed(0)}%
            </span>
            <span className="chart-label">Thành công</span>
          </div>
        </div>

        <div className="stats-list">
          <div className="stats-item">
            <span className="stats-label">Thời gian chạy:</span>
            <span className="stats-value">{formatDate(executionTime)}</span>
          </div>
          <div className="stats-item">
            <span className="stats-label">Số API Requests:</span>
            <span className="stats-value">{stats.totalRequests}</span>
          </div>
          <div className="stats-item">
            <span className="stats-label">Trạng thái kiểm thử:</span>
            <span className="stats-value">
              <span className="badge badge-pass" style={{ marginRight: "6px" }}>
                {stats.totalPass} Pass
              </span>
              <span className="badge badge-fail">{stats.totalFail} Fail</span>
            </span>
          </div>
        </div>
      </div>
    </div>
  );
}

export default DashboardStats;