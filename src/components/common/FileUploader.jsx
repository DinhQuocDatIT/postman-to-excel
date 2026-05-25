import React from 'react';

function FileUploader({ fileName, onFileUpload }) {
  return (
    <div className={`upload-zone ${fileName ? "has-file" : ""}`}>
      <input type="file" accept=".json" onChange={onFileUpload} />
      <p className="upload-text">
        {fileName
          ? `📂 Đã chọn: ${fileName}`
          : "Kéo thả file JSON hoặc Click để tải lên"}
      </p>
    </div>
  );
}

export default FileUploader;