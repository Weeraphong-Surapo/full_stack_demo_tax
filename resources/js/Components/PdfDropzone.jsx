import React, { useRef, forwardRef, useImperativeHandle } from 'react';

const PdfDropzone = forwardRef(function PdfDropzone({
  onFilesAdded,
  className = '',
  accept = 'application/pdf',
  icon = '📄',
  title = 'วางหรือเลือกไฟล์ PDF ที่นี่',
  subtitle = 'คลิกหรือลากไฟล์เพื่ออัปโหลด (รองรับหลายไฟล์)',
}, ref) {
  const inputRef = useRef();

  useImperativeHandle(ref, () => ({
    open: () => inputRef.current && inputRef.current.click(),
  }));

  function onClick() {
    inputRef.current && inputRef.current.click();
  }

  function onChange(e) {
    if (!e.target.files) return;
    onFilesAdded && onFilesAdded(e.target.files);
    e.target.value = null;
  }

  function handleDrop(e) {
    e.preventDefault();
    onFilesAdded && onFilesAdded(e.dataTransfer.files);
  }

  return (
    <div>
      <div
        className={`dropzone scanner ${className}`}
        onClick={onClick}
        onDragOver={(e) => e.preventDefault()}
        onDrop={handleDrop}
        role="button"
        tabIndex={0}
        onKeyDown={(e) => (e.key === 'Enter' || e.key === ' ') && onClick()}
      >
        <div className="dz-icon" aria-hidden>{icon}</div>
        <div className="dz-title">{title}</div>
        <div className="dz-sub">{subtitle}</div>
      </div>

      <input ref={inputRef} type="file" accept={accept} multiple className="hidden" onChange={onChange} />
    </div>
  );
});

export default PdfDropzone;
