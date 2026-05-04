import React, { useEffect, useState } from 'react';

function fmtSize(bytes) {
  if (bytes < 1024) return bytes + ' B';
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(2) + ' KB';
  return (bytes / (1024 * 1024)).toFixed(2) + ' MB';
}

const salesColumns = [
  'วันที่',
  'เลขที่ใบแจ้งหนี้',
  'Buyer (ผู้ซื้อ)',
  'TAX ID',
  'ก่อน VAT',
  'VAT',
  'ยอดรวมสุทธิ',
  'รหัสบัญชี',
  'หมายเหตุ',
];

const purchaseColumns = [
  'วันที่',
  'เลขที่ใบแจ้งหนี้',
  'Seller (ผู้ขาย)',
  'TAX ID',
  'ก่อน VAT',
  'VAT',
  'ยอดรวมสุทธิ',
  'รหัสบัญชี',
  'หมายเหตุ',
];

const paymentColumns = [
  'วันที่',
  'ประเภท',
  'รายละเอียดรายการ',
  'จำนวน',
  'รหัสบัญชี',
  'หมายเหตุ',
];

const depositColumns = [
  'วันที่',
  'รายละเอียดรายการ',
  'ยอดฝาก',
  'ยอดคงเหลือ',
  'หมายเหตุ',
];

const withdrawColumns = [
  'วันที่',
  'รายละเอียดรายการ',
  'ยอดถอน',
  'ยอดคงเหลือ',
  'หมายเหตุ',
];

const bankColumns = [
  'วันที่',
  'ประเภท',
  'รายละเอียดรายการ',
  'รายรับ',
  'รายจ่าย',
  'ยอดคงเหลือ',
  'หมายเหตุ',
];

function columnsForTab(tab) {
  if (tab === 'รายการเดินบัญชี' || tab === 'bank') return bankColumns;
  if (tab === 'ฝาก') return depositColumns;
  if (tab === 'ถอน') return withdrawColumns;
  if (tab === 'รับ' || tab === 'จ่าย') return paymentColumns;
  if (tab === 'ซื้อ') return purchaseColumns;
  return salesColumns;
}

export default function PdfFileList({
  files = [],
  onRemove,
  onUpdateData,
  pageSize = 5,
  activeTab = 'ขาย',
  variant = 'scanner',
  isLoading = false,
  showActions = true,
  resizableAllColumns = false,
}) {
  const [page, setPage] = useState(1);
  const [preview, setPreview] = useState(null);
  const [columnWidths, setColumnWidths] = useState({});
  const displayFiles = variant === 'scanner' ? files.filter((file) => file.data) : files;
  const totalPages = Math.max(1, Math.ceil(displayFiles.length / pageSize));
  const columns = columnsForTab(activeTab);
  const emptyColSpan = variant === 'merge' ? 5 : columns.length + (showActions ? 2 : 1);

  useEffect(() => {
    setPage((current) => Math.min(current, totalPages));
  }, [totalPages]);

  useEffect(() => {
    if (!preview) return undefined;

    function handleKeyDown(event) {
      if (event.key === 'Escape') setPreview(null);
    }

    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('keydown', handleKeyDown);
      URL.revokeObjectURL(preview.url);
    };
  }, [preview]);

  function openPreview(file) {
    setPreview({
      name: file.name,
      type: file.type,
      url: URL.createObjectURL(file),
    });
  }

  function defaultColumnWidth(key) {
    if (resizableAllColumns) {
      if (key === 'index') return 80;
      if (key === 'actions') return 160;
      if (key === 'รายละเอียดรายการ') return 360;
      if (key === 'ชื่อไฟล์' || key.includes('ผู้')) return 280;
      if (key === 'หมายเหตุ') return 240;
      return 170;
    }

    if (key === 'index') return 64;
    if (key === 'actions') return 120;
    if (key === 'ชื่อไฟล์' || key === 'รายละเอียดรายการ' || key.includes('ผู้')) return 220;
    if (key === 'หมายเหตุ') return 200;
    return 150;
  }

  function widthForColumn(key) {
    return columnWidths[key] || defaultColumnWidth(key);
  }

  function startColumnResize(event, key) {
    event.preventDefault();
    event.stopPropagation();

    const startX = event.clientX;
    const startWidth = widthForColumn(key);

    function handleMouseMove(moveEvent) {
      const nextWidth = Math.max(resizableAllColumns ? 56 : 72, startWidth + moveEvent.clientX - startX);
      setColumnWidths((prev) => ({ ...prev, [key]: nextWidth }));
    }

    function handleMouseUp() {
      document.removeEventListener('mousemove', handleMouseMove);
      document.removeEventListener('mouseup', handleMouseUp);
    }

    document.addEventListener('mousemove', handleMouseMove);
    document.addEventListener('mouseup', handleMouseUp);
  }

  const start = (page - 1) * pageSize;
  const paged = displayFiles.slice(start, start + pageSize);
  const tableColumns = variant === 'merge'
    ? ['index', 'ชื่อไฟล์', 'ขนาดไฟล์', 'สถานะ', 'actions']
    : ['index', ...columns, ...(showActions ? ['actions'] : [])];
  const tableWidth = tableColumns.reduce((total, key) => total + widthForColumn(key), 0);

  function renderHeader(label, key) {
    return (
      <th className="resizable-th" key={key}>
        <span className="th-label">{label}</span>
        <span
          className="column-resize-handle"
          role="separator"
          aria-label={`ปรับความกว้างคอลัมน์ ${label}`}
          onMouseDown={(event) => startColumnResize(event, key)}
        />
      </th>
    );
  }

  return (
    <div className={`scanner-file-list ${resizableAllColumns ? 'all-columns-resizable' : ''}`}>
      <table className="data-table" style={{ width: tableWidth }}>
        <colgroup>
          {tableColumns.map((key) => (
            <col key={key} style={{ width: widthForColumn(key) }} />
          ))}
        </colgroup>
        <thead>
          {variant === 'merge' ? (
            <tr>
              {renderHeader('ลำดับ', 'index')}
              {renderHeader('ชื่อไฟล์', 'ชื่อไฟล์')}
              {renderHeader('ขนาดไฟล์', 'ขนาดไฟล์')}
              {renderHeader('สถานะ', 'สถานะ')}
              {renderHeader('จัดการ', 'actions')}
            </tr>
          ) : (
            <tr>
              {renderHeader('ลำดับ', 'index')}
              {columns.map((column) => (
                renderHeader(column, column)
              ))}
              {showActions && renderHeader('จัดการ', 'actions')}
            </tr>
          )}
        </thead>
        <tbody>
          {isLoading && variant === 'scanner' ? (
            <tr>
              <td className="scanner-loading-row" colSpan={emptyColSpan}>
                <span className="scanner-loading-spinner" aria-hidden="true" />
                กำลังสแกนไฟล์ กรุณารอสักครู่...
              </td>
            </tr>
          ) : paged.length ? (
            paged.map((f, idx) => (
              <tr key={f.id}>
                <td className="row-index">{start + idx + 1}</td>
                {variant === 'merge' ? (
                  <>
                    <td>
                      <div className="file-name-cell">
                        <strong>{f.file.name}</strong>
                        <span>PDF Document</span>
                      </div>
                    </td>
                    <td>{fmtSize(f.file.size)}</td>
                    <td><span className="status-pill">พร้อมรวม</span></td>
                  </>
                ) : (
                  <>
                    {columns.map((column) => (
                      <td key={column}>
                        <input
                          className="scan-result-input"
                          value={f.data?.[column] || ''}
                          placeholder="-"
                          onChange={(event) => onUpdateData && onUpdateData(f.id, column, event.target.value)}
                        />
                      </td>
                    ))}
                  </>
                )}
                {showActions && (
                  <td>
                    <div className="data-actions">
                      {variant === 'merge' && (
                        <button type="button" className="action-btn" title="ดูไฟล์ที่อัปโหลด" onClick={() => openPreview(f.file)}>ดูไฟล์</button>
                      )}
                      <button type="button" className="action-btn action-btn-danger" title="ลบเอกสาร" onClick={() => onRemove && onRemove(f.id)}>ลบ</button>
                    </div>
                  </td>
                )}
              </tr>
            ))
          ) : (
            <tr>
              <td className="scanner-empty-row" colSpan={emptyColSpan}>
                {variant === 'scanner' ? 'ยังไม่มีผลสแกน' : 'ยังไม่มีไฟล์'}
              </td>
            </tr>
          )}
        </tbody>
      </table>

      {displayFiles.length > pageSize && (
        <div className="pagination">
          <div className="page-info">หน้า {page} จาก {totalPages}</div>
          <button type="button" className="page-btn" onClick={() => setPage(1)} disabled={page === 1}>«</button>
          <button type="button" className="page-btn" onClick={() => setPage((p) => Math.max(1, p - 1))} disabled={page === 1}>‹</button>
          <button type="button" className="page-btn" onClick={() => setPage((p) => Math.min(totalPages, p + 1))} disabled={page === totalPages}>›</button>
          <button type="button" className="page-btn" onClick={() => setPage(totalPages)} disabled={page === totalPages}>»</button>
        </div>
      )}

      {preview && (
        <div className="pdf-preview-modal" role="dialog" aria-modal="true" aria-label="ดู PDF">
          <div className="pdf-preview-backdrop" onClick={() => setPreview(null)} />
          <div className="pdf-preview-panel">
            <div className="pdf-preview-header">
              <div>
                <span>PDF Preview</span>
                <strong>{preview.name}</strong>
              </div>
              <button type="button" className="pdf-preview-close" onClick={() => setPreview(null)}>ปิด</button>
            </div>
            {preview.type?.startsWith('image/') ? (
              <div className="pdf-preview-image-wrap">
                <img className="pdf-preview-image" src={preview.url} alt={preview.name} />
              </div>
            ) : (
              <iframe className="pdf-preview-frame" src={preview.url} title={preview.name} />
            )}
          </div>
        </div>
      )}
    </div>
  );
}
