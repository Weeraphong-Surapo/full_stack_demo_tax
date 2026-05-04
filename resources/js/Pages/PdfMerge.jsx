import React, { useEffect, useState } from 'react';
import { PDFDocument } from 'pdf-lib';
import AppLayout from '../Layouts/AppLayout';
import PdfDropzone from '../Components/PdfDropzone';

function fmtSize(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(2)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export default function PdfMerge() {
  const [files, setFiles] = useState([]);
  const [mergedFile, setMergedFile] = useState(null);
  const [isMerging, setIsMerging] = useState(false);
  const [isPreviewOpen, setIsPreviewOpen] = useState(false);
  const [previewFile, setPreviewFile] = useState(null);
  const [error, setError] = useState('');
  const [page, setPage] = useState(1);
  const pageSize = 3;
  const totalSize = files.reduce((sum, item) => sum + item.file.size, 0);
  const totalSizeMb = totalSize ? (totalSize / (1024 * 1024)).toFixed(2) : '0.00';
  const totalPages = Math.max(1, Math.ceil(files.length / pageSize));
  const pageStart = (page - 1) * pageSize;
  const pagedFiles = files.slice(pageStart, pageStart + pageSize);

  useEffect(() => {
    if (!mergedFile?.url) return undefined;

    return () => URL.revokeObjectURL(mergedFile.url);
  }, [mergedFile]);

  useEffect(() => {
    if (!isPreviewOpen) return undefined;

    function handleKeyDown(event) {
      if (event.key === 'Escape') setIsPreviewOpen(false);
    }

    document.addEventListener('keydown', handleKeyDown);
    return () => document.removeEventListener('keydown', handleKeyDown);
  }, [isPreviewOpen]);

  useEffect(() => {
    if (!previewFile?.url) return undefined;

    return () => URL.revokeObjectURL(previewFile.url);
  }, [previewFile]);

  useEffect(() => {
    setPage((current) => Math.min(current, totalPages));
  }, [totalPages]);

  async function addFiles(newFiles) {
    const arr = await Promise.all(Array.from(newFiles).map(async (f, i) => {
      let pageCount = 1;

      try {
        const pdf = await PDFDocument.load(await f.arrayBuffer());
        pageCount = pdf.getPageCount();
      } catch {
        setError('อ่านจำนวนหน้า PDF บางไฟล์ไม่สำเร็จ แต่ยังสามารถลองรวมไฟล์ได้');
      }

      return {
        id: Date.now() + Math.random() + i,
        file: f,
        pageCount,
        pageFrom: 1,
        pageTo: pageCount,
      };
    }));

    setFiles((prev) => [...prev, ...arr]);
    setMergedFile(null);
    setIsPreviewOpen(false);
    setError('');
  }

  function removeFile(id) {
    setFiles((prev) => prev.filter((f) => f.id !== id));
    setMergedFile(null);
    setIsPreviewOpen(false);
  }

  function moveFile(id, direction) {
    setFiles((prev) => {
      const index = prev.findIndex((item) => item.id === id);
      const nextIndex = index + direction;

      if (index < 0 || nextIndex < 0 || nextIndex >= prev.length) return prev;

      const next = [...prev];
      [next[index], next[nextIndex]] = [next[nextIndex], next[index]];
      return next;
    });
    setMergedFile(null);
  }

  function updatePageRange(id, key, value) {
    const number = Math.max(1, Number(value) || 1);

    setFiles((prev) => prev.map((item) => {
      if (item.id !== id) return item;

      const next = {
        ...item,
        [key]: Math.min(number, item.pageCount),
      };

      if (key === 'pageFrom' && next.pageFrom > next.pageTo) next.pageTo = next.pageFrom;
      if (key === 'pageTo' && next.pageTo < next.pageFrom) next.pageFrom = next.pageTo;

      return next;
    }));
    setMergedFile(null);
  }

  function openFilePreview(file) {
    setPreviewFile({
      name: file.name,
      url: URL.createObjectURL(file),
    });
  }

  async function mergeFiles() {
    if (!files.length || isMerging) return;

    setIsMerging(true);
    setError('');

    try {
      const mergedPdf = await PDFDocument.create();

      for (const { file, pageFrom, pageTo } of files) {
        const sourcePdf = await PDFDocument.load(await file.arrayBuffer());
        const safeFrom = Math.max(1, Math.min(pageFrom || 1, sourcePdf.getPageCount()));
        const safeTo = Math.max(safeFrom, Math.min(pageTo || sourcePdf.getPageCount(), sourcePdf.getPageCount()));
        const selectedPages = Array.from(
          { length: safeTo - safeFrom + 1 },
          (_, index) => safeFrom - 1 + index
        );
        const copiedPages = await mergedPdf.copyPages(sourcePdf, selectedPages);
        copiedPages.forEach((page) => mergedPdf.addPage(page));
      }

      const mergedBytes = await mergedPdf.save();
      const url = URL.createObjectURL(new Blob([mergedBytes], { type: 'application/pdf' }));

      setMergedFile({
        url,
        name: `merged-${Date.now()}.pdf`,
      });
    } catch {
      setError('รวมไฟล์ PDF ไม่สำเร็จ ไฟล์อาจถูกเข้ารหัสหรือเสียหาย');
    } finally {
      setIsMerging(false);
    }
  }

  function downloadMergedFile() {
    if (!mergedFile) return;

    const link = document.createElement('a');
    link.href = mergedFile.url;
    link.download = mergedFile.name;
    link.click();
  }

  return (
    <AppLayout title="รวมไฟล์ PDF" noCard>
      <div className="pdf-merge-page">
  

        <div className="pdf-merge-grid">
          <section className="pdf-merge-upload-card">
            <div className="pdf-section-title">
              <span>ขั้นตอนที่ 1</span>
              <h3>อัปโหลดไฟล์</h3>
              <p>รองรับไฟล์ PDF หลายไฟล์ สามารถเพิ่มซ้ำได้ตามต้องการ</p>
            </div>

            <PdfDropzone onFilesAdded={(e) => addFiles(e)} className="pdf-merge-dropzone" />
          </section>

          <section className="pdf-merge-list-card">
            <div className="pdf-section-title pdf-section-title-row">
              <div>
                <span>ขั้นตอนที่ 2</span>
                <h3>จัดลำดับไฟล์</h3>
                <p>ตรวจสอบไฟล์ก่อนรวม และลบไฟล์ที่ไม่ต้องการออกจากรายการ</p>
              </div>

              <div className="pdf-merge-actions">
                <button className="merge-btn" onClick={mergeFiles} disabled={!files.length || isMerging}>
                  {isMerging ? 'กำลังรวม...' : 'รวมไฟล์ PDF'}
                </button>
                <button className="secondary-btn" onClick={() => setIsPreviewOpen(true)} disabled={!mergedFile}>
                  ดูตัวอย่าง
                </button>
                <button className="secondary-btn" onClick={downloadMergedFile} disabled={!mergedFile}>
                  ดาวน์โหลด
                </button>
              </div>
            </div>

            {error && <div className="pdf-merge-alert">{error}</div>}
            {mergedFile && <div className="pdf-merge-success">รวมไฟล์สำเร็จ กดดาวน์โหลดเพื่อบันทึกไฟล์</div>}

            <div className="pdf-merge-table">
              <table className="pdf-merge-file-table">
                <colgroup>
                  <col className="pdf-merge-col-index" />
                  <col className="pdf-merge-col-name" />
                  <col className="pdf-merge-col-pages" />
                  <col className="pdf-merge-col-size" />
                  <col className="pdf-merge-col-actions" />
                </colgroup>
                <thead>
                  <tr>
                    <th>ลำดับ</th>
                    <th>ชื่อไฟล์</th>
                    <th>หน้าที่ต้องการรวม</th>
                    <th>ขนาดไฟล์</th>
                    <th>จัดการ</th>
                  </tr>
                </thead>
                <tbody>
                  {pagedFiles.length ? pagedFiles.map((item, index) => {
                    const absoluteIndex = pageStart + index;

                    return (
                    <tr key={item.id}>
                      <td className="row-index">{absoluteIndex + 1}</td>
                      <td>
                        <div className="file-name-cell">
                          <strong>{item.file.name}</strong>
                          <span>{item.pageCount} หน้า</span>
                        </div>
                      </td>
                      <td>
                        <div className="pdf-page-range">
                          <label>
                            จาก
                            <input
                              type="number"
                              min="1"
                              max={item.pageCount}
                              value={item.pageFrom}
                              onChange={(event) => updatePageRange(item.id, 'pageFrom', event.target.value)}
                            />
                          </label>
                          <label>
                            ถึง
                            <input
                              type="number"
                              min="1"
                              max={item.pageCount}
                              value={item.pageTo}
                              onChange={(event) => updatePageRange(item.id, 'pageTo', event.target.value)}
                            />
                          </label>
                        </div>
                      </td>
                      <td>{fmtSize(item.file.size)}</td>
                      <td>
                        <div className="pdf-merge-row-actions">
                          <button type="button" className="action-btn" onClick={() => moveFile(item.id, -1)} disabled={absoluteIndex === 0}>ขึ้น</button>
                          <button type="button" className="action-btn" onClick={() => moveFile(item.id, 1)} disabled={absoluteIndex === files.length - 1}>ลง</button>
                          <button type="button" className="action-btn" onClick={() => openFilePreview(item.file)}>ดู</button>
                          <button type="button" className="action-btn action-btn-danger" onClick={() => removeFile(item.id)}>ลบ</button>
                        </div>
                      </td>
                    </tr>
                    );
                  }) : (
                    <tr>
                      <td className="scanner-empty-row" colSpan="5">ยังไม่มีไฟล์</td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            {files.length > pageSize && (
              <div className="pagination pdf-merge-pagination">
                <div className="page-info">หน้า {page} จาก {totalPages} | แสดงหน้าละ 3 ไฟล์</div>
                <button type="button" className="page-btn" onClick={() => setPage(1)} disabled={page === 1}>«</button>
                <button type="button" className="page-btn" onClick={() => setPage((current) => Math.max(1, current - 1))} disabled={page === 1}>‹</button>
                <button type="button" className="page-btn" onClick={() => setPage((current) => Math.min(totalPages, current + 1))} disabled={page === totalPages}>›</button>
                <button type="button" className="page-btn" onClick={() => setPage(totalPages)} disabled={page === totalPages}>»</button>
              </div>
            )}
          </section>
        </div>

        {isPreviewOpen && mergedFile && (
          <div className="pdf-preview-modal" role="dialog" aria-modal="true" aria-label="ดูตัวอย่าง PDF">
            <div className="pdf-preview-backdrop" onClick={() => setIsPreviewOpen(false)} />
            <div className="pdf-preview-panel">
              <div className="pdf-preview-header">
                <div>
                  <span>PDF Preview</span>
                  <strong>{mergedFile.name}</strong>
                </div>
                <button type="button" className="pdf-preview-close" onClick={() => setIsPreviewOpen(false)}>ปิด</button>
              </div>
              <iframe className="pdf-preview-frame" src={mergedFile.url} title={mergedFile.name} />
            </div>
          </div>
        )}

        {previewFile && (
          <div className="pdf-preview-modal" role="dialog" aria-modal="true" aria-label="ดูไฟล์ PDF">
            <div className="pdf-preview-backdrop" onClick={() => setPreviewFile(null)} />
            <div className="pdf-preview-panel">
              <div className="pdf-preview-header">
                <div>
                  <span>PDF Preview</span>
                  <strong>{previewFile.name}</strong>
                </div>
                <button type="button" className="pdf-preview-close" onClick={() => setPreviewFile(null)}>ปิด</button>
              </div>
              <iframe className="pdf-preview-frame" src={previewFile.url} title={previewFile.name} />
            </div>
          </div>
        )}
      </div>
    </AppLayout>
  );
}
