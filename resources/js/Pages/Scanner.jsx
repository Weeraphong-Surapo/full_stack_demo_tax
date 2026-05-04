import { PDFDocument } from 'pdf-lib';
import React, { useEffect, useRef, useState } from 'react';
import AppLayout from '../Layouts/AppLayout';
import PdfDropzone from '../Components/PdfDropzone';
import PdfFileList from '../Components/PdfFileList';

const scannerTabs = [
  { value: 'ขาย', label: 'บิลขาย' },
  { value: 'ซื้อ', label: 'บิลซื้อ' },
  { value: 'รับ', label: 'รับเงิน', disabled: true },
  { value: 'จ่าย', label: 'จ่ายเงิน', disabled: true },
  { value: 'รายการเดินบัญชี', label: 'รายการเดินบัญชี' },
  { value: 'ฝาก', label: 'ฝากเงิน' },
  { value: 'ถอน', label: 'ถอนเงิน' },
];
const salesColumns = ['วันที่', 'เลขที่ใบแจ้งหนี้', 'Buyer (ผู้ซื้อ)', 'TAX ID', 'ก่อน VAT', 'VAT', 'ยอดรวมสุทธิ', 'รหัสบัญชี', 'หมายเหตุ'];
const purchaseColumns = ['วันที่', 'เลขที่ใบแจ้งหนี้', 'Seller (ผู้ขาย)', 'TAX ID', 'ก่อน VAT', 'VAT', 'ยอดรวมสุทธิ', 'รหัสบัญชี', 'หมายเหตุ'];
const paymentColumns = ['วันที่', 'ประเภท', 'รายละเอียดรายการ', 'จำนวน', 'รหัสบัญชี', 'หมายเหตุ'];
const bankColumns = ['วันที่', 'ประเภท', 'รายละเอียดรายการ', 'รายรับ', 'รายจ่าย', 'ยอดคงเหลือ', 'หมายเหตุ'];
const depositColumns = ['วันที่', 'รายละเอียดรายการ', 'ยอดฝาก', 'ยอดคงเหลือ', 'หมายเหตุ'];
const withdrawColumns = ['วันที่', 'รายละเอียดรายการ', 'ยอดถอน', 'ยอดคงเหลือ', 'หมายเหตุ'];
const MAX_FAST_PARSER_UPLOAD_BYTES = 35 * 1024 * 1024;
const MAX_CHUNK_UPLOAD_BYTES = 30 * 1024 * 1024;

function columnsForTab(tab) {
  if (tab === 'รายการเดินบัญชี') return bankColumns;
  if (tab === 'ฝาก') return depositColumns;
  if (tab === 'ถอน') return withdrawColumns;
  if (tab === 'รับ' || tab === 'จ่าย') return paymentColumns;
  if (tab === 'ซื้อ') return purchaseColumns;
  return salesColumns;
}

function csvValue(value) {
  const text = value == null || value === '' ? '-' : String(value);
  return `"${text.replace(/"/g, '""')}"`;
}

function formatDuration(seconds) {
  if (!Number.isFinite(seconds) || seconds <= 0) return 'น้อยกว่า 1 วิ';
  const rounded = Math.ceil(seconds);
  const minutes = Math.floor(rounded / 60);
  const remainSeconds = rounded % 60;

  if (minutes <= 0) return `${remainSeconds} วิ`;
  if (remainSeconds === 0) return `${minutes} นาที`;
  return `${minutes} นาที ${remainSeconds} วิ`;
}

function progressText({ completedChunks, totalChunks, startedAt }) {
  const elapsedSeconds = (Date.now() - startedAt) / 1000;
  const percent = Math.round((completedChunks / totalChunks) * 100);
  const averageSeconds = elapsedSeconds / Math.max(1, completedChunks);
  const remainingSeconds = averageSeconds * Math.max(0, totalChunks - completedChunks);

  return `กำลังสแกน ${percent}% | เหลือประมาณ ${formatDuration(remainingSeconds)} | ใช้ไปแล้ว ${formatDuration(elapsedSeconds)}`;
}

function isPdfFile(file) {
  return file?.type === 'application/pdf' || file?.name?.toLowerCase().endsWith('.pdf');
}

function fileKey(file) {
  return [file?.name, file?.size, file?.lastModified].join('|');
}

function uniqueFileItems(fileItems) {
  const seen = new Set();

  return fileItems.filter((item) => {
    if (!item.file) return false;

    const key = fileKey(item.file);
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

function totalFileSize(fileItems) {
  return uniqueFileItems(fileItems).reduce((total, item) => total + (item.file?.size || 0), 0);
}

export default function Scanner() {
  const dropzoneRef = useRef(null);
  const [files, setFiles] = useState([]);
  const [activeTab, setActiveTab] = useState(scannerTabs[0].value);
  const [isScanning, setIsScanning] = useState(false);
  const [scanError, setScanError] = useState('');
  const [scanProgress, setScanProgress] = useState('');
  const [uploadedPreview, setUploadedPreview] = useState(null);

  useEffect(() => {
    if (!uploadedPreview) return undefined;

    function handleKeyDown(event) {
      if (event.key === 'Escape') setUploadedPreview(null);
    }

    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('keydown', handleKeyDown);
      URL.revokeObjectURL(uploadedPreview.url);
    };
  }, [uploadedPreview]);

  function handleFilesAdded(newFiles) {
    const arr = Array.from(newFiles).map((f, i) => ({ id: Date.now() + Math.random() + i, file: f, data: null }));
    setFiles((prev) => [...prev, ...arr]);
    setScanError('');
  }

  function removeFile(id) {
    setFiles((prev) => prev.filter((f) => f.id !== id));
    setUploadedPreview(null);
  }

  function updateScannedValue(id, column, value) {
    setFiles((prev) => prev.map((item) => {
      if (item.id !== id) return item;

      return {
        ...item,
        data: {
          ...(item.data || {}),
          [column]: value,
        },
      };
    }));
  }

  function changeTab(tab) {
    if (scannerTabs.find((item) => item.value === tab)?.disabled) return;

    setActiveTab(tab);
    setScanError('');
    setScanProgress('');
    setFiles((prev) => uniqueFileItems(prev).map((item) => ({ ...item, data: null })));
  }

  function isPagedBankScan() {
    return activeTab === 'รายการเดินบัญชี' || activeTab === 'ฝาก' || activeTab === 'ถอน';
  }

  function isFastInvoiceScan() {
    return activeTab === 'ขาย' || activeTab === 'ซื้อ';
  }

  async function requestScan(uploadFiles = uniqueFileItems(files).map(({ file }) => file), options = {}) {
    const formData = new FormData();
    formData.append('active_tab', activeTab);
    uploadFiles.forEach((file) => {
      formData.append('files[]', file);
    });

    if (options.pageStart) {
      formData.append('scan_page_start', options.pageStart);
      formData.append('scan_chunk_size', 3);
    }

    if (options.skipPdfSplit) {
      formData.append('skip_pdf_split', '1');
    }

    if (options.parserOnly) {
      formData.append('parser_only', '1');
    }

    return window.axios.post('/scan-files', formData, {
      headers: { 'Content-Type': 'multipart/form-data' },
    });
  }

  async function makePdfChunk(sourcePdf, sourceFileName, startIndex, endIndex) {
    const chunkPdf = await PDFDocument.create();
    const copiedPages = await chunkPdf.copyPages(
      sourcePdf,
      Array.from({ length: endIndex - startIndex }, (_, index) => startIndex + index)
    );

    copiedPages.forEach((page) => chunkPdf.addPage(page));

    const chunkBytes = await chunkPdf.save();
    return new File([chunkBytes], sourceFileName, { type: 'application/pdf' });
  }

  async function splitPdfIntoJobs(fileItem, fileOrder, chunkSize = 10) {
    const bytes = await fileItem.file.arrayBuffer();
    const sourcePdf = await PDFDocument.load(bytes);
    const totalPages = sourcePdf.getPageCount();
    const jobs = [];

    for (let startIndex = 0; startIndex < totalPages;) {
      let pagesPerChunk = Math.min(chunkSize, totalPages - startIndex);
      let endIndex = Math.min(totalPages, startIndex + pagesPerChunk);
      let chunkFile = await makePdfChunk(sourcePdf, fileItem.file.name, startIndex, endIndex);

      while (chunkFile.size > MAX_CHUNK_UPLOAD_BYTES && pagesPerChunk > 1) {
        pagesPerChunk = Math.max(1, Math.floor(pagesPerChunk / 2));
        endIndex = Math.min(totalPages, startIndex + pagesPerChunk);
        chunkFile = await makePdfChunk(sourcePdf, fileItem.file.name, startIndex, endIndex);
      }

      jobs.push({
        label: fileItem.file.name,
        fileOrder,
        jobOrder: jobs.length,
        pageStart: startIndex + 1,
        pageEnd: endIndex,
        pageTotal: totalPages,
        files: [chunkFile],
      });

      startIndex = endIndex;
    }

    return jobs;
  }

  async function createScanJobs(chunkSize = 10) {
    if (!isPagedBankScan()) {
      return [{
        label: 'ไฟล์ทั้งหมด',
        files: uniqueFileItems(files).map(({ file }) => file),
      }];
    }

    const jobs = [];

    for (const [fileOrder, item] of uniqueFileItems(files).entries()) {
      if (isPdfFile(item.file)) {
        jobs.push(...await splitPdfIntoJobs(item.file ? item : { file: item }, fileOrder, chunkSize));
      } else {
        jobs.push({
          label: item.file.name,
          fileOrder,
          jobOrder: 0,
          files: [item.file],
        });
      }
    }

    return jobs;
  }

  async function scanJobs(jobs, options, concurrency = 3) {
    const chunks = [];
    const failures = [];
    let completedChunks = options.completedChunks;

    for (let index = 0; index < jobs.length; index += concurrency) {
      const group = jobs.slice(index, index + concurrency);

      setScanProgress(`กำลังสแกน... | เหลือประมาณกำลังคำนวณ`);

      const settled = await Promise.allSettled(group.map(async (job) => {
        const response = await requestScan(job.files, { skipPdfSplit: true });
        return {
          job,
          meta: response.data.scan_meta || {},
          results: response.data.results || [],
        };
      }));

      settled.forEach((item, settledIndex) => {
        const job = group[settledIndex];

        if (item.status === 'fulfilled') {
          chunks.push(item.value);
          completedChunks += 1;

          setScanProgress(progressText({
            completedChunks,
            totalChunks: options.totalChunks,
            startedAt: options.startedAt,
          }));
        } else {
          completedChunks += 1;
          failures.push({
            pageStart: job.pageStart || job.label,
            message: item.reason?.response?.data?.detail || item.reason?.response?.data?.message || item.reason?.message || 'สแกนช่วงหน้านี้ไม่สำเร็จ',
          });
        }
      });
    }

    chunks.sort((a, b) => (
      (a.job.fileOrder || 0) - (b.job.fileOrder || 0)
      || (a.job.jobOrder || 0) - (b.job.jobOrder || 0)
      || (a.job.pageStart || 0) - (b.job.pageStart || 0)
    ));

    return {
      results: chunks.flatMap((chunk) => chunk.results),
      failures,
      completedChunks,
    };
  }

  async function scanFiles() {
    if (!files.length || isScanning) return;

    setIsScanning(true);
    setScanError('');
    setScanProgress('');

    try {
      const startedAt = Date.now();
      let results = [];
      let failures = [];

      if (isPagedBankScan()) {
        if (totalFileSize(files) <= MAX_FAST_PARSER_UPLOAD_BYTES) {
          setScanProgress(`กำลังอ่าน${activeTab}แบบเร็ว...`);
          const fastResponse = await requestScan(uniqueFileItems(files).map(({ file }) => file), {
            skipPdfSplit: true,
            parserOnly: true,
          });

          if (!fastResponse.data.parser_fallback_required) {
            results = fastResponse.data.results || [];
          } else {
            setScanProgress('อ่านแบบเร็วไม่ได้ กำลังแบ่ง PDF เป็นไฟล์ย่อย...');
            const jobs = await createScanJobs(1);
            const totalChunks = jobs.length;

            setScanProgress('กำลังเริ่มสแกน... | เหลือประมาณกำลังคำนวณ');

            const scanned = await scanJobs(jobs, {
              completedChunks: 0,
              totalChunks,
              startedAt,
            }, 3);

            results = scanned.results;
            failures = scanned.failures;
          }
        } else {
          setScanProgress('ไฟล์ใหญ่เกินอ่านแบบเร็ว กำลังแบ่ง PDF เป็นไฟล์ย่อย...');
          const jobs = await createScanJobs(3);
          const totalChunks = jobs.length;

          setScanProgress('กำลังเริ่มสแกน... | เหลือประมาณกำลังคำนวณ');

          const scanned = await scanJobs(jobs, {
            completedChunks: 0,
            totalChunks,
            startedAt,
          }, 3);

          results = scanned.results;
          failures = scanned.failures;
        }
      } else if (isFastInvoiceScan() && totalFileSize(files) <= MAX_FAST_PARSER_UPLOAD_BYTES) {
        setScanProgress(`กำลังอ่าน${activeTab === 'ซื้อ' ? 'บิลซื้อ' : 'บิลขาย'}แบบเร็ว...`);
        const fastResponse = await requestScan(uniqueFileItems(files).map(({ file }) => file), {
          skipPdfSplit: true,
          parserOnly: true,
        });

        if (!fastResponse.data.parser_fallback_required) {
          results = fastResponse.data.results || [];
        } else {
          setScanProgress('อ่านแบบเร็วไม่ได้ กำลังสแกนด้วย AI...');
          const response = await requestScan();
          results = response.data.results || [];
        }
      } else {
        const response = await requestScan();
        results = response.data.results || [];
      }

      setFiles((prev) => {
        if (isPagedBankScan()) {
          return results.map((result, index) => {
            const sourceFile = prev.find((item) => item.file.name === result.file_name) || prev[0];

            return {
              id: `${sourceFile?.id || Date.now()}-${index}`,
              file: sourceFile?.file,
              data: result.data || null,
            };
          }).filter((item) => item.file);
        }

        return prev.map((item, index) => ({
          ...item,
          data: results[index]?.data || null,
        }));
      });

      if (failures.length) {
        setScanError(`สแกนไม่ครบ ${failures.length} ชุดหน้า: ${failures.map((failure) => failure.pageStart).join(', ')}`);
      } else if (isPagedBankScan()) {
        setScanProgress(`สแกนเสร็จแล้ว | ใช้เวลารวม ${formatDuration((Date.now() - startedAt) / 1000)}`);
      } else if (isFastInvoiceScan()) {
        setScanProgress(`สแกนเสร็จแล้ว | ใช้เวลารวม ${formatDuration((Date.now() - startedAt) / 1000)}`);
      }
    } catch (error) {
      const message = error.response?.data?.detail || error.response?.data?.message || 'สแกนไฟล์ไม่สำเร็จ กรุณาลองใหม่อีกครั้ง';
      setScanError(message);
    } finally {
      setIsScanning(false);
    }
  }

  function exportCsv() {
    const scannedFiles = files.filter((item) => item.data);
    if (!scannedFiles.length) return;

    const columns = columnsForTab(activeTab);
    const header = ['ลำดับ', ...columns];
    const rows = scannedFiles.map((item, index) => [
      index + 1,
      ...columns.map((column) => item.data?.[column] || '-'),
    ]);
    const csv = [header, ...rows]
      .map((row) => row.map(csvValue).join(','))
      .join('\n');
    const blob = new Blob([`\uFEFF${csv}`], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');

    link.href = url;
    link.download = `scan-${activeTab}-${Date.now()}.csv`;
    link.click();
    URL.revokeObjectURL(url);
  }

  function openUploadedPreview() {
    const latestFile = files[files.length - 1]?.file;
    if (!latestFile) return;

    setUploadedPreview({
      name: latestFile.name,
      type: latestFile.type,
      url: URL.createObjectURL(latestFile),
    });
  }

  return (
    <AppLayout title="Scanner" noCard>
      <div className="scanner-simple-page">
        <div className="scanner-tabs" role="tablist" aria-label="ประเภทเอกสาร">
          {scannerTabs.map((tab) => (
            <button
              key={tab.value}
              type="button"
              role="tab"
              aria-selected={activeTab === tab.value}
              aria-disabled={tab.disabled || undefined}
              disabled={tab.disabled}
              title={tab.disabled ? 'ปิดใช้งานชั่วคราว' : undefined}
              className={`scanner-tab ${activeTab === tab.value ? 'active' : ''} ${tab.disabled ? 'disabled' : ''}`}
              onClick={() => changeTab(tab.value)}
            >
              {tab.label}
            </button>
          ))}
        </div>

        <div className="scanner-simple-toolbar">
          <button
            type="button"
            className="scanner-upload-btn"
            onClick={() => dropzoneRef.current && dropzoneRef.current.open()}
          >
            อัปโหลดไฟล์
          </button>
          <button type="button" className="scanner-preview-btn" onClick={openUploadedPreview} disabled={!files.length}>
            ดูไฟล์
          </button>
          <button type="button" className="scanner-scan-btn" onClick={scanFiles} disabled={!files.length || isScanning}>
            {isScanning ? 'กำลังสแกน...' : 'สแกน'}
          </button>
          <button type="button" className="scanner-export-btn" onClick={exportCsv} disabled={!files.some((item) => item.data)}>
            Export CSV
          </button>
        </div>

        {scanProgress && <div className="scanner-scan-progress">{scanProgress}</div>}
        {scanError && <div className="scanner-scan-error">{scanError}</div>}

        <div className="scanner-hidden-upload">
          <PdfDropzone
            ref={dropzoneRef}
            onFilesAdded={handleFilesAdded}
            accept="application/pdf,image/png,image/jpeg,image/webp"
            icon="🧾"
            title="วางหรือเลือกไฟล์เอกสาร"
            subtitle="รองรับ PDF, JPG, PNG และ WebP"
          />
        </div>

        <div className="scanner-simple-table">
          <PdfFileList
            files={files}
            onRemove={removeFile}
            onUpdateData={updateScannedValue}
            activeTab={activeTab}
            isLoading={isScanning}
          />
        </div>

        {uploadedPreview && (
          <div className="pdf-preview-modal" role="dialog" aria-modal="true" aria-label="ดูไฟล์ที่อัปโหลด">
            <div className="pdf-preview-backdrop" onClick={() => setUploadedPreview(null)} />
            <div className="pdf-preview-panel">
              <div className="pdf-preview-header">
                <div>
                  <span>Uploaded File</span>
                  <strong>{uploadedPreview.name}</strong>
                </div>
                <button type="button" className="pdf-preview-close" onClick={() => setUploadedPreview(null)}>ปิด</button>
              </div>
              {uploadedPreview.type?.startsWith('image/') ? (
                <div className="pdf-preview-image-wrap">
                  <img className="pdf-preview-image" src={uploadedPreview.url} alt={uploadedPreview.name} />
                </div>
              ) : (
                <iframe className="pdf-preview-frame" src={uploadedPreview.url} title={uploadedPreview.name} />
              )}
            </div>
          </div>
        )}
      </div>
    </AppLayout>
  );
}
