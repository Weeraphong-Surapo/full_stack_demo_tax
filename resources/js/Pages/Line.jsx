import { Inertia } from '@inertiajs/inertia';
import React, { useEffect, useMemo, useState } from 'react';
import AppLayout from '../Layouts/AppLayout';
import PdfFileList from '../Components/PdfFileList';

const lineTabs = [
  { value: 'ขาย', label: 'บิลขาย' },
  { value: 'ซื้อ', label: 'บิลซื้อ' },
  { value: 'รับ', label: 'รับเงิน', disabled: true },
  { value: 'จ่าย', label: 'จ่ายเงิน', disabled: true },
  { value: 'รายการเดินบัญชี', label: 'รายการเดินบัญชี' },
  { value: 'ฝาก', label: 'ฝากเงิน' },
  { value: 'ถอน', label: 'ถอนเงิน' },
];

function csvValue(value) {
  const text = value == null || value === '' ? '-' : String(value);
  return `"${text.replace(/"/g, '""')}"`;
}

export default function Line({ scanItems = [], scanTab = 'ขาย' }) {
  const defaultTab = lineTabs.some((tab) => tab.value === scanTab) ? scanTab : lineTabs[0].value;
  const [activeTab, setActiveTab] = useState(defaultTab);
  const tabCounts = useMemo(() => lineTabs.reduce((counts, tab) => {
    counts[tab.value] = scanItems.filter((item) => item.scan_tab === tab.value).length;
    return counts;
  }, {}), [scanItems]);
  const filteredItems = scanItems.filter((item) => item.scan_tab === activeTab);
  const activeTabLabel = lineTabs.find((tab) => tab.value === activeTab)?.label || activeTab;
  const tableFiles = useMemo(() => filteredItems.flatMap((item) => (
    (item.results || []).map((result, index) => ({
      id: `${item.id}-${index}`,
      file: {
        name: item.file_name,
        size: 0,
        type: item.mime_type,
      },
      data: result.data || {},
    }))
  )), [filteredItems]);

  function refreshLineCache() {
    Inertia.reload({
      only: ['scanItems', 'scanTab'],
      preserveScroll: true,
      preserveState: true,
    });
  }

  useEffect(() => {
    const timer = window.setInterval(refreshLineCache, 10000);

    return () => window.clearInterval(timer);
  }, []);

  function exportCsv() {
    if (!tableFiles.length) return;

    const columns = Object.keys(tableFiles[0].data || {});
    const rows = tableFiles.map((item, index) => [
      index + 1,
      item.file.name,
      ...columns.map((column) => item.data?.[column] || '-'),
    ]);
    const csv = [['ลำดับ', 'ชื่อไฟล์', ...columns], ...rows]
      .map((row) => row.map(csvValue).join(','))
      .join('\n');
    const blob = new Blob([`\uFEFF${csv}`], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');

    link.href = url;
    link.download = `line-scan-${activeTabLabel}-${Date.now()}.csv`;
    link.click();
    URL.revokeObjectURL(url);
  }

  async function clearActiveTabData() {
    if (!filteredItems.length) return;

    const confirmed = window.confirm(`ล้างข้อมูลทั้งหมดในแท็บ ${activeTabLabel} ใช่ไหม?`);
    if (!confirmed) return;

    await window.axios.post('/line/clear-tab', { tab: activeTab });
    refreshLineCache();
  }

  return (
    <AppLayout title="Line" noCard>
      <div className="line-page">

        <div className="line-toolbar">
          <button type="button" className="scanner-preview-btn" onClick={clearActiveTabData} disabled={!filteredItems.length}>
            Clear Data
          </button>
          <button type="button" className="scanner-export-btn" onClick={exportCsv} disabled={!tableFiles.length}>
            Export CSV
          </button>
        </div>

        <div className="line-tabs" role="tablist" aria-label="ประเภทผลสแกนจาก LINE">
          {lineTabs.map((tab) => (
            <button
              key={tab.value}
              type="button"
              role="tab"
              aria-selected={activeTab === tab.value}
              aria-disabled={tab.disabled || undefined}
              disabled={tab.disabled}
              title={tab.disabled ? 'ปิดใช้งานชั่วคราว' : undefined}
              className={`line-tab ${activeTab === tab.value ? 'active' : ''} ${tab.disabled ? 'disabled' : ''}`}
              onClick={() => {
                if (!tab.disabled) setActiveTab(tab.value);
              }}
            >
              <span>{tab.label}</span>
              <small>{tabCounts[tab.value] || 0}</small>
            </button>
          ))}
        </div>

        <section className="line-cache-card">
          <div className="scanner-simple-table line-table-wrap">
            <PdfFileList
              files={tableFiles}
              activeTab={activeTab}
              pageSize={10}
              showActions={false}
              resizableAllColumns
            />
          </div>
        </section>
      </div>
    </AppLayout>
  );
}
