import React, { useMemo, useState } from 'react';
import AppLayout from '../Layouts/AppLayout';

const platformTheme = {
  Lazada: { title: 'Lazada', accent: '#1a4cff', shop: 'D-Star Official Store' },
  Shopee: { title: 'Shopee', accent: '#ee4d2d', shop: 'D-Star Shopee Mall' },
  TikTok: { title: 'TikTok', accent: '#111827', shop: 'D-Star TikTok Shop' },
};

const tabs = [
  { value: 'orders', label: 'คำสั่งซื้อ' },
  { value: 'settlements', label: 'ยอดรับเงิน' },
  { value: 'fees', label: 'ค่าธรรมเนียม' },
  { value: 'accounting', label: 'รายการบัญชี' },
];

const mockRows = {
  orders: [
    { date: '03/05/2026', orderNo: 'ORD-260503-001', customer: 'บริษัท เอ็มเอ็น โลจิสติกส์', product: 'บริการขนส่งสินค้า', qty: 1, gross: 12500, fee: 650, net: 11850, status: 'จัดส่งแล้ว' },
    { date: '03/05/2026', orderNo: 'ORD-260503-002', customer: 'คุณวราภรณ์', product: 'แพ็กเกจขนส่งรายเดือน', qty: 2, gross: 8400, fee: 420, net: 7980, status: 'รอชำระเงิน' },
    { date: '02/05/2026', orderNo: 'ORD-260502-014', customer: 'บจก. แอลฟ่า เทรดดิ้ง', product: 'ค่าบริการคลังสินค้า', qty: 1, gross: 15900, fee: 795, net: 15105, status: 'สำเร็จ' },
    { date: '02/05/2026', orderNo: 'ORD-260502-011', customer: 'คุณภัทร', product: 'บริการขนส่งด่วน', qty: 3, gross: 3600, fee: 180, net: 3420, status: 'คืนเงินบางส่วน' },
  ],
  settlements: [
    { date: '04/05/2026', statementNo: 'STM-20260504-01', revenue: 40400, fee: 2045, adjustment: 0, payout: 38355, paid: 'โอนเข้าบัญชีแล้ว' },
    { date: '03/05/2026', statementNo: 'STM-20260503-01', revenue: 28100, fee: 1432, adjustment: -250, payout: 26418, paid: 'รอโอน' },
    { date: '02/05/2026', statementNo: 'STM-20260502-01', revenue: 52750, fee: 2680, adjustment: 120, payout: 50190, paid: 'โอนเข้าบัญชีแล้ว' },
  ],
  fees: [
    { date: '03/05/2026', type: 'Commission Fee', ref: 'ORD-260503-001', amount: 500, vat: 35, note: 'ค่าคอมมิชชั่น marketplace' },
    { date: '03/05/2026', type: 'Payment Fee', ref: 'ORD-260503-001', amount: 150, vat: 10.5, note: 'ค่าธรรมเนียมรับชำระเงิน' },
    { date: '02/05/2026', type: 'Campaign Fee', ref: 'ADS-260502-03', amount: 890, vat: 62.3, note: 'ค่าโปรโมชันสินค้า' },
    { date: '02/05/2026', type: 'Shipping Subsidy', ref: 'ORD-260502-011', amount: -120, vat: 0, note: 'ส่วนลดค่าส่งจาก platform' },
  ],
  accounting: [
    { date: '03/05/2026', docNo: 'JV-260503-001', account: 'รายได้จากการขายออนไลน์', debit: 0, credit: 12500, note: 'บันทึกรายได้จากคำสั่งซื้อ' },
    { date: '03/05/2026', docNo: 'JV-260503-002', account: 'ค่าธรรมเนียมการขาย', debit: 650, credit: 0, note: 'บันทึกค่าธรรมเนียม marketplace' },
    { date: '04/05/2026', docNo: 'RV-260504-001', account: 'ธนาคาร', debit: 38355, credit: 0, note: 'รับเงินจาก marketplace' },
    { date: '04/05/2026', docNo: 'RV-260504-001', account: 'ลูกหนี้ marketplace', debit: 0, credit: 38355, note: 'ตัดยอดรอรับชำระ' },
  ],
};

const columnsByTab = {
  orders: [
    ['date', 'วันที่'],
    ['orderNo', 'เลขคำสั่งซื้อ'],
    ['customer', 'ลูกค้า'],
    ['product', 'สินค้า/บริการ'],
    ['qty', 'จำนวน'],
    ['gross', 'ยอดขาย'],
    ['fee', 'ค่าธรรมเนียม'],
    ['net', 'ยอดสุทธิ'],
    ['status', 'สถานะ'],
  ],
  settlements: [
    ['date', 'วันที่'],
    ['statementNo', 'เลขรอบจ่ายเงิน'],
    ['revenue', 'รายรับรวม'],
    ['fee', 'ค่าธรรมเนียม'],
    ['adjustment', 'ปรับปรุง'],
    ['payout', 'ยอดโอนสุทธิ'],
    ['paid', 'สถานะ'],
  ],
  fees: [
    ['date', 'วันที่'],
    ['type', 'ประเภทค่าใช้จ่าย'],
    ['ref', 'อ้างอิง'],
    ['amount', 'จำนวนเงิน'],
    ['vat', 'VAT'],
    ['note', 'หมายเหตุ'],
  ],
  accounting: [
    ['date', 'วันที่'],
    ['docNo', 'เลขเอกสาร'],
    ['account', 'บัญชี'],
    ['debit', 'เดบิต'],
    ['credit', 'เครดิต'],
    ['note', 'หมายเหตุ'],
  ],
};

function money(value) {
  if (typeof value !== 'number') return value || '-';
  return value.toLocaleString('th-TH', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function csvValue(value) {
  const text = value == null || value === '' ? '-' : String(value);
  return `"${text.replace(/"/g, '""')}"`;
}

export default function Lazada({ platform = 'Lazada' }) {
  const theme = platformTheme[platform] || platformTheme.Lazada;
  const [activeTab, setActiveTab] = useState('orders');
  const [search, setSearch] = useState('');
  const rows = mockRows[activeTab] || [];
  const columns = columnsByTab[activeTab] || [];
  const filteredRows = useMemo(() => {
    const keyword = search.trim().toLowerCase();
    if (!keyword) return rows;

    return rows.filter((row) => Object.values(row).some((value) => String(value).toLowerCase().includes(keyword)));
  }, [rows, search]);
  const summary = useMemo(() => {
    const orders = mockRows.orders;
    const settlements = mockRows.settlements;
    const totalSales = orders.reduce((sum, row) => sum + row.gross, 0);
    const totalFees = orders.reduce((sum, row) => sum + row.fee, 0);
    const totalPayout = settlements.reduce((sum, row) => sum + row.payout, 0);

    return { totalSales, totalFees, totalPayout, orderCount: orders.length };
  }, []);

  function exportCsv() {
    const csv = [['ลำดับ', ...columns.map((column) => column[1])], ...filteredRows.map((row, index) => [
      index + 1,
      ...columns.map(([key]) => money(row[key])),
    ])]
      .map((row) => row.map(csvValue).join(','))
      .join('\n');
    const blob = new Blob([`\uFEFF${csv}`], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');

    link.href = url;
    link.download = `${platform.toLowerCase()}-${activeTab}-mockup.csv`;
    link.click();
    URL.revokeObjectURL(url);
  }

  return (
    <AppLayout title={theme.title} noCard>
      <div className="lazada-page">
        <section className="marketplace-hero" style={{ '--marketplace-accent': theme.accent }}>
          <div>
            <span>Marketplace Accounting Demo</span>
            <h2>{theme.title} Mockup Data</h2>
            <p>ตัวอย่างข้อมูลสำหรับนำเสนอระบบบัญชี: คำสั่งซื้อ ยอดรับเงิน ค่าธรรมเนียม และรายการบัญชี</p>
          </div>
          <div className="marketplace-shop-card">
            <span>ร้านค้า</span>
            <strong>{theme.shop}</strong>
            <small>ข้อมูลตัวอย่าง ไม่เชื่อมต่อ API จริง</small>
          </div>
        </section>

        <div className="marketplace-summary-grid">
          <div className="marketplace-summary-card">
            <span>ยอดขายรวม</span>
            <strong>{money(summary.totalSales)}</strong>
          </div>
          <div className="marketplace-summary-card">
            <span>ค่าธรรมเนียม</span>
            <strong>{money(summary.totalFees)}</strong>
          </div>
          <div className="marketplace-summary-card">
            <span>ยอดโอนสุทธิ</span>
            <strong>{money(summary.totalPayout)}</strong>
          </div>
          <div className="marketplace-summary-card">
            <span>คำสั่งซื้อ</span>
            <strong>{summary.orderCount}</strong>
          </div>
        </div>

        <div className="lazada-tabs" role="tablist" aria-label={`${theme.title} demo tabs`}>
          {tabs.map((tab) => (
            <button
              key={tab.value}
              type="button"
              role="tab"
              aria-selected={activeTab === tab.value}
              className={`lazada-tab ${activeTab === tab.value ? 'active' : ''}`}
              onClick={() => setActiveTab(tab.value)}
            >
              {tab.label}
            </button>
          ))}
        </div>

        <div className="lazada-toolbar">
          <input value={search} placeholder="ค้นหา mockup data..." onChange={(event) => setSearch(event.target.value)} />
          <button type="button" className="scanner-export-btn" onClick={exportCsv} disabled={!filteredRows.length}>Export CSV</button>
        </div>

        <section className="lazada-table-card">
          <div className="lazada-table-title">
            <strong>{tabs.find((tab) => tab.value === activeTab)?.label}</strong>
            <span>แสดง {filteredRows.length} รายการ สำหรับ demo ลูกค้า</span>
          </div>

          <div className="lazada-table-scroll">
            <table className="data-table lazada-data-table">
              <thead>
                <tr>
                  <th>ลำดับ</th>
                  {columns.map(([, label]) => <th key={label}>{label}</th>)}
                </tr>
              </thead>
              <tbody>
                {filteredRows.length ? filteredRows.map((row, index) => (
                  <tr key={`${activeTab}-${index}`}>
                    <td className="row-index">{index + 1}</td>
                    {columns.map(([key]) => <td key={key}>{money(row[key])}</td>)}
                  </tr>
                )) : (
                  <tr>
                    <td className="scanner-empty-row" colSpan={columns.length + 1}>ไม่พบข้อมูล</td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </section>
      </div>
    </AppLayout>
  );
}
