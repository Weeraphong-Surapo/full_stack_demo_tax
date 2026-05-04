import React from 'react';
import { usePage } from '@inertiajs/inertia-react';
import AppLayout from '../Layouts/AppLayout';

function valueOrDash(value) {
  if (value == null || value === '') return '-';
  if (typeof value === 'object') return JSON.stringify(value, null, 2);
  return String(value);
}

function isComplexValue(value) {
  return value !== null && typeof value === 'object';
}

function labelForKey(key) {
  const labels = {
    name: 'ชื่อ',
    email: 'อีเมล',
    role: 'สิทธิ์',
    type: 'ประเภทผู้ใช้',
    phone: 'เบอร์โทร',
    username: 'Username',
    id: 'User ID',
  };

  return labels[key] || key;
}

export default function Profile() {
  const { auth } = usePage().props;
  const user = auth?.user || {};
  const displayName = user.name || user.email || 'ผู้ใช้ระบบ';
  const userEntries = Object.entries(user).filter(([key]) => !['password', 'token'].includes(key.toLowerCase()));

  return (
    <AppLayout title="Profile" noCard>
      <div className="profile-page">
        <section className="profile-card">
          <div className="profile-header">
            <div className="profile-avatar">
              {String(displayName).slice(0, 1).toUpperCase()}
            </div>
            <div>
              <span>บัญชีผู้ใช้งาน</span>
              <h2>{displayName}</h2>
              <p>ข้อมูลผู้ใช้จาก session สำหรับระบบบัญชีเอกสาร</p>
            </div>
          </div>

          <div className="profile-grid">
            {userEntries.length ? userEntries.map(([key, value]) => (
              <div className={`profile-field ${isComplexValue(value) ? 'profile-field-wide' : ''}`} key={key}>
                <span>{labelForKey(key)}</span>
                {isComplexValue(value) ? (
                  <pre className="profile-json">{valueOrDash(value)}</pre>
                ) : (
                  <strong>{valueOrDash(value)}</strong>
                )}
              </div>
            )) : (
              <div className="profile-field">
                <span>ข้อมูลผู้ใช้</span>
                <strong>ยังไม่มีข้อมูล user ใน session</strong>
              </div>
            )}
            <div className="profile-field">
              <span>สถานะ</span>
              <strong>เข้าสู่ระบบแล้ว</strong>
            </div>
          </div>
        </section>
      </div>
    </AppLayout>
  );
}
