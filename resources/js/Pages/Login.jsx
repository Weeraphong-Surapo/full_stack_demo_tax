import React, { useState } from 'react';

export default function Login() {
  const [form, setForm] = useState({ email: '', password: '' });
  const [error, setError] = useState('');
  const [isSubmitting, setIsSubmitting] = useState(false);
  const [legalModal, setLegalModal] = useState(null);

  function updateField(field, value) {
    setForm((prev) => ({ ...prev, [field]: value }));
  }

  async function submit(event) {
    event.preventDefault();
    setIsSubmitting(true);
    setError('');

    try {
      await window.axios.post('/login', form);
      window.location.href = '/';
    } catch (err) {
      setError(err.response?.data?.message || 'เข้าสู่ระบบไม่สำเร็จ');
    } finally {
      setIsSubmitting(false);
    }
  }

  return (
    <div className="login-page">
      <form className="login-card" onSubmit={submit}>
        <div className="login-logo-wrap">
          <img className="login-logo" src="/logo001.png" alt="ภาษีรู้ไว้เปรียบ" />
        </div>
        <div className="login-brand">ระบบจัดการบัญชีออนไลน์</div>
        <h1>เข้าสู่ระบบ</h1>
        <p>เข้าสู่ระบบเพื่อจัดการเอกสาร สแกนไฟล์ และดูข้อมูลบัญชีจาก Marketplace</p>

        {error && <div className="login-error">{error}</div>}

        <label>
          <span>อีเมล</span>
          <input
            type="email"
            value={form.email}
            placeholder="กรอกอีเมลของคุณ"
            onChange={(event) => updateField('email', event.target.value)}
            required
          />
        </label>

        <label>
          <span>รหัสผ่าน</span>
          <input
            type="password"
            value={form.password}
            placeholder="กรอกรหัสผ่าน"
            onChange={(event) => updateField('password', event.target.value)}
            required
            minLength={6}
          />
        </label>

        <button type="submit" disabled={isSubmitting}>
          {isSubmitting ? 'กำลังเข้าสู่ระบบ...' : 'เข้าสู่ระบบ'}
        </button>
        <small className="login-note">เชื่อมต่อด้วยบัญชีผู้ใช้งานที่ได้รับจากระบบ</small>
        <div className="login-legal-links">
          <button
            type="button"
            onClick={() => setLegalModal({
              title: 'Privacy Policy',
              url: 'https://app.slkservice.net/terms-of-service',
            })}
          >
            Privacy Policy
          </button>
          <button
            type="button"
            onClick={() => setLegalModal({
              title: 'Terms of Service',
              url: 'https://app.slkservice.net/privacy-policy',
            })}
          >
            Terms of Service
          </button>
        </div>
      </form>

      {legalModal && (
        <div className="login-legal-modal" role="dialog" aria-modal="true" aria-label={legalModal.title}>
          <div className="login-legal-backdrop" onClick={() => setLegalModal(null)} />
          <div className="login-legal-panel">
            <div className="login-legal-header">
              <div>
                <span>เอกสารนโยบาย</span>
                <strong>{legalModal.title}</strong>
              </div>
              <button type="button" onClick={() => setLegalModal(null)}>ปิด</button>
            </div>
            <iframe className="login-legal-frame" src={legalModal.url} title={legalModal.title} />
          </div>
        </div>
      )}
    </div>
  );
}
