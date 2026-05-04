import React from 'react';
import { Link } from '@inertiajs/inertia-react';

export default function Card({ title, subtitle, img, icon, iconClass = '', action = 'สร้าง', href = '#' }) {
  // Toggle hover class for mouse and keyboard focus
  function setHover(el, on) {
    if (!el) return;
    const card = el.querySelector('.card-hover-transition');
    if (!card) return;
    if (on) card.classList.add('card-hover-hover'); else card.classList.remove('card-hover-hover');
  }

  return (
    <Link
      href={href}
      className="card-link"
      onFocus={(e) => setHover(e.currentTarget, true)}
      onBlur={(e) => setHover(e.currentTarget, false)}
    >
      <div
        className="bg-white rounded shadow p-6 flex flex-col items-center text-center h-full card-hover-transition"
        onMouseEnter={(e) => e.currentTarget.classList.add('card-hover-hover')}
        onMouseLeave={(e) => { e.currentTarget.classList.remove('card-hover-hover'); e.currentTarget.classList.remove('card-active'); }}
        onMouseDown={(e) => { e.currentTarget.classList.add('card-active'); }}
        onMouseUp={(e) => { e.currentTarget.classList.remove('card-active'); }}
        onTouchStart={(e) => { e.currentTarget.classList.add('card-active'); }}
        onTouchEnd={(e) => { e.currentTarget.classList.remove('card-active'); }}
      >
        <div className="w-28 h-28 rounded-full bg-gray-100 flex items-center justify-center mb-4 overflow-hidden">
          {icon ? (
            <div className={`menu-icon ${iconClass}`} aria-hidden="true">{icon}</div>
          ) : img ? (
            <img src={img} alt="icon" className="w-20 h-20" />
          ) : (
            <div className="w-12 h-12 bg-gray-300 rounded-full" />
          )}
        </div>
        <h3 className="text-sm font-medium text-gray-700 mb-3">{title}</h3>
        {subtitle && <p className="text-xs text-gray-500 mb-4">{subtitle}</p>}
        <span className="mt-auto inline-block px-4 py-2 bg-blue-600 text-white text-sm rounded">{action}</span>
      </div>
    </Link>
  );
}
