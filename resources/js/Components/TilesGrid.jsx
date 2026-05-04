import React from 'react';
import Card from './Card';

const SAMPLE = [
  // { title: 'Profile', href: '/profile', icon: '👤', iconClass: 'icon-profile' },
  { title: 'Lazada', href: '/lazada', icon: 'LZ', iconClass: 'icon-lazada' },
  { title: 'Shopee', href: '/shopee', icon: 'SP', iconClass: 'icon-shopee' },
  { title: 'TikTok', href: '/tiktok', icon: '♪', iconClass: 'icon-tiktok' },
  { title: 'Merge', href: '/pdf-merge', icon: '⇄', iconClass: 'icon-merge' },
  { title: 'Scan', href: '/scanner', icon: '▣', iconClass: 'icon-scan' },
  { title: 'Line', href: '/line', icon: '💬', iconClass: 'icon-line' },
];

export default function TilesGrid() {
  return (
    <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 gap-6">
      {SAMPLE.map((s, idx) => (
        <div
          key={idx}
          style={{ animation: `fadeUp 420ms ${idx * 70}ms both` }}
        >
          <Card title={s.title} icon={s.icon} iconClass={s.iconClass} href={s.href} action="เปิด" />
        </div>
      ))}
    </div>
  );
}
