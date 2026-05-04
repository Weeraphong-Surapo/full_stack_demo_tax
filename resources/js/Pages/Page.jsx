import React from 'react';
import AppLayout from '../Layouts/AppLayout';

export default function Page({ title }) {
  return (
    <AppLayout title={title || 'Page'} noCard>
      <div className="bg-white rounded-lg shadow p-6">
        <h2 className="text-lg font-semibold">{title}</h2>
        <p className="mt-4 text-gray-600">This is a placeholder page for <strong>{title}</strong>.</p>
      </div>
    </AppLayout>
  );
}
