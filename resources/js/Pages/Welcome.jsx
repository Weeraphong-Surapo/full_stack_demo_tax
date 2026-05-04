import React from 'react';
import AppLayout from '../Layouts/AppLayout';
import TilesGrid from '../Components/TilesGrid';

export default function Welcome() {
  return (
    <AppLayout title="หน้าหลัก" noCard>
      <div className="bg-white rounded-lg shadow p-6">
        <TilesGrid />
      </div>
    </AppLayout>
  );
}
