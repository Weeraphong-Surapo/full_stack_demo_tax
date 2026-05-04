import React from 'react';
import Nav from '../Components/Nav';

export default function AppLayout({ children, title = 'App', noCard = false }) {
  return (
    <div className="app-shell min-h-screen bg-gray-50 text-gray-900">
      <Nav />

      <main className="app-main max-w-7xl mx-auto p-6">
        {noCard ? (
          <section className="app-no-card-section">
            <header className="mb-4">
              <h1 className="text-2xl font-semibold text-gray-800">{title}</h1>
            </header>

            {children}
          </section>
        ) : (
          <div className="page-card rounded-lg shadow p-6">
            <header className="mb-4">
              <h1 className="text-2xl font-semibold text-gray-800">{title}</h1>
            </header>

            <section>{children}</section>
          </div>
        )}
      </main>
    </div>
  );
}
