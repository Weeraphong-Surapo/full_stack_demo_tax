import React, { useState, useRef, useEffect } from 'react';
import { Link, usePage } from '@inertiajs/inertia-react';

export default function Nav() {
  const [open, setOpen] = useState(false);
  const menuRef = useRef(null);
  const btnRef = useRef(null);
  const { auth } = usePage().props;
  const userName = auth?.user?.name || auth?.user?.email || 'ผู้ใช้';

  async function logout() {
    await window.axios.post('/logout');
    window.location.href = '/login';
  }

  useEffect(() => {
    function handleDocClick(e) {
      if (!menuRef.current || !btnRef.current) return;
      if (btnRef.current.contains(e.target)) return; // click on button toggles itself
      if (!menuRef.current.contains(e.target)) setOpen(false);
    }

    function handleEsc(e) {
      if (e.key === 'Escape') setOpen(false);
    }

    document.addEventListener('mousedown', handleDocClick);
    document.addEventListener('touchstart', handleDocClick);
    document.addEventListener('keydown', handleEsc);
    return () => {
      document.removeEventListener('mousedown', handleDocClick);
      document.removeEventListener('touchstart', handleDocClick);
      document.removeEventListener('keydown', handleEsc);
    };
  }, []);

  return (
    <header className="bg-[#0e74c6] text-white">
      <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8">
        <div className="flex items-center justify-between h-16">
          <div className="flex items-center gap-6">
            <Link href="/" className="flex items-center gap-3">
              <div className="bg-white rounded px-2 py-1 text-blue-600 font-bold">SLKAPP</div>
            </Link>

            {/* Menu removed as requested */}
          </div>

          <div className="flex items-center gap-4 relative">
            <button className="bg-white/10 px-3 py-1 rounded text-sm">DEMO</button>

            <div className="relative">
              <button
                ref={btnRef}
                aria-haspopup="true"
                aria-expanded={open}
                className="user-button flex items-center gap-2 px-2 py-1 rounded bg-white/10"
                onClick={() => setOpen((v) => !v)}
              >
                <svg xmlns="http://www.w3.org/2000/svg" className="h-5 w-5 text-white" viewBox="0 0 24 24" fill="none" stroke="currentColor"><path strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" d="M5.121 17.804A9 9 0 1118.88 6.196M15 11a3 3 0 11-6 0 3 3 0 016 0z"/></svg>
                <span className="text-sm text-white/90">สถานะ: {userName}</span>
              </button>

              <div ref={menuRef} style={{ display: open ? 'block' : 'none' }} className="dropdown origin-top-right absolute right-0 mt-2 w-40 rounded bg-white shadow p-2 z-50">
                <Link href="/profile" className="block px-3 py-2 text-sm text-gray-700 hover:bg-gray-100">Profile</Link>
                <button type="button" onClick={logout} className="w-full text-left px-3 py-2 text-sm text-gray-700 hover:bg-gray-100">Logout</button>
              </div>
            </div>
          </div>
        </div>
      </div>
    </header>
  );
}
