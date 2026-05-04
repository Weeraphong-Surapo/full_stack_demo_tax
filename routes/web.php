<?php

use Illuminate\Support\Facades\Route;
use Illuminate\Support\Facades\Cache;
use Inertia\Inertia;
use App\Http\Controllers\AuthController;
use App\Http\Controllers\LazadaController;
use App\Http\Controllers\LineWebhookController;
use App\Http\Controllers\PdfMergeController;
use App\Http\Controllers\ScanController;

Route::post('/line/webhook', [LineWebhookController::class, 'webhook'])->name('line.webhook');
Route::get('/api/lazada/callback', [LazadaController::class, 'callback'])->name('lazada.callback');

Route::middleware([\App\Http\Middleware\HandleInertiaRequests::class])->group(function () {
    Route::get('/login', [AuthController::class, 'showLogin'])->name('login');
    Route::post('/login', [AuthController::class, 'login'])->name('login.post');

    Route::middleware('session.auth')->group(function () {
        Route::post('/logout', [AuthController::class, 'logout'])->name('logout');
        Route::post('/api/lazada/get', [LazadaController::class, 'get'])->name('lazada.get');
        Route::get('/api/lazada/auth-url', [LazadaController::class, 'authUrl'])->name('lazada.auth-url');
        Route::post('/line/clear-tab', [LineWebhookController::class, 'clearTab'])->name('line.clear-tab');

        Route::get('/', function () {
            return Inertia::render('Welcome');
        });

        // New scanner route
        Route::get('/scanner', function () { return Inertia::render('Scanner'); });

        Route::get('/dashboard', function () {
            return Inertia::render('Dashboard');
        });

        Route::get('/profile', function () { return Inertia::render('Profile'); });
        Route::get('/lazada', function () { return Inertia::render('Lazada', ['platform' => 'Lazada']); });
        Route::get('/shopee', function () { return Inertia::render('Lazada', ['platform' => 'Shopee']); });
        Route::get('/tiktok', function () { return Inertia::render('Lazada', ['platform' => 'TikTok']); });
        Route::get('/line', function () {
            return Inertia::render('Line', [
                'scanItems' => Cache::get('line_scan_results', []),
                'scanTab' => config('services.line.scan_tab', 'ขาย'),
            ]);
        });

        // Tile placeholder routes
        Route::get('/quotes', function () { return Inertia::render('Page', ['title' => 'ใบเสนอราคา']); });
        Route::get('/invoices', function () { return Inertia::render('Page', ['title' => 'ใบแจ้งหนี้']); });
        Route::get('/receipts', function () { return Inertia::render('Page', ['title' => 'ใบเสร็จ']); });
        Route::get('/purchases', function () { return Inertia::render('Page', ['title' => 'ใบสั่งซื้อ']); });
        Route::get('/expenses', function () { return Inertia::render('Page', ['title' => 'บันทึกรายจ่าย']); });
        Route::get('/customers', function () { return Inertia::render('Page', ['title' => 'รายชื่อลูกค้า']); });
        Route::get('/products', function () { return Inertia::render('Page', ['title' => 'สินค้า/บริการ']); });
        Route::get('/payments', function () { return Inertia::render('Page', ['title' => 'ช่องทางการเงิน']); });
        Route::get('/settings', function () { return Inertia::render('Page', ['title' => 'ตั้งค่า']); });
        Route::get('/pdf-merge', function () { return Inertia::render('PdfMerge'); });
        Route::post('/merge-pdf', [PdfMergeController::class, 'merge'])->name('pdf.merge');
        Route::post('/scan-files', [ScanController::class, 'scan'])->name('files.scan');
    });
});
