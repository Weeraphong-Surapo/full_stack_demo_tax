<?php

namespace App\Http\Controllers;

use Illuminate\Http\JsonResponse;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\Cache;
use Illuminate\Support\Facades\Http;
use Illuminate\Support\Facades\Log;
use Illuminate\Support\Str;
use ReflectionMethod;
use Smalot\PdfParser\Parser as PdfParser;
use Throwable;

class LineWebhookController extends Controller
{
    private const CACHE_KEY = 'line_scan_results';
    private const TAB_CACHE_PREFIX = 'line_scan_tab:';
    private const CACHE_TTL_DAYS = 7;
    private const MAX_CACHED_ITEMS = 30;
    private const VALID_TABS = ['ขาย', 'ซื้อ', 'รับ', 'จ่าย', 'รายการเดินบัญชี', 'ฝาก', 'ถอน'];
    private const QUICK_REPLY_TABS = ['ขาย', 'ซื้อ', 'รายการเดินบัญชี', 'ฝาก', 'ถอน'];

    public function webhook(Request $request): JsonResponse
    {
        if (! $this->hasValidSignature($request)) {
            return response()->json(['message' => 'Invalid LINE signature'], 403);
        }

        foreach ($request->input('events', []) as $event) {
            $this->handleEvent($event);
        }

        return response()->json(['ok' => true]);
    }

    public function clearTab(Request $request): JsonResponse
    {
        $validated = $request->validate([
            'tab' => ['required', 'string', 'in:ขาย,ซื้อ,รับ,จ่าย,รายการเดินบัญชี,ฝาก,ถอน'],
        ]);

        $items = Cache::get(self::CACHE_KEY, []);
        $items = is_array($items) ? $items : [];
        $remainingItems = array_values(array_filter(
            $items,
            fn ($item) => ($item['scan_tab'] ?? null) !== $validated['tab']
        ));

        Cache::put(self::CACHE_KEY, $remainingItems, now()->addDays(self::CACHE_TTL_DAYS));

        return response()->json([
            'ok' => true,
            'removed' => count($items) - count($remainingItems),
        ]);
    }

    private function handleEvent(array $event): void
    {
        if (($event['type'] ?? null) === 'postback') {
            $this->handlePostbackEvent($event);
            return;
        }

        $message = $event['message'] ?? [];
        $messageType = $message['type'] ?? null;

        if ($messageType === 'text') {
            $this->handleTextMessage($event, $message);
            return;
        }

        if (! in_array($messageType, ['file', 'image'], true)) {
            return;
        }

        try {
            $tab = $this->resolveScanTab($event);
            $content = $this->downloadMessageContent($message['id'] ?? '');
            $mimeType = $this->mimeType($content['mime_type'], $message);

            if (! $this->isSupportedFile($mimeType)) {
                $this->replyText($event['replyToken'] ?? null, 'รองรับเฉพาะไฟล์ PDF หรือรูปภาพ JPG, PNG, WebP เท่านั้น', true);
                return;
            }

            $fileName = $message['fileName'] ?? ('line-file-'.now()->format('Ymd-His'));
            $results = $this->scanFastOrGemini($fileName, $mimeType, $content['body'], $tab);
            $this->storeScanResult($event, $fileName, $mimeType, $tab, $results);

            $this->replyText($event['replyToken'] ?? null, "สแกนประเภท: {$this->tabLabel($tab)}\n\n".$this->formatResults($results), true);
        } catch (Throwable $exception) {
            Log::error('LINE file scan failed', [
                'message' => $exception->getMessage(),
                'event' => $event,
            ]);

            $this->replyText($event['replyToken'] ?? null, 'สแกนไฟล์ไม่สำเร็จ: '.$exception->getMessage(), true);
        }
    }

    private function handlePostbackEvent(array $event): void
    {
        parse_str($event['postback']['data'] ?? '', $data);

        if (($data['action'] ?? null) !== 'set_scan_tab' || ! in_array($data['tab'] ?? '', self::VALID_TABS, true)) {
            $this->replyText($event['replyToken'] ?? null, 'กรุณาเลือกประเภทเอกสารจากปุ่มด้านล่าง', true);
            return;
        }

        $tab = $data['tab'];
        Cache::put($this->tabCacheKey($event), $tab, now()->addDays(self::CACHE_TTL_DAYS));

        $this->replyText(
            $event['replyToken'] ?? null,
            "เลือก {$this->tabLabel($tab)} แล้ว\nส่งไฟล์ PDF หรือรูปภาพเข้ามาได้เลย",
            true
        );
    }

    private function handleTextMessage(array $event, array $message): void
    {
        $text = trim($message['text'] ?? '');

        if (! in_array($text, self::VALID_TABS, true)) {
            $this->replyText(
                $event['replyToken'] ?? null,
                "เลือกประเภทเอกสารก่อนส่งไฟล์ได้จากปุ่มด้านล่าง\nหรือพิมพ์: ขาย, ซื้อ, รายการเดินบัญชี, ฝาก, ถอน",
                true
            );
            return;
        }

        Cache::put($this->tabCacheKey($event), $text, now()->addDays(self::CACHE_TTL_DAYS));

        $this->replyText(
            $event['replyToken'] ?? null,
            "ตั้งค่าประเภทสแกนเป็น {$this->tabLabel($text)} แล้ว\nส่งไฟล์ PDF หรือรูปภาพเข้ามาได้เลย",
            true
        );
    }

    private function hasValidSignature(Request $request): bool
    {
        $secret = config('services.line.channel_secret');

        if (! $secret) {
            return true;
        }

        $signature = $request->header('X-Line-Signature', '');
        $hash = base64_encode(hash_hmac('sha256', $request->getContent(), $secret, true));

        return hash_equals($hash, $signature);
    }

    private function downloadMessageContent(string $messageId): array
    {
        $token = config('services.line.channel_access_token');

        if (! $token) {
            throw new \RuntimeException('ยังไม่ได้ตั้งค่า LINE_CHANNEL_ACCESS_TOKEN ใน .env');
        }

        $response = Http::withToken($token)
            ->timeout(60)
            ->get("https://api-data.line.me/v2/bot/message/{$messageId}/content");

        if ($response->failed()) {
            throw new \RuntimeException($response->json('message') ?? 'ดาวน์โหลดไฟล์จาก LINE ไม่สำเร็จ');
        }

        return [
            'body' => $response->body(),
            'mime_type' => $response->header('Content-Type', 'application/octet-stream'),
        ];
    }

    private function scanWithGemini(string $fileName, string $mimeType, string $content, string $tab): array
    {
        $apiKey = config('services.gemini.key');
        $model = config('services.gemini.model', 'gemini-2.0-flash-lite');
        $columns = $this->columnsForTab($tab);

        if (! $apiKey) {
            throw new \RuntimeException('ยังไม่ได้ตั้งค่า GEMINI_API_KEY ใน .env');
        }

        $response = Http::timeout(120)
            ->retry(2, 500)
            ->post("https://generativelanguage.googleapis.com/v1beta/models/{$model}:generateContent?key={$apiKey}", [
                'contents' => [
                    [
                        'role' => 'user',
                        'parts' => [
                            ['text' => $this->prompt($tab, $columns, $fileName)],
                            [
                                'inline_data' => [
                                    'mime_type' => $mimeType,
                                    'data' => base64_encode($content),
                                ],
                            ],
                        ],
                    ],
                ],
                'generationConfig' => [
                    'temperature' => 0.1,
                    'response_mime_type' => 'application/json',
                ],
            ]);

        if ($response->failed()) {
            throw new \RuntimeException($response->json('error.message') ?? 'Gemini API สแกนไฟล์ไม่สำเร็จ');
        }

        $text = data_get($response->json(), 'candidates.0.content.parts.0.text', '{}');
        $payload = json_decode($this->stripJsonFence($text), true);

        $results = $payload['results'] ?? $payload;

        if (! is_array($results)) {
            throw new \RuntimeException('Gemini API ส่งผลลัพธ์กลับมาไม่ถูกต้อง');
        }

        return $results;
    }

    private function scanFastOrGemini(string $fileName, string $mimeType, string $content, string $tab): array
    {
        $fastResults = $this->scanPdfWithFastParser($fileName, $mimeType, $content, $tab);

        if ($fastResults !== null) {
            return $fastResults;
        }

        return $this->scanWithGemini($fileName, $mimeType, $content, $tab);
    }

    private function scanPdfWithFastParser(string $fileName, string $mimeType, string $content, string $tab): ?array
    {
        if ($mimeType !== 'application/pdf') {
            return null;
        }

        if (! in_array($tab, ['ขาย', 'ซื้อ', 'รายการเดินบัญชี', 'ฝาก', 'ถอน'], true)) {
            return null;
        }

        $path = tempnam(sys_get_temp_dir(), 'line-scan-');

        try {
            file_put_contents($path, $content);
            $text = (new PdfParser())->parseFile($path)->getText();
            $scanController = app(ScanController::class);

            if (in_array($tab, ['ขาย', 'ซื้อ'], true)) {
                $parseInvoice = new ReflectionMethod($scanController, 'parseInvoiceText');
                $parseInvoice->setAccessible(true);
                $data = $parseInvoice->invoke($scanController, $text, $tab);

                return $data ? [[
                    'file_name' => $fileName,
                    'data' => $data,
                ]] : null;
            }

            $parseBank = new ReflectionMethod($scanController, 'parseBankStatementText');
            $parseBank->setAccessible(true);
            $filterBank = new ReflectionMethod($scanController, 'filterBankRowsForTab');
            $filterBank->setAccessible(true);
            $rows = $parseBank->invoke($scanController, $text, $fileName);

            if ($rows === []) {
                return null;
            }

            return $filterBank->invoke($scanController, $rows, $tab);
        } catch (Throwable $exception) {
            Log::warning('LINE fast PDF parser failed, falling back to Gemini', [
                'file' => $fileName,
                'tab' => $tab,
                'message' => $exception->getMessage(),
            ]);

            return null;
        } finally {
            if (is_file($path)) {
                @unlink($path);
            }
        }
    }

    private function replyText(?string $replyToken, string $text, bool $withTabButtons = false): void
    {
        $token = config('services.line.channel_access_token');

        if (! $replyToken || ! $token) {
            return;
        }

        $message = [
            'type' => 'text',
            'text' => mb_substr($text, 0, 4900),
        ];

        if ($withTabButtons) {
            $message['quickReply'] = [
                'items' => $this->scanTabQuickReplyItems(),
            ];
        }

        Http::withToken($token)
            ->timeout(30)
            ->post('https://api.line.me/v2/bot/message/reply', [
                'replyToken' => $replyToken,
                'messages' => [$message],
            ]);
    }

    private function scanTabQuickReplyItems(): array
    {
        return collect(self::QUICK_REPLY_TABS)
            ->map(fn ($tab) => [
                'type' => 'action',
                'action' => [
                    'type' => 'postback',
                    'label' => $this->tabLabel($tab),
                    'data' => http_build_query([
                        'action' => 'set_scan_tab',
                        'tab' => $tab,
                    ]),
                    'displayText' => $this->tabLabel($tab),
                ],
            ])
            ->values()
            ->all();
    }

    private function columnsForTab(string $tab): array
    {
        return match ($tab) {
            'ซื้อ' => ['วันที่', 'เลขที่ใบแจ้งหนี้', 'Seller (ผู้ขาย)', 'TAX ID', 'ก่อน VAT', 'VAT', 'ยอดรวมสุทธิ', 'รหัสบัญชี', 'หมายเหตุ'],
            'รับ', 'จ่าย' => ['วันที่', 'ประเภท', 'รายละเอียดรายการ', 'จำนวน', 'รหัสบัญชี', 'หมายเหตุ'],
            'รายการเดินบัญชี' => ['วันที่', 'ประเภท', 'รายละเอียดรายการ', 'รายรับ', 'รายจ่าย', 'ยอดคงเหลือ', 'หมายเหตุ'],
            'ฝาก' => ['วันที่', 'รายละเอียดรายการ', 'ยอดฝาก', 'ยอดคงเหลือ', 'หมายเหตุ'],
            'ถอน' => ['วันที่', 'รายละเอียดรายการ', 'ยอดถอน', 'ยอดคงเหลือ', 'หมายเหตุ'],
            default => ['วันที่', 'เลขที่ใบแจ้งหนี้', 'Buyer (ผู้ซื้อ)', 'TAX ID', 'ก่อน VAT', 'VAT', 'ยอดรวมสุทธิ', 'รหัสบัญชี', 'หมายเหตุ'],
        };
    }

    private function prompt(string $tab, array $columns, string $fileName): string
    {
        $columnList = collect($columns)->map(fn ($column) => "\"{$column}\"")->implode(', ');
        $sampleFields = collect($columns)
            ->map(fn ($column) => "        \"{$column}\": \"value or -\"")
            ->implode(",\n");
        $tabLabel = $this->tabLabel($tab);

        return <<<PROMPT
You are an accounting document extraction assistant.
Read the attached file "{$fileName}" for the "{$tabLabel}" document type. The file may be a PDF or image.

Return only valid JSON with this shape:
{
  "results": [
    {
      "file_name": "{$fileName}",
      "data": {
{$sampleFields}
      }
    }
  ]
}

Rules:
- For invoice/payment documents, return one result.
- For bank statement documents, return one result per matching transaction row.
- Use these exact field names: {$columnList}
- For ฝากเงิน, include only deposit/credit/incoming transactions.
- For ถอนเงิน, include only withdrawal/debit/outgoing transactions.
- If a value is not found, use "-".
- Do not include markdown, explanation, or extra keys.
PROMPT;
    }

    private function tabLabel(string $tab): string
    {
        return match ($tab) {
            'ขาย' => 'บิลขาย',
            'ซื้อ' => 'บิลซื้อ',
            'รับ' => 'รับเงิน',
            'จ่าย' => 'จ่ายเงิน',
            'รายการเดินบัญชี' => 'รายการเดินบัญชี',
            'ฝาก' => 'ฝากเงิน',
            'ถอน' => 'ถอนเงิน',
            default => $tab,
        };
    }

    private function formatResults(array $results): string
    {
        return collect($results)
            ->map(function ($result, $index) {
                $lines = ['รายการที่ '.($index + 1)];

                foreach (($result['data'] ?? []) as $key => $value) {
                    $lines[] = "{$key}: ".($value ?: '-');
                }

                return implode("\n", $lines);
            })
            ->implode("\n\n");
    }

    private function storeScanResult(array $event, string $fileName, string $mimeType, string $tab, array $results): void
    {
        $items = Cache::get(self::CACHE_KEY, []);
        $items = is_array($items) ? $items : [];

        array_unshift($items, [
            'id' => (string) Str::uuid(),
            'file_name' => $fileName,
            'mime_type' => $mimeType,
            'scan_tab' => $tab,
            'source_type' => $event['source']['type'] ?? '-',
            'line_user_id' => $event['source']['userId'] ?? null,
            'scanned_at' => now()->toDateTimeString(),
            'results' => $results,
        ]);

        Cache::put(
            self::CACHE_KEY,
            array_slice($items, 0, self::MAX_CACHED_ITEMS),
            now()->addDays(self::CACHE_TTL_DAYS)
        );
    }

    private function resolveScanTab(array $event): string
    {
        $tab = Cache::get($this->tabCacheKey($event), config('services.line.scan_tab', 'ขาย'));

        return in_array($tab, self::VALID_TABS, true) ? $tab : 'ขาย';
    }

    private function tabCacheKey(array $event): string
    {
        $source = $event['source'] ?? [];
        $id = $source['userId'] ?? $source['groupId'] ?? $source['roomId'] ?? 'default';

        return self::TAB_CACHE_PREFIX.$id;
    }

    private function isSupportedFile(string $mimeType): bool
    {
        return in_array($mimeType, ['application/pdf', 'image/jpeg', 'image/png', 'image/webp'], true);
    }

    private function mimeType(string $mimeType, array $message): string
    {
        if ($mimeType !== 'application/octet-stream') {
            return explode(';', $mimeType)[0];
        }

        $fileName = strtolower($message['fileName'] ?? '');

        return match (true) {
            str_ends_with($fileName, '.pdf') => 'application/pdf',
            str_ends_with($fileName, '.jpg'), str_ends_with($fileName, '.jpeg') => 'image/jpeg',
            str_ends_with($fileName, '.png') => 'image/png',
            str_ends_with($fileName, '.webp') => 'image/webp',
            default => $mimeType,
        };
    }

    private function stripJsonFence(string $text): string
    {
        return trim(preg_replace('/^```(?:json)?|```$/m', '', trim($text)));
    }
}
