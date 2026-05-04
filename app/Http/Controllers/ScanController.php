<?php

namespace App\Http\Controllers;

use Illuminate\Http\JsonResponse;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\Http;
use Illuminate\Support\Facades\Log;
use setasign\Fpdi\Fpdi;
use Smalot\PdfParser\Parser as PdfParser;
use Throwable;

class ScanController extends Controller
{
    public function scan(Request $request): JsonResponse
    {
        $validated = $request->validate([
            'active_tab' => ['required', 'string', 'in:ขาย,ซื้อ,รับ,จ่าย,รายการเดินบัญชี,bank,ฝาก,ถอน'],
            'files' => ['required', 'array', 'min:1'],
            'files.*' => ['required', 'file', 'mimes:pdf,jpg,jpeg,png,webp', 'max:40960'],
            'scan_page_start' => ['nullable', 'integer', 'min:1'],
            'scan_chunk_size' => ['nullable', 'integer', 'min:1', 'max:10'],
            'skip_pdf_split' => ['nullable', 'boolean'],
            'parser_only' => ['nullable', 'boolean'],
        ]);

        $apiKey = config('services.gemini.key');
        $model = config('services.gemini.model', 'gemini-2.0-flash-lite');

        if (! $apiKey) {
            return response()->json([
                'message' => 'ยังไม่ได้ตั้งค่า GEMINI_API_KEY ใน .env',
            ], 422);
        }

        $columns = $this->columnsForTab($validated['active_tab']);
        $attachments = $this->attachmentsForFiles(
            $validated['files'],
            $validated['active_tab'],
            (int) ($validated['scan_page_start'] ?? 1),
            (int) ($validated['scan_chunk_size'] ?? 3),
            (bool) ($validated['skip_pdf_split'] ?? false)
        );

        try {
            $textResults = $this->parseBankStatementAttachments($validated['active_tab'], $attachments);

            if ($textResults !== null) {
                return response()->json([
                    'results' => $textResults,
                    'scan_meta' => [
                        ...$this->scanMeta,
                        'parsed_by' => 'bank_statement_parser',
                    ],
                ]);
            }

            $invoiceResults = $this->parseInvoiceAttachments($validated['active_tab'], $attachments);

            if ($invoiceResults !== null) {
                return response()->json([
                    'results' => $invoiceResults,
                    'scan_meta' => [
                        ...$this->scanMeta,
                        'parsed_by' => 'invoice_parser',
                    ],
                ]);
            }

            if ((bool) ($validated['parser_only'] ?? false)) {
                return response()->json([
                    'results' => [],
                    'parser_fallback_required' => true,
                    'scan_meta' => [
                        ...$this->scanMeta,
                        'parsed_by' => null,
                    ],
                ]);
            }

            $results = $attachments
                ? $this->scanAttachments($validated['active_tab'], $columns, $attachments, $apiKey, $model)
                : [];

            return response()->json([
                'results' => $results,
                'scan_meta' => $this->scanMeta,
            ]);
        } catch (Throwable $exception) {
            Log::error('Gemini scan exception', [
                'message' => $exception->getMessage(),
            ]);

            return response()->json([
                'message' => 'สแกนไฟล์ไม่สำเร็จ',
                'detail' => $exception->getMessage(),
            ], 500);
        } finally {
            $this->cleanupAttachments($attachments);
        }
    }

    private array $scanMeta = [];

    private function scanAttachments(string $tab, array $columns, array $attachments, string $apiKey, string $model): array
    {
        $textContext = $this->bankStatementTextContext($tab, $attachments);
        $parts = [
            [
                'text' => $this->prompt($tab, $columns, $attachments, $textContext),
            ],
        ];

        foreach ($attachments as $attachment) {
            $parts[] = [
                'inline_data' => [
                    'mime_type' => $attachment['mime_type'],
                    'data' => base64_encode(file_get_contents($attachment['path'])),
                ],
            ];
        }

        $response = Http::timeout(120)
            ->retry(2, 500)
            ->post("https://generativelanguage.googleapis.com/v1beta/models/{$model}:generateContent?key={$apiKey}", [
                'contents' => [
                    [
                        'role' => 'user',
                        'parts' => $parts,
                    ],
                ],
                'generationConfig' => [
                    'temperature' => 0.05,
                    'response_mime_type' => 'application/json',
                ],
            ]);

        if ($response->failed()) {
            Log::error('Gemini scan failed', [
                'status' => $response->status(),
                'body' => $response->json(),
            ]);

            throw new \RuntimeException($response->json('error.message') ?? $response->body());
        }

        $text = data_get($response->json(), 'candidates.0.content.parts.0.text', '{}');
        $payload = json_decode($this->stripJsonFence($text), true);
        $results = $payload['results'] ?? $payload;

        if (! is_array($results)) {
            throw new \RuntimeException('Gemini API ส่งผลลัพธ์กลับมาไม่ถูกต้อง: '.$text);
        }

        return $results;
    }

    private function bankStatementTextContext(string $tab, array $attachments): string
    {
        if (! $this->shouldChunkScan($tab)) {
            return '';
        }

        $contexts = [];

        foreach ($attachments as $attachment) {
            if (! $this->isPdfAttachment($attachment)) {
                continue;
            }

            try {
                $text = trim($this->parsePdfTextByPage($attachment['path']));
            } catch (Throwable $exception) {
                continue;
            }

            if ($text === '') {
                continue;
            }

            $contexts[] = "FILE: ".($attachment['source_name'] ?? $attachment['display_name'])."\n".$text;
        }

        return implode("\n\n---\n\n", $contexts);
    }

    private function parseInvoiceAttachments(string $tab, array $attachments): ?array
    {
        if (! in_array($tab, ['ขาย', 'ซื้อ'], true)) {
            return null;
        }

        $results = [];

        foreach ($attachments as $attachment) {
            if (! $this->isPdfAttachment($attachment)) {
                return null;
            }

            try {
                $text = (new PdfParser())->parseFile($attachment['path'])->getText();
            } catch (Throwable $exception) {
                Log::warning('Invoice PDF text parse failed, falling back to Gemini', [
                    'file' => $attachment['source_name'] ?? $attachment['display_name'] ?? null,
                    'message' => $exception->getMessage(),
                ]);

                return null;
            }

            $data = $this->parseInvoiceText($text, $tab);

            if ($data === null) {
                return null;
            }

            $results[] = [
                'file_name' => $attachment['source_name'] ?? $attachment['display_name'],
                'data' => $data,
            ];
        }

        return $results === [] ? null : $results;
    }

    private function parseInvoiceText(string $text, string $tab): ?array
    {
        $normalized = trim(preg_replace('/\s+/u', ' ', $text));

        if ($normalized === '') {
            return null;
        }

        $contactColumn = $tab === 'ซื้อ' ? 'Seller (ผู้ขาย)' : 'Buyer (ผู้ซื้อ)';
        $data = [
            'วันที่' => $this->matchFirst($normalized, [
                '/(?:วันที่|date)\s*[:\-]?\s*(\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{2,4})/iu',
                '/(\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{2,4})/u',
            ]),
            'เลขที่ใบแจ้งหนี้' => $this->matchFirst($normalized, [
                '/(?:เลขที่(?:ใบแจ้งหนี้|ใบกำกับภาษี)?|invoice\s*(?:no|number)?|tax\s*invoice\s*(?:no|number)?)\s*[:#\-]?\s*([A-Z0-9\/\-]{3,})/iu',
            ]),
            $contactColumn => $this->extractInvoiceContact($text, $tab),
            'TAX ID' => $this->matchFirst($normalized, [
                '/(?:เลขประจำตัวผู้เสียภาษี|เลขผู้เสียภาษี|tax\s*id|taxpayer)\s*[:\-]?\s*([0-9\-\s]{10,20})/iu',
                '/\b([0-9]{13})\b/u',
            ]),
            'ก่อน VAT' => $this->matchAmount($normalized, [
                'ก่อน VAT',
                'ก่อนภาษี',
                'subtotal',
                'sub total',
                'amount before vat',
                'taxable amount',
            ]),
            'VAT' => $this->matchAmount($normalized, [
                'VAT',
                'ภาษีมูลค่าเพิ่ม',
                'value added tax',
            ]),
            'ยอดรวมสุทธิ' => $this->matchAmount($normalized, [
                'ยอดรวมสุทธิ',
                'รวมทั้งสิ้น',
                'จำนวนเงินรวมทั้งสิ้น',
                'grand total',
                'net total',
                'total amount',
                'total',
            ]),
            'รหัสบัญชี' => '-',
            'หมายเหตุ' => '-',
        ];

        $data['TAX ID'] = $data['TAX ID'] !== '-' ? preg_replace('/\D/u', '', $data['TAX ID']) : '-';

        $foundFields = collect($data)
            ->except(['รหัสบัญชี', 'หมายเหตุ'])
            ->filter(fn ($value) => $value !== '-')
            ->count();

        return $foundFields >= 2 ? $data : null;
    }

    private function matchFirst(string $text, array $patterns): string
    {
        foreach ($patterns as $pattern) {
            if (preg_match($pattern, $text, $match)) {
                return trim($match[1]);
            }
        }

        return '-';
    }

    private function matchAmount(string $text, array $labels): string
    {
        foreach ($labels as $label) {
            $quoted = preg_quote($label, '/');

            if (preg_match('/'.$quoted.'.{0,60}?([0-9]{1,3}(?:,[0-9]{3})*\.\d{2}|[0-9]+\.\d{2})/iu', $text, $match)) {
                return $match[1];
            }
        }

        return '-';
    }

    private function extractInvoiceContact(string $text, string $tab): string
    {
        $lines = array_values(array_filter(array_map(
            fn ($line) => trim(preg_replace('/\s+/u', ' ', $line)),
            preg_split('/\R/u', $text) ?: []
        )));
        $labels = $tab === 'ซื้อ'
            ? ['ผู้ขาย', 'seller', 'vendor', 'supplier', 'บริษัท']
            : ['ผู้ซื้อ', 'buyer', 'customer', 'ลูกค้า', 'บริษัท'];

        foreach ($lines as $index => $line) {
            foreach ($labels as $label) {
                if (stripos($line, $label) !== false) {
                    if (preg_match('/(?:'.$label.')\s*[:\-]?\s*(.+)$/iu', $line, $match) && trim($match[1]) !== '') {
                        return trim($match[1]);
                    }

                    return $lines[$index + 1] ?? '-';
                }
            }
        }

        return '-';
    }

    private function parseBankStatementAttachments(string $tab, array $attachments): ?array
    {
        if (! $this->shouldChunkScan($tab)) {
            return null;
        }

        $allRows = [];
        $parsedAnyBankStatement = false;

        foreach ($attachments as $attachment) {
            if (! $this->isPdfAttachment($attachment)) {
                return null;
            }

            try {
                $text = $this->parsePdfTextByPage($attachment['path']);
            } catch (Throwable $exception) {
                Log::warning('PDF text parse failed, falling back to Gemini', [
                    'file' => $attachment['source_name'] ?? $attachment['display_name'] ?? null,
                    'message' => $exception->getMessage(),
                ]);

                return null;
            }

            $rows = $this->parseBankStatementText($text, $attachment['source_name'] ?? $attachment['display_name']);

            if ($rows === []) {
                return null;
            }

            if ($this->isUnreliableBankStatementParse($rows, $text)) {
                return null;
            }

            $parsedAnyBankStatement = true;
            $allRows = [...$allRows, ...$this->filterBankRowsForTab($rows, $tab)];
        }

        return $parsedAnyBankStatement ? $allRows : null;
    }

    private function parsePdfTextByPage(string $path): string
    {
        $previousErrorReporting = error_reporting();
        error_reporting($previousErrorReporting & ~E_WARNING & ~E_NOTICE & ~E_DEPRECATED);

        try {
            $document = (new PdfParser())->parseFile($path);

            return collect($document->getPages())
                ->map(fn ($page, $index) => "\n-- page ".($index + 1)." --\n".$page->getText())
                ->implode("\n");
        } finally {
            error_reporting($previousErrorReporting);
        }
    }

    private function isUnreliableBankStatementParse(array $rows, string $text): bool
    {
        $pages = preg_match_all('/--\s*(?:page\s*)?\d+(?:\s+of\s+\d+)?\s*--/iu', $text) ?: 1;
        $transactionHints = preg_match_all('/\b(?:PBSWT|PMO\w*|PMID\w*|TORSWT|IORSWT|SDCK|SWFE|BORSDT|BSD14|TR\s*to|TRto|ZCK|ZICID)\b/iu', $text) ?: 0;
        $zeroAmountRows = array_filter($rows, function ($row) {
            $income = $row['data']['รายรับ'] ?? null;
            $expense = $row['data']['รายจ่าย'] ?? null;

            return $income === '0.00' || $expense === '0.00';
        });
        $zeroRatio = count($rows) > 0 ? count($zeroAmountRows) / count($rows) : 1;

        if ($pages >= 3 && count($rows) >= $pages * 4 && $zeroRatio < 0.1) {
            return false;
        }

        if ($pages >= 3 && count($rows) < $pages * 4) {
            return true;
        }

        if ($transactionHints >= 20 && count($rows) < (int) floor($transactionHints * 0.35)) {
            return true;
        }

        return count($rows) > 0 && $zeroRatio > 0.25;
    }

    private function isPdfAttachment(array $attachment): bool
    {
        $mimeType = strtolower((string) ($attachment['mime_type'] ?? ''));
        $sourceName = strtolower((string) ($attachment['source_name'] ?? ''));
        $displayName = strtolower((string) ($attachment['display_name'] ?? ''));

        return in_array($mimeType, ['application/pdf', 'application/x-pdf', 'application/octet-stream'], true)
            || str_ends_with($sourceName, '.pdf')
            || str_contains($displayName, '.pdf');
    }

    private function parseBankStatementText(string $text, string $fileName): array
    {
        $lines = preg_split('/\R/u', $text) ?: [];
        $lineBasedRows = $this->parseLineBasedBankStatementText($lines, $fileName);

        if ($lineBasedRows !== []) {
            return $lineBasedRows;
        }

        $rows = $this->parseSequentialBankStatementText($lines, $fileName);
        $columnarRows = $this->parseColumnarBankStatementText($lines, $fileName);

        return count($columnarRows) > count($rows) ? $columnarRows : $rows;
    }

    private function parseLineBasedBankStatementText(array $lines, string $fileName): array
    {
        $rows = [];
        $previousBalance = null;

        for ($index = 0; $index < count($lines); $index++) {
            $line = trim(preg_replace('/\s+/u', ' ', (string) $lines[$index]));

            if ($line === '') {
                continue;
            }

            if (preg_match('/(?:ยอดเงินคงเหลือยกมา|BALANCE BROUGHT FORWARD|ยอดคงเหลือยกมา).*?([0-9,]+\.\d{2})/iu', $line, $match)) {
                $previousBalance = $this->amountToFloat($match[1]);
                continue;
            }

            if (preg_match('/(?:ยอดเงินคงเหลือยกมา|BALANCE BROUGHT FORWARD|ยอดคงเหลือยกมา)/iu', $line)) {
                $nextAmount = $this->firstAmountInFollowingLines($lines, $index + 1);

                if ($nextAmount !== null) {
                    $previousBalance = $this->amountToFloat($nextAmount);
                }

                continue;
            }

            if (! preg_match('/^(\d{2}[.\/-]\d{2}[.\/-]\d{4})\s*(\d{2}:\d{2}(?::\d{2})?)\s*(.+)$/u', $line, $match)) {
                continue;
            }

            if (preg_match('/(?:พิมพ์|printed|generated|ออกใบแจ้งรายการ)/iu', implode(' ', array_slice($lines, max(0, $index - 4), 4)))) {
                continue;
            }

            $date = $this->normalizeStatementDate($match[1]);
            $descriptionParts = [trim($match[2].' '.$match[3])];
            $inlineAmountTokens = $this->amountTokensInLine($match[3]);

            if (count($inlineAmountTokens) >= 2) {
                $row = $this->makeBankStatementRowFromDescription(
                    $fileName,
                    $date,
                    trim($match[2].' '.$this->descriptionBeforeAmounts($match[3], $inlineAmountTokens)),
                    $inlineAmountTokens,
                    $previousBalance
                );

                if ($row !== null) {
                    $previousBalance = $this->amountToFloat($row['data']['ยอดคงเหลือ']);
                    $rows[] = $row;
                }

                continue;
            }

            for ($lookAhead = $index + 1; $lookAhead < min(count($lines), $index + 8); $lookAhead++) {
                $nextLine = trim(preg_replace('/\s+/u', ' ', (string) $lines[$lookAhead]));

                if ($nextLine === '') {
                    continue;
                }

                if (preg_match('/^(\d{2}[.\/-]\d{2}[.\/-]\d{4})\s*\d{2}:\d{2}/u', $nextLine)
                    || preg_match('/^(?:ยอดเงินคงเหลือยกไป|พิมพ์โดย|วันเวลาที|วันเวลาที่|จาก\s+\d+\s+ถึง\s+\d+|--\s*(?:page\s*)?\d+)/iu', $nextLine)
                ) {
                    break;
                }

                $amountTokens = $this->amountTokensInLine($nextLine);

                if (count($amountTokens) >= 2) {
                    $row = $this->makeBankStatementRowFromDescription(
                        $fileName,
                        $date,
                        trim(implode(' ', $descriptionParts)),
                        $amountTokens,
                        $previousBalance
                    );

                    if ($row !== null) {
                        $previousBalance = $this->amountToFloat($row['data']['ยอดคงเหลือ']);
                        $rows[] = $row;
                    }

                    $index = $lookAhead;
                    break;
                }

                if (! $this->isIgnoredBankLine($nextLine)) {
                    $descriptionParts[] = $nextLine;
                }
            }
        }

        return $rows;
    }

    private function parseSequentialBankStatementText(array $lines, string $fileName): array
    {
        $rows = [];
        $previousBalance = null;
        $pendingDate = null;
        $pendingTime = null;
        $pendingRow = null;

        for ($index = 0; $index < count($lines); $index++) {
            $line = $lines[$index];
            $line = trim(preg_replace('/\s+/u', ' ', $line));

            if ($line === '') {
                continue;
            }

            if (preg_match('/^(?:พิมพ์โดย|วันเวลาที|วันเวลาที่|จาก\s+\d+\s+ถึง\s+\d+|ยอดเงินคงเหลือยกไป)/iu', $line)) {
                $pendingRow = null;
                continue;
            }

            if (preg_match('/(?:ยอดเงินคงเหลือยกมา|BALANCE BROUGHT FORWARD|ยอดคงเหลือยกมา).*?([0-9,]+\.\d{2})/iu', $line, $match)) {
                $previousBalance = $this->amountToFloat($match[1]);
                continue;
            }

            if (preg_match('/(?:ยอดเงินคงเหลือยกมา|BALANCE BROUGHT FORWARD|ยอดคงเหลือยกมา)/iu', $line)) {
                $nextAmount = $this->firstAmountInFollowingLines($lines, $index + 1);

                if ($nextAmount !== null) {
                    $previousBalance = $this->amountToFloat($nextAmount);
                }

                continue;
            }

            if (preg_match('/^(\d{2}:\d{2})$/u', $line, $match)) {
                $pendingTime = $match[1];
                continue;
            }

            if ($this->isIgnoredBankLine($line)) {
                continue;
            }

            if (preg_match('/^(\d{2}\/\d{2}\/\d{2,4})$/u', $line, $match)) {
                $pendingDate = $match[1];
                continue;
            }

            $date = $pendingDate;
            $body = $line;

            if (preg_match('/^(\d{2}\/\d{2}\/\d{2})(?=\d{2}:\d{2})(.+)$/u', $line, $match)) {
                $date = $match[1];
                $body = trim($match[2]);
                $pendingDate = $date;
                $pendingTime = null;
            } elseif (preg_match('/^(\d{2}[.\/-]\d{2}[.\/-]\d{4})\s*(\d{2}:\d{2}(?::\d{2})?)\s*(.+)$/u', $line, $match)
                && ! preg_match('/(?:พิมพ์|printed|generated)/iu', implode(' ', array_slice($lines, max(0, $index - 3), 3)))
            ) {
                $date = $this->normalizeStatementDate($match[1]);
                $body = trim($match[2].' '.$match[3]);
                $pendingDate = $date;
                $pendingTime = null;
                $pendingRow = [
                    'date' => $date,
                    'body' => $body,
                    'parts' => [$body],
                ];
                continue;
            } elseif (preg_match('/^(\d{2}\/\d{2}\/(?:\d{4}|\d{2}))\s+(.+)$/u', $line, $match)) {
                $date = $match[1];
                $body = trim($match[2]);
                $pendingDate = $date;
                $pendingTime = null;
            }

            if ($pendingRow !== null) {
                $amountTokens = $this->amountTokensInLine($line);

                if (count($amountTokens) >= 2) {
                    $row = $this->makeBankStatementRowFromDescription(
                        $fileName,
                        $pendingRow['date'],
                        trim(implode(' ', $pendingRow['parts'])),
                        $amountTokens,
                        $previousBalance
                    );

                    if ($row !== null) {
                        $previousBalance = $this->amountToFloat($row['data']['ยอดคงเหลือ']);
                        $rows[] = $row;
                    }

                    $pendingRow = null;
                    continue;
                }

                if (! $this->isIgnoredBankLine($line)
                    && ! preg_match('/^--\s*(?:page\s*)?\d+(?:\s+of\s+\d+)?\s*--$/iu', $line)
                    && ! preg_match('/^\d{1,2}\s+ถึง\s+\d{1,2}$/u', $line)
                ) {
                    $pendingRow['parts'][] = $line;
                }

                continue;
            }

            if (! $date) {
                continue;
            }

            if ($pendingTime && ! preg_match('/^\d{2}:\d{2}\b/u', $body)) {
                $body = $pendingTime.' '.$body;
            }

            if (! preg_match_all('/[0-9]{1,3}(?:,[0-9]{3})*\.\d{2}|[0-9]+\.\d{2}/u', $body, $amountMatches, PREG_OFFSET_CAPTURE)) {
                continue;
            }

            if (count($amountMatches[0]) < 2) {
                continue;
            }

            $row = $this->makeBankStatementRow($fileName, $date, $body, $amountMatches[0], $previousBalance);

            if ($row !== null) {
                $extraDescription = $this->nextBankDescriptionLine($lines, $index);

                if ($extraDescription !== '') {
                    $row['data']['รายละเอียดรายการ'] = trim($row['data']['รายละเอียดรายการ'].' '.$extraDescription);
                    $index++;
                }

                $previousBalance = $this->amountToFloat($row['data']['ยอดคงเหลือ']);
                $pendingTime = null;
                $rows[] = $row;
            }
        }

        return $rows;
    }

    private function makeBankStatementRowFromDescription(string $fileName, string $date, string $description, array $amountTokens, ?float $previousBalance): ?array
    {
        $balanceToken = $amountTokens[count($amountTokens) - 1];
        $balance = $balanceToken[0];
        $currentBalance = $this->amountToFloat($balance);
        $amount = $this->resolveTransactionAmount($amountTokens, $previousBalance, $currentBalance);
        $description = trim($description);

        if ($description === '' || preg_match('/^\d+$/u', $description)) {
            return null;
        }

        $code = $this->bankCodeFromText($description);
        $type = $this->bankTransactionType($previousBalance, $currentBalance, $code, $description);

        return [
            'file_name' => $fileName,
            'data' => [
                'วันที่' => $date,
                'ประเภท' => $type,
                'รายละเอียดรายการ' => $description,
                'รายรับ' => $type === 'ฝาก' ? $amount : '-',
                'รายจ่าย' => $type === 'ถอน' ? $amount : '-',
                'ยอดคงเหลือ' => $balance,
                'หมายเหตุ' => '-',
            ],
        ];
    }

    private function makeBankStatementRow(string $fileName, string $date, string $body, array $amountTokens, ?float $previousBalance): ?array
    {
        $balanceToken = $amountTokens[count($amountTokens) - 1];
        $balance = $balanceToken[0];
        $currentBalance = $this->amountToFloat($balance);
        $amount = $this->resolveTransactionAmount($amountTokens, $previousBalance, $currentBalance);
        $description = $this->bankDescription($body, $amountTokens, $balanceToken);

        if ($description === '' || preg_match('/^\d+$/u', $description)) {
            return null;
        }

        $code = $this->bankCodeFromText($body);
        $type = $this->bankTransactionType($previousBalance, $currentBalance, $code, $description);

        return [
            'file_name' => $fileName,
            'data' => [
                'วันที่' => $date,
                'ประเภท' => $type,
                'รายละเอียดรายการ' => $description,
                'รายรับ' => $type === 'ฝาก' ? $amount : '-',
                'รายจ่าย' => $type === 'ถอน' ? $amount : '-',
                'ยอดคงเหลือ' => $balance,
                'หมายเหตุ' => '-',
            ],
        ];
    }

    private function amountTokensInLine(string $line): array
    {
        if (! preg_match_all('/[0-9]{1,3}(?:,[0-9]{3})*\.\d{2}|[0-9]+\.\d{2}/u', $line, $matches, PREG_OFFSET_CAPTURE)) {
            return [];
        }

        return $matches[0];
    }

    private function descriptionBeforeAmounts(string $line, array $amountTokens): string
    {
        $firstAmount = $amountTokens[0] ?? null;

        if ($firstAmount === null) {
            return trim($line);
        }

        return trim(substr($line, 0, $firstAmount[1]));
    }

    private function firstAmountInFollowingLines(array $lines, int $startIndex): ?string
    {
        for ($index = $startIndex; $index < min(count($lines), $startIndex + 4); $index++) {
            $line = trim(preg_replace('/\s+/u', ' ', (string) $lines[$index]));
            $tokens = $this->amountTokensInLine($line);

            if ($tokens !== []) {
                return $tokens[0][0];
            }
        }

        return null;
    }

    private function normalizeStatementDate(string $date): string
    {
        return str_replace(['.', '-'], '/', $date);
    }

    private function parseColumnarBankStatementText(array $lines, string $fileName): array
    {
        $rows = [];
        $pages = $this->splitBankStatementPages($lines);
        $carryBalance = null;

        foreach ($pages as $pageLines) {
            $pageLines = array_values(array_filter(array_map(
                fn ($line) => trim(preg_replace('/\s+/u', ' ', (string) $line)),
                $pageLines
            )));
            $dateItems = [];

            foreach ($pageLines as $index => $line) {
                $dateItem = $this->columnarBankDateItem($line, $index);

                if ($dateItem !== null) {
                    $dateItems[] = $dateItem;
                }
            }

            if ($dateItems === []) {
                continue;
            }

            $amountBlocks = $this->columnarBankAmountBlocks($pageLines);
            $matched = $this->matchColumnarBankBlocks($dateItems, $amountBlocks, $carryBalance);

            if ($matched === null) {
                continue;
            }

            $descriptions = $this->columnarBankDescriptions($pageLines, $dateItems, count($dateItems));

            foreach ($dateItems as $rowIndex => $dateItem) {
                $previousBalance = $matched['previous_balances'][$rowIndex] ?? $carryBalance;
                $currentBalance = $matched['balances'][$rowIndex] ?? null;

                if ($currentBalance === null) {
                    continue;
                }

                $amount = $matched['amounts'][$rowIndex] ?? null;

                if ($amount === null && $previousBalance !== null) {
                    $amount = number_format(abs($currentBalance - $previousBalance), 2, '.', ',');
                }

                if ($amount === null || $amount === '0.00') {
                    continue;
                }

                $description = trim(implode(' ', array_filter([
                    $dateItem['code'],
                    $dateItem['description'],
                    $descriptions[$rowIndex] ?? '',
                ])));
                $type = $this->bankTransactionType($previousBalance, $currentBalance, $dateItem['code'], $description);

                $rows[] = [
                    'file_name' => $fileName,
                    'data' => [
                        'วันที่' => $dateItem['date'],
                        'ประเภท' => $type,
                        'รายละเอียดรายการ' => $description !== '' ? $description : '-',
                        'รายรับ' => $type === 'ฝาก' ? $amount : '-',
                        'รายจ่าย' => $type === 'ถอน' ? $amount : '-',
                        'ยอดคงเหลือ' => number_format($currentBalance, 2, '.', ','),
                        'หมายเหตุ' => '-',
                    ],
                ];

                $carryBalance = $currentBalance;
            }
        }

        return $rows;
    }

    private function splitBankStatementPages(array $lines): array
    {
        $pages = [];
        $current = [];

        foreach ($lines as $line) {
            $current[] = $line;

            if (preg_match('/--\s*(?:page\s*)?\d+(?:\s+of\s+\d+)?\s*--/iu', (string) $line)) {
                $pages[] = $current;
                $current = [];
            }
        }

        if ($current !== []) {
            $pages[] = $current;
        }

        return $pages;
    }

    private function columnarBankDateItem(string $line, int $index): ?array
    {
        if (preg_match('/^(?:B\/F|C\/F|CIF|CN|Page|Total|DR\.?|CR\.?)/iu', $line)) {
            return null;
        }

        if (! preg_match('/^([0-9OoQDIiltTUuSsAAD\/\-.]{6,14})(?:\s+(.+))?$/u', $line, $match)) {
            return null;
        }

        $date = $this->normalizeColumnarBankDate($match[1]);

        if ($date === null) {
            return null;
        }

        $rest = trim($match[2] ?? '');
        $code = '';
        $description = '';

        if ($rest !== '' && preg_match('/^([A-Z0-9]{2,})(?:\s+(.+))?$/iu', $rest, $restMatch)) {
            $code = strtoupper($restMatch[1]);
            $description = trim($restMatch[2] ?? '');
        } else {
            $description = $rest;
        }

        return [
            'index' => $index,
            'date' => $date,
            'code' => $code,
            'description' => $description,
        ];
    }

    private function normalizeColumnarBankDate(string $value): ?string
    {
        $normalized = strtr($value, [
            'O' => '0',
            'o' => '0',
            'Q' => '0',
            'D' => '0',
            'I' => '1',
            'l' => '1',
            'i' => '1',
            '|' => '1',
            '!' => '1',
            't' => '1',
            'T' => '1',
            'U' => '1',
            's' => '5',
            'S' => '5',
            'A' => '4',
        ]);
        $digits = preg_replace('/\D/u', '', $normalized);

        if ($digits === null || strlen($digits) < 6) {
            return null;
        }

        $day = substr($digits, 0, 2);
        $year = strlen($digits) >= 8 ? substr($digits, -4) : substr($digits, -2);
        $middle = substr($digits, 2, -strlen($year));
        $monthCandidates = [];

        if (strlen($middle) > 2) {
            for ($index = 1; $index <= strlen($middle) - 2; $index++) {
                $monthCandidates[] = substr($middle, $index, 2);
            }

            $monthCandidates[] = substr($middle, 0, 2);
        }

        $monthCandidates[] = strlen($middle) >= 2 ? substr($middle, -2) : str_pad($middle, 2, '0', STR_PAD_LEFT);

        foreach (array_unique(array_filter($monthCandidates)) as $month) {
            if (checkdate((int) $month, (int) $day, (int) $year)) {
                return $day.'/'.$month.'/'.$year;
            }
        }

        return null;
    }

    private function columnarBankAmountBlocks(array $lines): array
    {
        $blocks = [];
        $current = [];

        foreach ($lines as $index => $line) {
            $amount = $this->normalizedBankAmountFromLine($line);

            if ($amount !== null) {
                $current[] = [
                    'index' => $index,
                    'amount' => $amount,
                    'float' => $this->amountToFloat($amount),
                ];
                continue;
            }

            if ($current !== []) {
                $blocks[] = $current;
                $current = [];
            }
        }

        if ($current !== []) {
            $blocks[] = $current;
        }

        return array_values(array_filter($blocks, fn ($block) => count($block) >= 2));
    }

    private function normalizedBankAmountFromLine(string $line): ?string
    {
        if (! preg_match('/-?[0-9OoQDIiltTUuRrSs][0-9OoQDIiltTUuRrSs,\.\s"\']*[.,][0-9OoQDIiltTUuRrSs\s]{2,4}/u', $line, $match)) {
            return null;
        }

        $raw = strtr($match[0], [
            'O' => '0',
            'o' => '0',
            'Q' => '0',
            'D' => '0',
            'I' => '1',
            'l' => '1',
            'i' => '1',
            '|' => '1',
            '!' => '1',
            't' => '1',
            'T' => '1',
            'U' => '1',
            'u' => '1',
            'R' => '1',
            'r' => '1',
            's' => '5',
            'S' => '5',
        ]);
        $clean = preg_replace('/[^0-9.\-]/u', '', $raw);

        if ($clean === null || $clean === '' || ! str_contains($clean, '.')) {
            return null;
        }

        $lastDot = strrpos($clean, '.');
        $whole = preg_replace('/\D/u', '', substr($clean, 0, $lastDot));
        $decimal = substr((string) preg_replace('/\D/u', '', substr($clean, $lastDot + 1)), 0, 2);

        if ($whole === null || $whole === '' || $decimal === null || strlen($decimal) !== 2) {
            return null;
        }

        $number = (float) ($whole.'.'.$decimal);

        return number_format(abs($number), 2, '.', ',');
    }

    private function matchColumnarBankBlocks(array $dateItems, array $amountBlocks, ?float $carryBalance): ?array
    {
        $rowCount = count($dateItems);
        $best = null;

        foreach ($amountBlocks as $balanceBlock) {
            if (count($balanceBlock) < $rowCount) {
                continue;
            }

            $balanceValues = array_map(fn ($item) => $item['float'], $balanceBlock);

            if (count(array_filter($balanceValues, fn ($value) => $value <= 0.0)) > floor(count($balanceValues) / 2)) {
                continue;
            }

            for ($offset = 0; $offset <= max(0, count($balanceValues) - $rowCount); $offset++) {
                $rowBalances = array_slice($balanceValues, $offset, $rowCount);
                $previousBalances = [];

                foreach ($rowBalances as $index => $balance) {
                    $previousBalances[] = $index === 0
                        ? ($offset > 0 ? $balanceValues[$offset - 1] : $carryBalance)
                        : $rowBalances[$index - 1];
                }

                foreach ($amountBlocks as $amountBlock) {
                    if ($amountBlock === $balanceBlock || count($amountBlock) < $rowCount) {
                        continue;
                    }

                    $amounts = array_slice(array_map(fn ($item) => $item['amount'], $amountBlock), 0, $rowCount);
                    $score = $this->scoreColumnarBankMatch($previousBalances, $rowBalances, $amounts);

                    if ($best === null || $score > $best['score']) {
                        $best = [
                            'score' => $score,
                            'previous_balances' => $previousBalances,
                            'balances' => $rowBalances,
                            'amounts' => $amounts,
                        ];
                    }
                }

                if ($best === null && $carryBalance !== null) {
                    $best = [
                        'score' => 0,
                        'previous_balances' => $previousBalances,
                        'balances' => $rowBalances,
                        'amounts' => array_map(
                            fn ($index) => $previousBalances[$index] !== null
                                ? number_format(abs($rowBalances[$index] - $previousBalances[$index]), 2, '.', ',')
                                : null,
                            array_keys($rowBalances)
                        ),
                    ];
                }
            }
        }

        return $best;
    }

    private function scoreColumnarBankMatch(array $previousBalances, array $balances, array $amounts): int
    {
        $score = 0;

        foreach ($balances as $index => $balance) {
            if (! isset($previousBalances[$index], $amounts[$index])) {
                continue;
            }

            $diff = abs($balance - $previousBalances[$index]);
            $amount = $this->amountToFloat($amounts[$index]);

            if (abs($diff - $amount) < 0.05) {
                $score += 4;
            } elseif ($amount > 0) {
                $score += 1;
            }
        }

        return $score;
    }

    private function columnarBankDescriptions(array $lines, array $dateItems, int $rowCount): array
    {
        $descriptions = array_fill(0, $rowCount, '');
        $dateIndexes = array_flip(array_map(fn ($item) => $item['index'], $dateItems));
        $candidates = [];

        foreach ($lines as $index => $line) {
            if (isset($dateIndexes[$index])
                || $this->normalizedBankAmountFromLine($line) !== null
                || $this->isIgnoredBankLine($line)
                || preg_match('/^(?:B\/F|C\/F|CIF|CN|Page|Total|DR\.?|CR\.?|Savings|Account|Statement)$/iu', $line)
                || preg_match('/^\d{1,4}\s+[A-Z0-9\-]+$/iu', $line)
            ) {
                continue;
            }

            if (preg_match('/(?:TR\s*to|TRto|ZCK|ZICID|EXP|FEE|TAX|ICAS|Subscription|PMO|PBS|SDCK|SWFE|IORS|BOR|BSD)/iu', $line)) {
                $candidates[] = $line;
            }
        }

        foreach ($candidates as $index => $candidate) {
            if ($index >= $rowCount) {
                break;
            }

            $descriptions[$index] = $candidate;
        }

        return $descriptions;
    }

    private function isIgnoredBankLine(string $line): bool
    {
        return preg_match('/^(?:-|DESC\s*:|NOTE\s*:|TOTAL\s|Date\/Time|วันที่\/เวลา|Time\s*Code|www\.|SCB Call Center|ฝ่ายบริการลูกค้า|This document|by the Bank|เอกสารฉบับนี้|ข้อความหรือข้อมูล|ต่อธนาคาร|รายการเดินบัญชี|ACCOUNT STATEMENT|Account No\.|เลขที่บัญชี|Savings\b|\d+\s*\/\s*\d+$)/iu', $line) === 1;
    }

    private function resolveTransactionAmount(array $amountTokens, ?float $previousBalance, float $currentBalance): string
    {
        $candidates = array_slice($amountTokens, 0, -1);

        if ($previousBalance !== null) {
            $diff = abs($currentBalance - $previousBalance);

            foreach ($candidates as $candidate) {
                if (abs($this->amountToFloat($candidate[0]) - $diff) < 0.01) {
                    return $candidate[0];
                }
            }
        }

        return $candidates[count($candidates) - 1][0];
    }

    private function bankDescription(string $body, array $amountTokens, array $balanceToken): string
    {
        $firstAmount = $amountTokens[0];
        $prefix = trim(substr($body, 0, $firstAmount[1]));
        $suffix = trim(substr($body, $balanceToken[1] + strlen($balanceToken[0])));
        $prefix = preg_replace('/^(\d{2}:\d{2})(?=[A-Z0-9])/u', '$1 ', $prefix);

        return trim($prefix.($suffix !== '' ? ' '.$suffix : ''));
    }

    private function nextBankDescriptionLine(array $lines, int $currentIndex): string
    {
        $nextLine = trim(preg_replace('/\s+/u', ' ', $lines[$currentIndex + 1] ?? ''));

        if ($nextLine === ''
            || $this->isIgnoredBankLine($nextLine)
            || preg_match('/^\d{2}\/\d{2}\/\d{2,4}$/u', $nextLine)
            || preg_match('/^\d{2}:\d{2}$/u', $nextLine)
            || preg_match('/[0-9]{1,3}(?:,[0-9]{3})*\.\d{2}|[0-9]+\.\d{2}/u', $nextLine)
        ) {
            return '';
        }

        return $nextLine;
    }

    private function bankCodeFromText(string $text): string
    {
        if (preg_match('/\b(X1|X2|IN|TX|FE|CR|DR|DEP|WDL|TRF|ATS|CHQ|ATM|CDM)(?:\/|\b)/iu', $text, $match)) {
            return strtoupper($match[1]);
        }

        return '';
    }

    private function amountToFloat(string $amount): float
    {
        return (float) str_replace(',', '', $amount);
    }

    private function bankTransactionType(?float $previousBalance, float $currentBalance, string $code, string $description): string
    {
        if ($previousBalance !== null) {
            if ($currentBalance > $previousBalance) {
                return 'ฝาก';
            }

            if ($currentBalance < $previousBalance) {
                return 'ถอน';
            }
        }

        $description = mb_strtolower($description);

        if (in_array($code, ['X2', 'TX', 'DR', 'WDL', 'FEE'], true)
            || str_contains($description, 'จ่าย')
            || str_contains($description, 'ถอน')
            || str_contains($description, 'โอนไป')
            || str_contains($description, 'โอนออก')
            || str_contains($description, 'ค่าธรรมเนียม')
            || str_contains($description, 'ชำระ')
            || str_contains($description, 'debit')
            || str_contains($description, 'withdraw')
            || str_contains($description, 'payment')
            || str_contains($description, 'fee')
        ) {
            return 'ถอน';
        }

        if (in_array($code, ['X1', 'IN', 'CR', 'DEP', 'CDM'], true)
            || str_contains($description, 'รับ')
            || str_contains($description, 'ฝาก')
            || str_contains($description, 'โอนเข้า')
            || str_contains($description, 'จาก')
            || str_contains($description, 'credit')
            || str_contains($description, 'deposit')
            || str_contains($description, 'incoming')
        ) {
            return 'ฝาก';
        }

        return 'ฝาก';
    }

    private function filterBankRowsForTab(array $rows, string $tab): array
    {
        if ($tab === 'ฝาก') {
            return array_values(array_map(
                fn ($row) => [
                    'file_name' => $row['file_name'],
                    'data' => [
                        'วันที่' => $row['data']['วันที่'],
                        'รายละเอียดรายการ' => $row['data']['รายละเอียดรายการ'],
                        'ยอดฝาก' => $row['data']['รายรับ'],
                        'ยอดคงเหลือ' => $row['data']['ยอดคงเหลือ'],
                        'หมายเหตุ' => $row['data']['หมายเหตุ'],
                    ],
                ],
                array_filter($rows, fn ($row) => $row['data']['ประเภท'] === 'ฝาก')
            ));
        }

        if ($tab === 'ถอน') {
            return array_values(array_map(
                fn ($row) => [
                    'file_name' => $row['file_name'],
                    'data' => [
                        'วันที่' => $row['data']['วันที่'],
                        'รายละเอียดรายการ' => $row['data']['รายละเอียดรายการ'],
                        'ยอดถอน' => $row['data']['รายจ่าย'],
                        'ยอดคงเหลือ' => $row['data']['ยอดคงเหลือ'],
                        'หมายเหตุ' => $row['data']['หมายเหตุ'],
                    ],
                ],
                array_filter($rows, fn ($row) => $row['data']['ประเภท'] === 'ถอน')
            ));
        }

        return $rows;
    }

    private function attachmentsForFiles(array $files, string $tab, int $pageStart = 1, int $chunkSize = 5, bool $skipPdfSplit = false): array
    {
        $attachments = [];

        foreach ($files as $file) {
            $mimeType = $file->getMimeType() ?: $file->getClientMimeType();

            if (! $skipPdfSplit && $this->shouldChunkScan($tab) && $this->isPdfFile($file, $mimeType)) {
                $attachments = [
                    ...$attachments,
                    ...$this->splitPdfIntoAttachments($file, $pageStart, $chunkSize),
                ];
                continue;
            }

            $attachments[] = [
                'source_name' => $file->getClientOriginalName(),
                'display_name' => $file->getClientOriginalName(),
                'mime_type' => $mimeType,
                'path' => $file->getRealPath(),
                'cleanup' => false,
            ];
        }

        return $attachments;
    }

    private function isPdfFile($file, ?string $mimeType): bool
    {
        $extension = strtolower((string) $file->getClientOriginalExtension());
        $clientMimeType = strtolower((string) $file->getClientMimeType());
        $detectedMimeType = strtolower((string) $mimeType);

        return $extension === 'pdf'
            || in_array($clientMimeType, ['application/pdf', 'application/x-pdf'], true)
            || in_array($detectedMimeType, ['application/pdf', 'application/x-pdf'], true);
    }

    private function splitPdfIntoAttachments($file, int $pageStart, int $chunkSize): array
    {
        $attachments = [];

        try {
            $reader = new Fpdi();
            $pageCount = $reader->setSourceFile($file->getRealPath());
            $startPage = max(1, min($pageStart, $pageCount));
            $endPage = min($pageCount, $startPage + $chunkSize - 1);
            $nextPage = $endPage < $pageCount ? $endPage + 1 : null;

            $pdf = new Fpdi();
            $pdf->setSourceFile($file->getRealPath());

            for ($pageNo = $startPage; $pageNo <= $endPage; $pageNo++) {
                $template = $pdf->importPage($pageNo);
                $size = $pdf->getTemplateSize($template);
                $pdf->AddPage($size['orientation'], [$size['width'], $size['height']]);
                $pdf->useTemplate($template);
            }

            $path = tempnam(sys_get_temp_dir(), 'scan-bank-');
            $pdf->Output($path, 'F');

            $this->scanMeta = [
                'page_start' => $startPage,
                'page_end' => $endPage,
                'page_total' => $pageCount,
                'next_page_start' => $nextPage,
                'chunk_size' => $chunkSize,
                'has_more' => $nextPage !== null,
            ];

            $attachments[] = [
                'source_name' => $file->getClientOriginalName(),
                'display_name' => $file->getClientOriginalName().' หน้า '.$startPage.'-'.$endPage,
                'mime_type' => 'application/pdf',
                'path' => $path,
                'cleanup' => true,
            ];
        } catch (Throwable $exception) {
            Log::warning('PDF chunk split failed, falling back to original PDF', [
                'file' => $file->getClientOriginalName(),
                'message' => $exception->getMessage(),
            ]);

            $this->scanMeta = [
                'page_start' => null,
                'page_end' => null,
                'page_total' => null,
                'next_page_start' => null,
                'chunk_size' => $chunkSize,
                'has_more' => false,
            ];

            return [[
                'source_name' => $file->getClientOriginalName(),
                'display_name' => $file->getClientOriginalName(),
                'mime_type' => $file->getMimeType() ?: $file->getClientMimeType(),
                'path' => $file->getRealPath(),
                'cleanup' => false,
            ]];
        }

        return $attachments;
    }

    private function cleanupAttachments(array $attachments): void
    {
        foreach ($attachments as $attachment) {
            if (($attachment['cleanup'] ?? false) && is_file($attachment['path'])) {
                @unlink($attachment['path']);
            }
        }
    }

    private function shouldChunkScan(string $tab): bool
    {
        return in_array($tab, ['รายการเดินบัญชี', 'bank', 'ฝาก', 'ถอน'], true);
    }

    private function columnsForTab(string $tab): array
    {
        if (in_array($tab, ['รายการเดินบัญชี', 'bank'], true)) {
            return ['วันที่', 'ประเภท', 'รายละเอียดรายการ', 'รายรับ', 'รายจ่าย', 'ยอดคงเหลือ', 'หมายเหตุ'];
        }

        if ($tab === 'ฝาก') {
            return ['วันที่', 'รายละเอียดรายการ', 'ยอดฝาก', 'ยอดคงเหลือ', 'หมายเหตุ'];
        }

        if ($tab === 'ถอน') {
            return ['วันที่', 'รายละเอียดรายการ', 'ยอดถอน', 'ยอดคงเหลือ', 'หมายเหตุ'];
        }

        if (in_array($tab, ['รับ', 'จ่าย'], true)) {
            return ['วันที่', 'ประเภท', 'รายละเอียดรายการ', 'จำนวน', 'รหัสบัญชี', 'หมายเหตุ'];
        }

        if ($tab === 'ซื้อ') {
            return ['วันที่', 'เลขที่ใบแจ้งหนี้', 'Seller (ผู้ขาย)', 'TAX ID', 'ก่อน VAT', 'VAT', 'ยอดรวมสุทธิ', 'รหัสบัญชี', 'หมายเหตุ'];
        }

        return ['วันที่', 'เลขที่ใบแจ้งหนี้', 'Buyer (ผู้ซื้อ)', 'TAX ID', 'ก่อน VAT', 'VAT', 'ยอดรวมสุทธิ', 'รหัสบัญชี', 'หมายเหตุ'];
    }

    private function prompt(string $tab, array $columns, array $attachments, string $textContext = ''): string
    {
        $fileNames = collect($attachments)
            ->values()
            ->map(fn ($attachment, $index) => ($index + 1).'. '.$attachment['display_name'].' (return file_name as "'.$attachment['source_name'].'")')
            ->implode("\n");

        $columnList = collect($columns)->map(fn ($column) => "\"{$column}\"")->implode(', ');
        $sampleFields = collect($columns)
            ->map(fn ($column) => "        \"{$column}\": \"value or -\"")
            ->implode(",\n");
        $tabLabel = $this->tabLabel($tab);
        $textContextBlock = $textContext !== ''
            ? "\n\nExtracted PDF text/OCR context follows. Use it together with the attached PDF image/layout. The text may be columnar, garbled, or out of row order, but it often contains dates, codes, amounts, balances, refs, and descriptions:\n<<<PDF_TEXT_CONTEXT\n{$textContext}\nPDF_TEXT_CONTEXT\n"
            : '';

        return <<<PROMPT
You are an accounting document extraction assistant.
Read the attached document files for the "{$tabLabel}" document type. The files may be PDFs or images.
{$textContextBlock}

Files are provided in this exact order:
{$fileNames}

Return only valid JSON with this shape:
{
  "results": [
    {
      "file_name": "original file name",
      "data": {
{$sampleFields}
      }
    }
  ]
}

Rules:
- For invoice/payment documents, return one result per attached file, in the same order as the attached files.
- For bank statement documents, return one result per matching transaction row and set "file_name" to the source uploaded file name.
- Use these exact Thai field names: {$columnList}
- For ใบขาย, extract only "Buyer (ผู้ซื้อ)" as the customer/buyer company name.
- For ใบซื้อ, extract only "Seller (ผู้ขาย)" as the issuer/seller/vendor company name.
- Do not add seller and buyer together in the same table.
- For รายการเดินบัญชี, extract every visible bank statement transaction row in the exact top-to-bottom order shown in the PDF. Do not reorder by date across pages or months.
- For รายการเดินบัญชี, set "ประเภท" to exactly "ฝาก" for credit/incoming/deposit rows and exactly "ถอน" for debit/outgoing/withdrawal rows.
- For รายการเดินบัญชี, put credit/incoming/deposit amount only in "รายรับ" and put "-" in "รายจ่าย".
- For รายการเดินบัญชี, put debit/outgoing/withdrawal amount only in "รายจ่าย" and put "-" in "รายรับ".
- For รายการเดินบัญชี, keep "รายรับ" and "รายจ่าย" as positive text amounts as shown in the statement. Do not use negative signs.
- For รายการเดินบัญชี, never copy the running balance into "รายรับ" or "รายจ่าย".
- For รายการเดินบัญชี, if a row contains both debit and credit columns, choose the non-empty transaction amount column. Do not infer an amount from "ยอดคงเหลือ".
- For bank statements from any bank, common columns are Date, Time, Debit, Credit, Amount, Balance, Description, Channel, Code, Branch, Teller, Cheque No., or Ref. The running balance must go only to "ยอดคงเหลือ".
- For bank statements from any bank, determine deposit/withdrawal by comparing the current row balance with the previous balance shown above it, including "ยอดเงินคงเหลือยกมา" / "Balance brought forward" when visible. If balance increases, it is "ฝาก". If balance decreases, it is "ถอน".
- If a statement has separate Debit and Credit columns, Debit is "ถอน" / "รายจ่าย" and Credit is "ฝาก" / "รายรับ".
- Some Thai bank PDFs/OCR render columns as separate vertical groups instead of one row. Reconstruct each transaction by matching the Nth date/code row with the Nth amount row, Nth balance row, and Nth description/ref row on the same page.
- For columnar statements, values like B/F, C/F, Page DR, Total DR/CR, account details, and page totals are not transactions. Use B/F only as the previous balance for classifying the next rows.
- For TTB/Thanachart-like statements, rows may look like "23.01.202511:24:45KBANKTransfer in ..." with no spaces between date, time, channel, and description. Split this as date 23/01/2025, time 11:24:45, then narration before the amount columns.
- If balance comparison is not possible, use transaction hints: X1, IN, CR, DEP, CDM, deposit, credit, incoming, รับโอน, โอนเข้า, ฝาก are usually "ฝาก"; X2, TX, DR, WDL, debit, withdraw, payment, fee, จ่าย, ถอน, โอนไป, โอนออก, ค่าธรรมเนียม, ชำระ are usually "ถอน".
- Include time, code, channel, reference, and narration together in "รายละเอียดรายการ" so the row remains traceable, for example "11:46 X2 ENET จ่ายบิล METROPOLITAN WATERWORKS A".
- SCB examples:
  - Previous balance 158,919.15 and row "08/12/25 11:46 X2 ENET 2,122.38 156,796.77 จ่ายบิล ..." means "ประเภท" = "ถอน", "รายรับ" = "-", "รายจ่าย" = "2,122.38", "ยอดคงเหลือ" = "156,796.77".
  - Previous balance 156,258.25 and row "09/12/25 01:31 X1 BCMS 550.90 156,809.15 DCP ..." means "ประเภท" = "ฝาก", "รายรับ" = "550.90", "รายจ่าย" = "-", "ยอดคงเหลือ" = "156,809.15".
- Ignore summary/footer rows such as TOTAL AMOUNTS, TOTAL ITEMS, BALANCE BROUGHT FORWARD, page numbers, signature text, account name, account number, branch, and statement period.
- For ฝากเงิน, include only deposit/credit/incoming transactions and ignore withdrawals/debits.
- For ถอนเงิน, include only withdrawal/debit/outgoing transactions and ignore deposits/credits.
- For bank statement rows, put the transaction narration in "รายละเอียดรายการ".
- If a value is not found, use "-".
- Keep numeric amounts as text with decimals if visible.
- Do not include markdown, explanation, or extra keys.
PROMPT;
    }

    private function tabLabel(string $tab): string
    {
        return match ($tab) {
            'ขาย' => 'ใบขาย',
            'ซื้อ' => 'ใบซื้อ',
            'รับ' => 'รับเงิน',
            'จ่าย' => 'จ่ายเงิน',
            'รายการเดินบัญชี', 'bank' => 'รายการเดินบัญชี',
            'ฝาก' => 'ฝากเงิน',
            'ถอน' => 'ถอนเงิน',
            default => $tab,
        };
    }

    private function stripJsonFence(string $text): string
    {
        return trim(preg_replace('/^```(?:json)?|```$/m', '', trim($text)));
    }
}
