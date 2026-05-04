<?php

namespace App\Http\Controllers;

use Illuminate\Http\JsonResponse;
use Illuminate\Http\Request;
use Illuminate\Http\RedirectResponse;
use Illuminate\Support\Facades\Cache;
use Illuminate\Support\Facades\Http;

class LazadaController extends Controller
{
    private const ACCESS_TOKEN_CACHE_KEY = 'lazada_access_token';
    private const REFRESH_TOKEN_CACHE_KEY = 'lazada_refresh_token';

    public function authUrl(): JsonResponse
    {
        $appKey = config('services.lazada.app_key');
        $authUrl = config('services.lazada.auth_url');
        $redirectUri = config('services.lazada.redirect_uri');

        if (! $appKey || ! $authUrl || ! $redirectUri) {
            return response()->json([
                'message' => 'ตั้งค่า Lazada ยังไม่ครบ: ต้องมี LAZADA_APP_KEY, LAZADA_AUTH_URL และ LAZADA_REDIRECT_URI',
            ], 422);
        }

        return response()->json([
            'url' => $authUrl.'?'.http_build_query([
                'response_type' => 'code',
                'force_auth' => 'true',
                'redirect_uri' => $redirectUri,
                'client_id' => $appKey,
            ]),
        ]);
    }

    public function callback(Request $request): RedirectResponse
    {
        $code = $request->query('code');

        if (! $code) {
            return redirect('/lazada')->with('error', 'Lazada callback ไม่มี code');
        }

        try {
            $this->createToken((string) $code);
            return redirect('/lazada');
        } catch (\RuntimeException $exception) {
            return redirect('/lazada')->with('error', $exception->getMessage());
        }
    }

    public function get(Request $request): JsonResponse
    {
        $payload = json_decode($request->input('obj', '{}'), true);
        $payload = is_array($payload) ? $payload : [];
        $condition = $payload['conditional1'] ?? 'productsPaginate';

        try {
            return match ($condition) {
                'customerPaginate' => response()->json([
                    'data' => $this->lazadaRows(config('services.lazada.orders_path'), $this->orderParams($payload)),
                ]),
                'financePaginate' => response()->json([
                    'data' => $this->lazadaRows(config('services.lazada.finance_path'), $this->financeParams($payload)),
                ]),
                'orderPaginate' => $this->lazadaPaginated(config('services.lazada.orders_path'), $this->orderParams($payload), $payload),
                default => $this->lazadaPaginated(config('services.lazada.products_path'), $this->productParams($payload), $payload),
            };
        } catch (\RuntimeException $exception) {
            return response()->json([
                'message' => $exception->getMessage(),
            ], 422);
        }
    }

    private function lazadaPaginated(string $path, array $params, array $payload): JsonResponse
    {
        $page = max(1, (int) ($payload['page'] ?? 1));
        $perPage = max(1, (int) ($payload['perPage'] ?? 10));
        $rows = $this->lazadaRows($path, [
            ...$params,
            'limit' => $perPage,
            'offset' => ($page - 1) * $perPage,
        ]);
        $total = $this->lastTotal ?: count($rows);
        $lastPage = max(1, (int) ceil($total / $perPage));

        return response()->json([
            'data' => $rows,
            'current_page' => $page,
            'per_page' => $perPage,
            'last_page' => $lastPage,
            'total' => $total,
        ]);
    }

    private int $lastTotal = 0;

    private function productParams(array $payload): array
    {
        return [];
    }

    private function orderParams(array $payload): array
    {
        return [
            'created_after' => now()->subDays(30)->toIso8601String(),
            'sort_direction' => 'DESC',
        ];
    }

    private function financeParams(array $payload): array
    {
        return [
            'start_time' => now()->subDays(30)->format('Y-m-d'),
            'end_time' => now()->format('Y-m-d'),
        ];
    }

    private function lazadaRows(string $path, array $params = []): array
    {
        $data = $this->lazadaRequest($path, $params);
        $rows = data_get($data, 'data.products')
            ?? data_get($data, 'data.orders')
            ?? data_get($data, 'data.transactions')
            ?? data_get($data, 'data.data')
            ?? data_get($data, 'data');
        $this->lastTotal = (int) (
            data_get($data, 'data.total_products')
            ?? data_get($data, 'data.countTotal')
            ?? data_get($data, 'data.total')
            ?? (is_array($rows) ? count($rows) : 0)
        );

        return is_array($rows) ? array_values($rows) : [];
    }

    private function lazadaRequest(string $path, array $params = []): array
    {
        $config = config('services.lazada');
        $appKey = $config['app_key'] ?? null;
        $appSecret = $config['app_secret'] ?? null;
        $accessToken = $this->accessToken();
        $apiBase = rtrim((string) ($config['api_base'] ?? ''), '/');

        if (! $appKey || ! $appSecret || ! $accessToken || ! $apiBase) {
            throw new \RuntimeException('ยังไม่มี Lazada access token: กดปุ่มเชื่อมต่อ Lazada หรือใส่ LAZADA_ACCESS_TOKEN ใน .env');
        }

        $path = '/'.ltrim($path, '/');
        $query = array_filter([
            ...$params,
            'app_key' => $appKey,
            'access_token' => $accessToken,
            'sign_method' => 'sha256',
            'timestamp' => now()->format('Y-m-d H:i:s'),
        ], fn ($value) => $value !== null && $value !== '');
        $query['sign'] = $this->sign($path, $query, $appSecret);
        $response = Http::timeout(60)->get($apiBase.$path, $query);

        if ($response->failed()) {
            throw new \RuntimeException($response->json('message') ?? $response->body());
        }

        $json = $response->json();

        if (data_get($json, 'code') && data_get($json, 'code') !== '0') {
            throw new \RuntimeException(data_get($json, 'message', 'Lazada API error'));
        }

        return is_array($json) ? $json : [];
    }

    private function createToken(string $code): void
    {
        $config = config('services.lazada');
        $appKey = $config['app_key'] ?? null;
        $appSecret = $config['app_secret'] ?? null;
        $authApiBase = rtrim((string) ($config['auth_api_base'] ?? ''), '/');

        if (! $appKey || ! $appSecret || ! $authApiBase) {
            throw new \RuntimeException('ตั้งค่า Lazada ยังไม่ครบ: ต้องมี LAZADA_APP_KEY, LAZADA_APP_SECRET และ LAZADA_AUTH_API_BASE');
        }

        $path = '/auth/token/create';
        $query = [
            'app_key' => $appKey,
            'code' => $code,
            'sign_method' => 'sha256',
            'timestamp' => now()->format('Y-m-d H:i:s'),
        ];
        $query['sign'] = $this->sign($path, $query, $appSecret);
        $response = Http::timeout(60)->get($authApiBase.$path, $query);

        if ($response->failed()) {
            throw new \RuntimeException($response->json('message') ?? $response->body());
        }

        $json = $response->json();
        $accessToken = data_get($json, 'access_token');
        $refreshToken = data_get($json, 'refresh_token');
        $expiresIn = (int) data_get($json, 'expires_in', 604800);

        if (! $accessToken) {
            throw new \RuntimeException(data_get($json, 'message', 'Lazada ไม่ส่ง access token กลับมา'));
        }

        Cache::put(self::ACCESS_TOKEN_CACHE_KEY, $accessToken, now()->addSeconds(max(60, $expiresIn - 60)));

        if ($refreshToken) {
            Cache::put(self::REFRESH_TOKEN_CACHE_KEY, $refreshToken, now()->addDays(30));
        }
    }

    private function accessToken(): ?string
    {
        return config('services.lazada.access_token')
            ?: Cache::get(self::ACCESS_TOKEN_CACHE_KEY);
    }

    private function sign(string $path, array $params, string $secret): string
    {
        ksort($params);
        $base = $path;

        foreach ($params as $key => $value) {
            $base .= $key.$value;
        }

        return strtoupper(hash_hmac('sha256', $base, $secret));
    }
}
