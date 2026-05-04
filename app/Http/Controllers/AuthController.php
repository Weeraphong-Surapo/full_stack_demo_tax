<?php

namespace App\Http\Controllers;

use Illuminate\Http\JsonResponse;
use Illuminate\Http\RedirectResponse;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\Http;
use Inertia\Inertia;
use Inertia\Response;

class AuthController extends Controller
{
    public function showLogin(Request $request): Response|RedirectResponse
    {
        if ($request->session()->has('auth_token')) {
            return redirect('/');
        }

        return Inertia::render('Login');
    }

    public function login(Request $request): JsonResponse|RedirectResponse
    {
        $validated = $request->validate([
            'email' => ['required', 'email', 'max:150'],
            'password' => ['required', 'string', 'min:6', 'max:72'],
        ]);

        $response = Http::timeout(10)
            ->asJson()
            ->post('https://seminar2515.com/api/login', [
                'email' => $validated['email'],
                'password' => $validated['password'],
            ]);

        $data = $response->json();

        $token = $data['token'] ?? data_get($data, 'data.token');
        $user = $data['user'] ?? data_get($data, 'data.user') ?? [];

        if ($response->failed() || ! is_array($data) || ! $token) {
            return response()->json([
                'message' => 'Invalid email or password',
            ], 401);
        }

        if (! is_array($user)) {
            $user = [];
        }

        $user = [
            'email' => $validated['email'],
            ...$user,
        ];

        $request->session()->regenerate();
        $request->session()->put('auth_token', $token);
        $request->session()->put('auth_user', $user);
        $request->session()->put('auth_payload', $data);

        return response()->json([
            'success' => true,
            'data' => [
                'token' => $token,
                'user' => $user,
            ],
            'message' => $data['message'] ?? 'Login successful',
        ]);
    }

    public function logout(Request $request): RedirectResponse
    {
        $request->session()->forget(['auth_token', 'auth_user', 'auth_payload']);
        $request->session()->invalidate();
        $request->session()->regenerateToken();

        return redirect('/login');
    }
}
