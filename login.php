<?php
require_once __DIR__ . '/../../helpers/bootstrap.php';

if ($_SERVER['REQUEST_METHOD'] !== 'POST') method_not_allowed(['POST']);

$body   = sanitize_body(get_request_body(), ['email', 'password']);
$errors = validate($body, [
    'email'    => 'required|email|max:150',
    'password' => 'required|min:6|max:72',
]);

if ($errors) error('Validation failed', 422, $errors);

// Fetch from external API
$ch = curl_init('https://seminar2515.com/api/login');
curl_setopt_array($ch, [
    CURLOPT_POST           => 1,
    CURLOPT_RETURNTRANSFER => 1,
    CURLOPT_POSTFIELDS     => json_encode(['email' => $body['email'], 'password' => $body['password']]),
    CURLOPT_HTTPHEADER     => ['Content-Type: application/json'],
    CURLOPT_TIMEOUT        => 10,
]);
$response = curl_exec($ch);
$httpCode = curl_getinfo($ch, CURLINFO_HTTP_CODE);
$curlError = curl_error($ch);
curl_close($ch);

if ($curlError) {
    error('API connection failed: ' . $curlError, 503);
}

$data = json_decode($response, true);

if ($httpCode !== 200 || !$data || !isset($data['token'])) {
    error('Invalid email or password', 401);
}

// External API returns { status: "success", token: "...", user: {...} }
// Convert to our format { success: true, data: { token: "...", user: {...} } }
success(['token' => $data['token'], 'user' => $data['user']], $data['message'] ?? 'Login successful');
