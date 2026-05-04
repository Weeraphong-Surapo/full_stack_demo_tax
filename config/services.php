<?php

return [

    /*
    |--------------------------------------------------------------------------
    | Third Party Services
    |--------------------------------------------------------------------------
    |
    | This file is for storing the credentials for third party services such
    | as Mailgun, Postmark, AWS and more. This file provides the de facto
    | location for this type of information, allowing packages to have
    | a conventional file to locate the various service credentials.
    |
    */

    'postmark' => [
        'token' => env('POSTMARK_TOKEN'),
    ],

    'ses' => [
        'key' => env('AWS_ACCESS_KEY_ID'),
        'secret' => env('AWS_SECRET_ACCESS_KEY'),
        'region' => env('AWS_DEFAULT_REGION', 'us-east-1'),
    ],

    'slack' => [
        'notifications' => [
            'bot_user_oauth_token' => env('SLACK_BOT_USER_OAUTH_TOKEN'),
            'channel' => env('SLACK_BOT_USER_DEFAULT_CHANNEL'),
        ],
    ],

    'gemini' => [
        'key' => env('GEMINI_API_KEY'),
        'model' => env('GEMINI_MODEL', 'gemini-2.0-flash-lite'),
    ],

    'line' => [
        'channel_access_token' => env('LINE_CHANNEL_ACCESS_TOKEN'),
        'channel_secret' => env('LINE_CHANNEL_SECRET'),
        'scan_tab' => env('LINE_SCAN_TAB', 'ขาย'),
    ],

    'lazada' => [
        'client_id' => env('LAZADA_CLIENT_ID'),
        'redirect_uri' => env('LAZADA_REDIRECT_URI'),
        'auth_url' => env('LAZADA_AUTH_URL', 'https://auth.lazada.com/oauth/authorize'),
        'app_key' => env('LAZADA_APP_KEY'),
        'app_secret' => env('LAZADA_APP_SECRET'),
        'api_base' => env('LAZADA_API_BASE', 'https://api.lazada.co.th/rest'),
        'auth_api_base' => env('LAZADA_AUTH_API_BASE', 'https://auth.lazada.com/rest'),
        'access_token' => env('LAZADA_ACCESS_TOKEN'),
        'refresh_token' => env('LAZADA_REFRESH_TOKEN'),
        'products_path' => env('LAZADA_PRODUCTS_PATH', '/products/get'),
        'orders_path' => env('LAZADA_ORDERS_PATH', '/orders/get'),
        'finance_path' => env('LAZADA_FINANCE_PATH', '/finance/transaction/details/get'),
    ],

];
