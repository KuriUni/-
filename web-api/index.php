<?php
// 出勤簿中継API（2415.jp / Core Server）
// 入力ページ → このAPI → Apps Script（入力用スプレッドシート）
// 合言葉とApps ScriptのURLは config.php（このファイルと同じ場所、Webからは読めない）に置く。
declare(strict_types=1);

header('Content-Type: application/json; charset=utf-8');
header('Cache-Control: no-store');

function reply(array $data, int $status = 200): void {
    http_response_code($status);
    echo json_encode($data, JSON_UNESCAPED_UNICODE);
    exit;
}

$configPath = __DIR__ . '/config.php';
if (!is_file($configPath)) {
    reply(['ok' => false, 'error' => 'サーバー設定が未完了です。'], 500);
}
$config = require $configPath;

if ($_SERVER['REQUEST_METHOD'] === 'GET') {
    reply(['ok' => true, 'service' => 'attendance-relay']);
}
if ($_SERVER['REQUEST_METHOD'] !== 'POST') {
    reply(['ok' => false, 'error' => 'POSTのみ受け付けます。'], 405);
}

$raw = file_get_contents('php://input');
$body = json_decode($raw ?: '', true);
if (!is_array($body)) {
    reply(['ok' => false, 'error' => 'JSON形式で送ってください。'], 400);
}
$authed = hash_equals((string)$config['token'], (string)($body['token'] ?? ''));
$authEmail = null;
if (!$authed && !empty($body['id_token'])) {
    // Googleアカウント認証（ウェブサイト入力用）
    $ch = curl_init('https://oauth2.googleapis.com/tokeninfo?id_token=' . urlencode((string)$body['id_token']));
    curl_setopt_array($ch, [CURLOPT_RETURNTRANSFER => true, CURLOPT_TIMEOUT => 10]);
    $info = json_decode((string)curl_exec($ch), true);
    curl_close($ch);
    $authed = is_array($info)
        && ($info['aud'] ?? '') === ($config['google_client_id'] ?? '')
        && in_array(strtolower((string)($info['email'] ?? '')), $config['allowed_emails'] ?? [], true)
        && ($info['email_verified'] ?? '') === 'true';
    if ($authed) $authEmail = strtolower((string)$info['email']);
}
if (!$authed) {
    reply(['ok' => false, 'error' => '認証できませんでした。Googleアカウントでログインし直してください。'], 401);
}
unset($body['id_token']);
$action = (string)($body['action'] ?? '');
if (!in_array($action, ['ping', 'sync', 'list', 'markReflected', 'reflect', 'production'], true)) {
    reply(['ok' => false, 'error' => '不明な操作です。'], 400);
}

if ($action === 'reflect') {
    // 本番出勤簿への反映（Googleログインした本人のドライブへ）
    if (!$authEmail) {
        reply(['ok' => false, 'error' => '本番反映にはGoogleアカウントでのログインが必要です。'], 401);
    }
    require __DIR__ . '/reflect.php';
    try {
        $entries = $body['entries'] ?? [];
        $header = isset($body['header']) && is_array($body['header']) ? $body['header'] : null;
        $results = do_reflect($config, $authEmail, $entries, $header);
        // 反映待ちフラグを解除
        $dates = [];
        foreach ($results as $r) $dates = array_merge($dates, $r['dates']);
        $ch = curl_init($config['gas_url']);
        curl_setopt_array($ch, [
            CURLOPT_POST => true,
            CURLOPT_POSTFIELDS => json_encode(['token' => $config['gas_token'],
                'action' => 'markReflected', 'dates' => $dates]),
            CURLOPT_HTTPHEADER => ['Content-Type: application/json'],
            CURLOPT_RETURNTRANSFER => true, CURLOPT_FOLLOWLOCATION => true, CURLOPT_TIMEOUT => 30,
        ]);
        curl_exec($ch);
        curl_close($ch);
        reply(['ok' => true, 'results' => $results]);
    } catch (Throwable $e) {
        reply(['ok' => false, 'error' => $e->getMessage()], 500);
    }
}

if ($action === 'production') {
    // 合言葉認証（出勤簿入力ページ）でも読み出し可。所有者のドライブを読む。
    if (!$authEmail) $authEmail = $config['allowed_emails'][0] ?? null;
    if (!$authEmail) {
        reply(['ok' => false, 'error' => '本番の読み出しにはGoogleアカウントでのログインが必要です。'], 401);
    }
    require __DIR__ . '/reflect.php';
    try {
        $now = new DateTime('now', new DateTimeZone('Asia/Tokyo'));
        $year = (int)($body['year'] ?? $now->format('Y'));
        $month = (int)($body['month'] ?? $now->format('n'));
        reply(['ok' => true] + do_production($config, $authEmail, $year, $month));
    } catch (Throwable $e) {
        reply(['ok' => false, 'error' => $e->getMessage()], 500);
    }
}

// Apps Scriptへ中継（合言葉はサーバー側の値で送る）
$payload = $body;
$payload['token'] = $config['gas_token'];

$ch = curl_init($config['gas_url']);
curl_setopt_array($ch, [
    CURLOPT_POST => true,
    CURLOPT_POSTFIELDS => json_encode($payload, JSON_UNESCAPED_UNICODE),
    CURLOPT_HTTPHEADER => ['Content-Type: application/json'],
    CURLOPT_RETURNTRANSFER => true,
    CURLOPT_FOLLOWLOCATION => true,
    CURLOPT_TIMEOUT => 30,
]);
$response = curl_exec($ch);
$errno = curl_errno($ch);
$error = curl_error($ch);
$status = (int)curl_getinfo($ch, CURLINFO_RESPONSE_CODE);
curl_close($ch);

if ($errno !== 0 || $response === false) {
    reply(['ok' => false, 'error' => '中継先に接続できませんでした: ' . $error], 502);
}
$decoded = json_decode($response, true);
if (!is_array($decoded)) {
    reply(['ok' => false, 'error' => '中継先の応答を読み取れませんでした（HTTP ' . $status . '）。'], 502);
}
reply($decoded, $status >= 200 && $status < 300 ? 200 : $status);
