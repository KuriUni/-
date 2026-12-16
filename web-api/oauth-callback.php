<?php
// Googleドライブ連携のコールバック。refresh token を tokens.php に保存する。
declare(strict_types=1);
$config = require __DIR__ . '/config.php';

function page(string $msg): void {
    header('Content-Type: text/html; charset=utf-8');
    echo '<!DOCTYPE html><html lang="ja"><meta name="viewport" content="width=device-width,initial-scale=1">'
        . '<body style="font-family:sans-serif;padding:24px"><p>' . htmlspecialchars($msg) . '</p>'
        . '<p><a href="/app/">出勤簿入力へ戻る</a></p></body></html>';
    exit;
}

if (isset($_GET['start'])) {
    $params = http_build_query([
        'client_id' => $config['google_client_id'],
        'redirect_uri' => 'https://attendance.2415.jp/oauth-callback.php',
        'response_type' => 'code',
        'scope' => 'openid email https://www.googleapis.com/auth/drive',
        'access_type' => 'offline',
        'prompt' => 'consent',
    ]);
    header('Location: https://accounts.google.com/o/oauth2/v2/auth?' . $params);
    exit;
}

$code = $_GET['code'] ?? '';
if ($code === '') page('連携がキャンセルされました。');

$ch = curl_init('https://oauth2.googleapis.com/token');
curl_setopt_array($ch, [
    CURLOPT_POST => true,
    CURLOPT_POSTFIELDS => http_build_query([
        'code' => $code,
        'client_id' => $config['google_client_id'],
        'client_secret' => $config['google_client_secret'],
        'redirect_uri' => 'https://attendance.2415.jp/oauth-callback.php',
        'grant_type' => 'authorization_code',
    ]),
    CURLOPT_RETURNTRANSFER => true, CURLOPT_TIMEOUT => 20,
]);
$res = json_decode((string)curl_exec($ch), true);
curl_close($ch);
if (empty($res['refresh_token']) || empty($res['id_token'])) {
    page('連携に失敗しました。もう一度お試しください。');
}
$payload = json_decode(base64_decode(strtr(explode('.', $res['id_token'])[1], '-_', '+/')), true);
$email = strtolower((string)($payload['email'] ?? ''));
if (!in_array($email, $config['allowed_emails'] ?? [], true)) {
    page('このアカウントは許可されていません。');
}
$tokensPath = __DIR__ . '/tokens.php';
$tokens = is_file($tokensPath) ? require $tokensPath : [];
$tokens[$email] = $res['refresh_token'];
file_put_contents($tokensPath, "<?php\nreturn " . var_export($tokens, true) . ";\n", LOCK_EX);
page('Googleドライブ連携が完了しました。');
