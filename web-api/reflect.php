<?php
// 本番出勤簿（xlsx）への反映。index.php から呼ばれる。
declare(strict_types=1);

function drive_token(array $config, string $email): string {
    $tokensPath = __DIR__ . '/tokens.php';
    $tokens = is_file($tokensPath) ? require $tokensPath : [];
    $refresh = $tokens[$email] ?? null;
    if (!$refresh) {
        throw new RuntimeException('Googleドライブ連携が未設定です。連携ボタンから許可してください。');
    }
    $ch = curl_init('https://oauth2.googleapis.com/token');
    curl_setopt_array($ch, [
        CURLOPT_POST => true,
        CURLOPT_POSTFIELDS => http_build_query([
            'client_id' => $config['google_client_id'],
            'client_secret' => $config['google_client_secret'],
            'refresh_token' => $refresh,
            'grant_type' => 'refresh_token',
        ]),
        CURLOPT_RETURNTRANSFER => true, CURLOPT_TIMEOUT => 20,
    ]);
    $res = json_decode((string)curl_exec($ch), true);
    curl_close($ch);
    if (empty($res['access_token'])) {
        throw new RuntimeException('Googleドライブの認証が切れています。連携し直してください。');
    }
    return $res['access_token'];
}

function drive_api(string $token, string $method, string $url, $body = null, ?string $contentType = null) {
    $ch = curl_init($url);
    $headers = ['Authorization: Bearer ' . $token];
    if ($contentType) $headers[] = 'Content-Type: ' . $contentType;
    curl_setopt_array($ch, [
        CURLOPT_CUSTOMREQUEST => $method,
        CURLOPT_HTTPHEADER => $headers,
        CURLOPT_RETURNTRANSFER => true, CURLOPT_TIMEOUT => 60,
    ]);
    if ($body !== null) curl_setopt($ch, CURLOPT_POSTFIELDS, $body);
    $res = curl_exec($ch);
    $status = (int)curl_getinfo($ch, CURLINFO_RESPONSE_CODE);
    curl_close($ch);
    if ($status < 200 || $status >= 300) {
        throw new RuntimeException('Googleドライブでエラー（HTTP ' . $status . '）');
    }
    return $res;
}

// 年フォルダ（例: 2027年）の中の 出勤簿_*_{year}.xlsx を探す。年が変われば自動で切り替わる。
function find_workbook(string $token, int $year): array {
    $q = urlencode("name = '{$year}年' and mimeType = 'application/vnd.google-apps.folder' and trashed = false");
    $folders = json_decode(drive_api($token, 'GET',
        "https://www.googleapis.com/drive/v3/files?q={$q}&fields=files(id,name)"), true);
    foreach ($folders['files'] ?? [] as $folder) {
        $q2 = urlencode("'{$folder['id']}' in parents and name contains '出勤簿' and name contains '_{$year}.xlsx' and trashed = false");
        $files = json_decode(drive_api($token, 'GET',
            "https://www.googleapis.com/drive/v3/files?q={$q2}&fields=files(id,name,parents)"), true);
        foreach ($files['files'] ?? [] as $f) {
            if (strpos($f['name'], 'バックアップ') === false) return $f;
        }
    }
    throw new RuntimeException("{$year}年の出勤簿ファイルが見つかりません。{$year}年フォルダに配置されているか確認してください。");
}

function col_letter(int $i): string { return chr(64 + $i); } // A=1..M=13

// セル1つを書き換える（既存の書式 s属性は引き継ぐ）
function set_cell(string $xml, string $ref, string $type, $val): string {
    if ($type === 's') {
        $cellXml = ($val === '' || $val === null) ? "<c r=\"{$ref}\"/>" :
            "<c r=\"{$ref}\" t=\"inlineStr\"><is><t>" . htmlspecialchars((string)$val, ENT_XML1) . '</t></is></c>';
    } elseif ($type === 't') {
        if ($val === '' || $val === null) { $cellXml = "<c r=\"{$ref}\"/>"; }
        else {
            [$h, $m] = array_map('intval', explode(':', (string)$val));
            $frac = ($h * 60 + $m) / 1440;
            $cellXml = "<c r=\"{$ref}\"><v>{$frac}</v></c>";
        }
    } elseif ($type === 'n') {
        $cellXml = $val === null ? "<c r=\"{$ref}\"/>" : "<c r=\"{$ref}\"><v>{$val}</v></c>";
    } else {
        $cellXml = "<c r=\"{$ref}\" t=\"b\"><v>" . ($val ? 1 : 0) . '</v></c>';
    }
    if (preg_match('/<c r="' . $ref . '"[^>]*\ss="(\d+)"/', $xml, $mm)) {
        $cellXml = preg_replace('/<c r="' . $ref . '"/', "<c r=\"{$ref}\" s=\"{$mm[1]}\"", $cellXml, 1);
    }
    $pattern = '/<c r="' . $ref . '"(?:\s[^>]*?)?(?:\/>|>.*?<\/c>)/s';
    if (preg_match($pattern, $xml)) {
        return preg_replace($pattern, str_replace('\\', '\\\\', $cellXml), $xml, 1);
    }
    $row = (int)preg_replace('/\D/', '', $ref);
    if (preg_match('/<row r="' . $row . '"[^>]*>/', $xml, $mm, PREG_OFFSET_CAPTURE)) {
        $pos = $mm[0][1] + strlen($mm[0][0]);
        return substr($xml, 0, $pos) . $cellXml . substr($xml, $pos);
    }
    throw new RuntimeException("行 {$row} が見つかりません。");
}

// xlsxの該当月シート・該当日行の入力セルだけを書き換える（数式・書式は保持）
// $header があれば現場所定（5行目: 勤務形態C・開始D・終了E・休憩F・現場名J・氏名M）も書く
function edit_xlsx(string $bytes, array $entries, ?array $header = null): string {
    $tmp = tempnam(sys_get_temp_dir(), 'att');
    file_put_contents($tmp, $bytes);
    $zip = new ZipArchive();
    if ($zip->open($tmp) !== true) throw new RuntimeException('出勤簿ファイルを開けませんでした。');

    $workbook = $zip->getFromName('xl/workbook.xml');
    $rels = $zip->getFromName('xl/_rels/workbook.xml.rels');
    preg_match_all('/<sheet[^>]*name="([^"]+)"[^>]*r:id="([^"]+)"/', $workbook, $sm, PREG_SET_ORDER);
    preg_match_all('/<Relationship[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"/', $rels, $rm, PREG_SET_ORDER);
    $relMap = [];
    foreach ($rm as $r) $relMap[$r[1]] = $r[2];
    $sheetPath = [];
    foreach ($sm as $s) {
        $target = $relMap[$s[2]] ?? '';
        $sheetPath[$s[1]] = strpos($target, 'xl/') === 0 ? $target : 'xl/' . ltrim($target, '/');
    }

    $byMonth = [];
    foreach ($entries as $en) {
        $byMonth[(int)substr($en['date'], 5, 2)][] = $en;
    }

    foreach ($byMonth as $month => $list) {
        $path = $sheetPath[$month . '月'] ?? null;
        if (!$path) throw new RuntimeException($month . '月シートが見つかりません。');
        $xml = $zip->getFromName($path);
        foreach ($list as $en) {
            $day = (int)substr($en['date'], 8, 2);
            $row = 7 + $day;
            $cells = [
                'C' => ['s', $en['category'] ?? ''],
                'D' => ['t', $en['startTime'] ?? ''],
                'E' => ['t', $en['endTime'] ?? ''],
                'F' => ['t', $en['breakTime'] ?? ''],
                'J' => ['s', $en['workplace'] ?? ''],
                'K' => ['n', $en['expense'] ?? null],
                'L' => ['b', !empty($en['commuterPass'])],
                'M' => ['s', $en['note'] ?? ''],
            ];
            foreach ($cells as $col => [$type, $val]) {
                $xml = set_cell($xml, $col . $row, $type, $val);
            }
        }
        if ($header) {
            $hcells = [
                'C' => ['s', $header['workType'] ?? ''],
                'D' => ['t', $header['startTime'] ?? ''],
                'E' => ['t', $header['endTime'] ?? ''],
                'F' => ['t', $header['breakTime'] ?? ''],
                'J' => ['s', $header['siteName'] ?? ''],
                'M' => ['s', $header['name'] ?? ''],
            ];
            foreach ($hcells as $col => [$type, $val]) {
                if ($val === '' || $val === null) continue; // 空欄は既存値を消さない
                $xml = set_cell($xml, $col . '5', $type, $val);
            }
            if (!empty($header['confirmed'])) {
                $xml = set_cell($xml, 'N5', 'b', true); // 入力確定済チェック
            }
        }
        $zip->addFromString($path, $xml);
    }
    $zip->close();
    $out = file_get_contents($tmp);
    unlink($tmp);
    return $out;
}

function do_reflect(array $config, string $email, array $entries, ?array $header = null): array {
    if (!$entries) throw new RuntimeException('反映する入力がありません。');
    $token = drive_token($config, $email);
    $years = array_unique(array_map(fn($e) => (int)substr($e['date'], 0, 4), $entries));
    $results = [];
    foreach ($years as $year) {
        $list = array_values(array_filter($entries, fn($e) => (int)substr($e['date'], 0, 4) === $year));
        $file = find_workbook($token, $year);
        $bytes = drive_api($token, 'GET',
            "https://www.googleapis.com/drive/v3/files/{$file['id']}?alt=media");
        // バックアップは1つだけ。既存があれば中身を上書きし、増やさない。
        $backupName = preg_replace('/\.xlsx$/', '_バックアップ.xlsx', $file['name']);
        $parent = $file['parents'][0] ?? '';
        $q = urlencode("'{$parent}' in parents and name contains '_バックアップ' and trashed = false");
        $existing = json_decode(drive_api($token, 'GET',
            "https://www.googleapis.com/drive/v3/files?q={$q}&fields=files(id,name)"), true);
        if (!empty($existing['files'])) {
            $backupId = $existing['files'][0]['id'];
            drive_api($token, 'PATCH',
                "https://www.googleapis.com/upload/drive/v3/files/{$backupId}?uploadType=media",
                $bytes, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
            if ($existing['files'][0]['name'] !== $backupName) {
                drive_api($token, 'PATCH',
                    "https://www.googleapis.com/drive/v3/files/{$backupId}",
                    json_encode(['name' => $backupName]), 'application/json');
            }
        } else {
            drive_api($token, 'POST',
                "https://www.googleapis.com/drive/v3/files/{$file['id']}/copy",
                json_encode(['name' => $backupName, 'parents' => $file['parents']]), 'application/json');
        }
        $edited = edit_xlsx($bytes, $list, $header);
        drive_api($token, 'PATCH',
            "https://www.googleapis.com/upload/drive/v3/files/{$file['id']}?uploadType=media",
            $edited, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        $results[] = ['year' => $year, 'file' => $file['name'], 'backup' => $backupName,
                      'dates' => array_map(fn($e) => $e['date'], $list)];
    }
    return $results;
}

// 本番出勤簿から対象月の確定状態・現場所定・日次入力を読み出す
function do_production(array $config, string $email, int $year, int $month): array {
    $token = drive_token($config, $email);
    $file = find_workbook($token, $year);
    $bytes = drive_api($token, 'GET',
        "https://www.googleapis.com/drive/v3/files/{$file['id']}?alt=media");
    $tmp = tempnam(sys_get_temp_dir(), 'att');
    file_put_contents($tmp, $bytes);
    $zip = new ZipArchive();
    if ($zip->open($tmp) !== true) throw new RuntimeException('出勤簿ファイルを開けませんでした。');
    $shared = [];
    $ss = $zip->getFromName('xl/sharedStrings.xml');
    if ($ss !== false && preg_match_all('/<si>(.*?)<\/si>/s', $ss, $m)) {
        foreach ($m[1] as $si) {
            preg_match_all('/<t[^>]*>(.*?)<\/t>/s', $si, $tm);
            $shared[] = html_entity_decode(implode('', $tm[1]), ENT_XML1, 'UTF-8');
        }
    }
    $workbook = $zip->getFromName('xl/workbook.xml');
    $rels = $zip->getFromName('xl/_rels/workbook.xml.rels');
    preg_match_all('/<sheet[^>]*name="([^"]+)"[^>]*r:id="([^"]+)"/', $workbook, $sm, PREG_SET_ORDER);
    preg_match_all('/<Relationship[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"/', $rels, $rm, PREG_SET_ORDER);
    $relMap = [];
    foreach ($rm as $r) $relMap[$r[1]] = $r[2];
    $path = null;
    foreach ($sm as $s) {
        if ($s[1] === $month . '月') {
            $target = $relMap[$s[2]] ?? '';
            $path = strpos($target, 'xl/') === 0 ? $target : 'xl/' . ltrim($target, '/');
        }
    }
    if (!$path) throw new RuntimeException($month . '月シートが見つかりません。');
    $xml = $zip->getFromName($path);
    $zip->close();
    unlink($tmp);
    $cells = [];
    if (preg_match_all('/<c r="([A-Z]+\d+)"([^>]*)>(.*?)<\/c>/s', $xml, $cm, PREG_SET_ORDER)) {
        foreach ($cm as $c) {
            [, $ref, $attrs, $inner] = $c;
            if (preg_match('/t="inlineStr"/', $attrs)) {
                preg_match_all('/<t[^>]*>(.*?)<\/t>/s', $inner, $tm);
                $cells[$ref] = html_entity_decode(implode('', $tm[1]), ENT_XML1, 'UTF-8');
            } elseif (preg_match('/<v>(.*?)<\/v>/s', $inner, $vm)) {
                $v = $vm[1];
                if (preg_match('/t="s"/', $attrs)) $cells[$ref] = $shared[(int)$v] ?? '';
                elseif (preg_match('/t="b"/', $attrs)) $cells[$ref] = ($v === '1');
                else $cells[$ref] = is_numeric($v) ? (float)$v : $v;
            }
        }
    }
    $time = function ($v) {
        if (!is_numeric($v)) return '';
        $mins = (int)round(((float)$v - floor((float)$v)) * 1440);
        return sprintf('%02d:%02d', intdiv($mins, 60), $mins % 60);
    };
    $header = [
        'workType' => $cells['C5'] ?? '', 'startTime' => $time($cells['D5'] ?? null),
        'endTime' => $time($cells['E5'] ?? null), 'breakTime' => $time($cells['F5'] ?? null),
        'siteName' => $cells['J5'] ?? '', 'name' => $cells['M5'] ?? '',
        'confirmed' => !empty($cells['N5']),
    ];
    $rows = [];
    for ($d = 1; $d <= 31; $d++) {
        $r = 7 + $d;
        if (!isset($cells['C' . $r]) && !isset($cells['D' . $r])) continue;
        $rows[] = [
            'date' => sprintf('%04d-%02d-%02d', $year, $month, $d),
            'category' => $cells['C' . $r] ?? '',
            'startTime' => $time($cells['D' . $r] ?? null),
            'endTime' => $time($cells['E' . $r] ?? null),
            'breakTime' => $time($cells['F' . $r] ?? null),
            'workplace' => $cells['J' . $r] ?? '',
            'expense' => $cells['K' . $r] ?? null,
            'commuterPass' => !empty($cells['L' . $r]),
            'note' => $cells['M' . $r] ?? '',
        ];
    }
    return ['file' => $file['name'], 'header' => $header, 'rows' => $rows];
}
