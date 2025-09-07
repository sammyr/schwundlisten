<?php
// index.php — Vanilla PHP + SQLite + Tailwind (CDN)
// Anforderungen:
// - Tabelle: Artikel | Anzahl | Preis | Abzug | Gesamt (Zahl) | Gesamt €
// - Abzug wird von Anzahl abgezogen (min 0, max Anzahl)
// - Zeilen- und Gesamtsumme berechnen und anzeigen
// - SQLite-DB automatisch anlegen und mit Beispieldaten füllen, wenn leer

declare(strict_types=1);

// ——— Helper ———
function h(string $s): string { return htmlspecialchars($s, ENT_QUOTES | ENT_SUBSTITUTE, 'UTF-8'); }

// ——— Aktivitätslog ———
function add_log(PDO $pdo, string $filialKey, int $jahr, int $monat, string $action, string $details, string $table): void {
  $pdo->exec('CREATE TABLE IF NOT EXISTS logs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    table_name TEXT NOT NULL,
    filial TEXT NOT NULL,
    jahr INTEGER NOT NULL,
    monat INTEGER NOT NULL,
    action TEXT NOT NULL,
    details TEXT,
    created_at TEXT NOT NULL DEFAULT (datetime("now"))
  )');
  $ins = $pdo->prepare('INSERT INTO logs(table_name, filial, jahr, monat, action, details) VALUES(?,?,?,?,?,?)');
  $ins->execute([$table, $filialKey, $jahr, $monat, $action, $details]);
}


function format_euro(float $v): string { return number_format($v, 2, ',', '.') . ' €'; }

// ——— Config & Autoloader ———
$config = @require __DIR__ . '/config.php';
if (!is_array($config)) { $config = ['mail'=>[], 'cron_token'=>'']; }
$autoload = __DIR__ . '/vendor/autoload.php';
if (file_exists($autoload)) { require $autoload; }
// Fallback: Manuell kopierte PHPMailer-Bibliothek einbinden, wenn kein Composer vorhanden ist
if (!class_exists(\PHPMailer\PHPMailer\PHPMailer::class)) {
  // Variante 1: PHPMailer/src/
  $pmSrc = __DIR__ . '/PHPMailer/src';
  if (is_dir($pmSrc)) {
    $ex = $pmSrc . '/Exception.php';
    $sm = $pmSrc . '/SMTP.php';
    $ph = $pmSrc . '/PHPMailer.php';
    if (file_exists($ex) && file_exists($sm) && file_exists($ph)) {
      require_once $ex; require_once $sm; require_once $ph;
    }
  }
}
if (!class_exists(\PHPMailer\PHPMailer\PHPMailer::class)) {
  // Variante 2: ältere Struktur PHPMailer/PHPMailerAutoload.php oder direkte Dateien
  $pmRoot = __DIR__ . '/PHPMailer';
  $autoloadPhp = $pmRoot . '/PHPMailerAutoload.php';
  if (file_exists($autoloadPhp)) {
    require_once $autoloadPhp;
  } else {
    $ex = $pmRoot . '/Exception.php';
    $sm = $pmRoot . '/SMTP.php';
    $ph = $pmRoot . '/PHPMailer.php';
    if (file_exists($ex) && file_exists($sm) && file_exists($ph)) {
      require_once $ex; require_once $sm; require_once $ph;
    }
  }
}

// Gemeinsame Monatsnamen
$MONTH_NAMES = [1=>'Januar',2=>'Februar',3=>'März',4=>'April',5=>'Mai',6=>'Juni',7=>'Juli',8=>'August',9=>'September',10=>'Oktober',11=>'November',12=>'Dezember'];

// SpreadsheetML als String erzeugen (für Excel .xls)
function makeSpreadsheetML(array $rows): string {
  $xml  = "<?xml version=\"1.0\"?>\n";
  $xml .= "<?mso-application progid=\"Excel.Sheet\"?>\n";
  $xml .= "<Workbook xmlns=\"urn:schemas-microsoft-com:office:spreadsheet\" \n".
          " xmlns:o=\"urn:schemas-microsoft-com:office:office\" \n".
          " xmlns:x=\"urn:schemas-microsoft-com:office:excel\" \n".
          " xmlns:ss=\"urn:schemas-microsoft-com:office:spreadsheet\" \n".
          " xmlns:html=\"http://www.w3.org/TR/REC-html40\">\n";
  $xml .= "<Styles>\n";
  $xml .= "  <Style ss:ID=\"sHeader\"><Font ss:Bold=\"1\"/><Interior ss:Color=\"#F3F4F6\" ss:Pattern=\"Solid\"/></Style>\n";
  $xml .= "  <Style ss:ID=\"sText\"></Style>\n";
  $xml .= "  <Style ss:ID=\"sInt\"><NumberFormat ss:Format=\"0\"/><Alignment ss:Horizontal=\"Right\"/></Style>\n";
  $xml .= "  <Style ss:ID=\"sNum\"><NumberFormat ss:Format=\"0.00\"/><Alignment ss:Horizontal=\"Right\"/></Style>\n";
  $xml .= "  <Style ss:ID=\"sCur\"><NumberFormat ss:Format=\"&quot;€&quot; #,##0.00\"/><Alignment ss:Horizontal=\"Right\"/></Style>\n";
  $xml .= "</Styles>\n";
  $xml .= "<Worksheet ss:Name=\"Schwundliste\">\n<Table>\n";
  $xml .= "<Row ss:StyleID=\"sHeader\"><Cell><Data ss:Type=\"String\">Artikel</Data></Cell><Cell><Data ss:Type=\"String\">Anzahl</Data></Cell><Cell><Data ss:Type=\"String\">Preis</Data></Cell><Cell><Data ss:Type=\"String\">Gesamt €</Data></Cell></Row>\n";
  foreach ($rows as $r) {
    $anz = (int)$r['anzahl'];
    $pr  = (float)$r['preis'];
    $sum = $anz * $pr;
    $xml .= "<Row>".
            "<Cell ss:StyleID=\"sText\"><Data ss:Type=\"String\">" . htmlspecialchars((string)$r['artikel'], ENT_QUOTES | ENT_SUBSTITUTE, 'UTF-8') . "</Data></Cell>".
            "<Cell ss:StyleID=\"sInt\"><Data ss:Type=\"Number\">$anz</Data></Cell>".
            "<Cell ss:StyleID=\"sNum\"><Data ss:Type=\"Number\">" . number_format($pr, 2, '.', '') . "</Data></Cell>".
            "<Cell ss:StyleID=\"sCur\"><Data ss:Type=\"Number\">" . number_format($sum, 2, '.', '') . "</Data></Cell>".
            "</Row>\n";
  }
  $xml .= "</Table>\n</Worksheet>\n</Workbook>";
  return $xml;
}

// Action aus der URL lesen (muss vor den Handlern passieren)
$exportAction = $_GET['action'] ?? '';

// ——— SQLite Setup ———
if (!in_array('sqlite', PDO::getAvailableDrivers(), true)) {
    http_response_code(500);
    echo '<!doctype html><meta charset="utf-8"><div style="font-family:system-ui,Segoe UI,Roboto;max-width:800px;margin:40px auto;line-height:1.5">';
    echo '<h1>Fehlende PDO-SQLite Erweiterung</h1>';
    echo '<p>Bitte aktivieren Sie die PHP-Erweiterung <code>pdo_sqlite</code> (z. B. in php.ini), damit diese App funktioniert.</p>';
    echo '</div>';
    exit;
}

// ——— GET: E-Mail Versand aller Filialen (aktueller Monat) ———
if ($exportAction === 'send_monthly_reports') {
  header('Content-Type: application/json; charset=utf-8');
  $token = $_GET['token'] ?? '';
  if (!isset($config['cron_token']) || $token !== (string)$config['cron_token']) {
    http_response_code(403);
    echo json_encode(['ok'=>false,'error'=>'forbidden']);
    exit;
  }

  // Monat/Jahr bestimmen (optional per GET überschreibbar)
  $y = isset($_GET['jahr']) ? (int)$_GET['jahr'] : (int)date('Y');
  $m = isset($_GET['monat']) ? max(1, min(12, (int)$_GET['monat'])) : (int)date('n');

  // PDO ggf. lokal initialisieren (falls globale Verbindung weiter unten erst angelegt wird)
  if (!isset($pdo) || !($pdo instanceof PDO)) {
    $dbDirLocal  = __DIR__ . DIRECTORY_SEPARATOR . 'data';
    $dbFileLocal = $dbDirLocal . DIRECTORY_SEPARATOR . 'app.sqlite';
    if (!is_dir($dbDirLocal)) { @mkdir($dbDirLocal, 0777, true); }
    try {
      $pdo = new PDO('sqlite:' . $dbFileLocal, null, null, [
        PDO::ATTR_ERRMODE => PDO::ERRMODE_EXCEPTION,
        PDO::ATTR_DEFAULT_FETCH_MODE => PDO::FETCH_ASSOC,
        PDO::ATTR_EMULATE_PREPARES => false,
      ]);
    } catch (Throwable $e) {
      http_response_code(500);
      echo json_encode(['ok'=>false,'error'=>'db-init-failed:' . $e->getMessage()]);
      exit;
    }
  }

  // Daten je Filiale sammeln und als XLS anhängen
  $attachments = [];
  foreach (['erkner','gosen','ruedersdorf'] as $slug) {
    $tbl  = sprintf('items_%s_%04d_%02d', $slug, $y, $m);
    $tblQ = '"' . $tbl . '"';
    $pdo->exec("CREATE TABLE IF NOT EXISTS $tblQ (id INTEGER PRIMARY KEY AUTOINCREMENT, artikel TEXT NOT NULL, anzahl INTEGER NOT NULL CHECK(anzahl>=0), preis REAL NOT NULL CHECK(preis>=0), abzug INTEGER NOT NULL DEFAULT 0 CHECK(abzug>=0), sort_order INTEGER)");
    try { $pdo->exec("ALTER TABLE $tblQ ADD COLUMN sort_order INTEGER"); } catch (Throwable $e) {}
    try { $pdo->exec("UPDATE $tblQ SET sort_order = id WHERE sort_order IS NULL"); } catch (Throwable $e) {}
    $rows = $pdo->query("SELECT artikel, anzahl, preis FROM $tblQ ORDER BY COALESCE(sort_order, id) ASC, id ASC")->fetchAll();
    $xml  = makeSpreadsheetML($rows);
    $attachments[] = [
      'filename' => 'schwundliste_' . $slug . '_' . sprintf('%04d-%02d', $y, $m) . '.xls',
      'content'  => $xml,
      'mime'     => 'application/vnd.ms-excel',
    ];

    // Protokoll (logs) als CSV anfügen
    try {
      $pdo->exec('CREATE TABLE IF NOT EXISTS logs (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        table_name TEXT NOT NULL,
        filial TEXT NOT NULL,
        jahr INTEGER NOT NULL,
        monat INTEGER NOT NULL,
        action TEXT NOT NULL,
        details TEXT,
        created_at TEXT NOT NULL DEFAULT (datetime("now"))
      )');
      $stmt = $pdo->prepare('SELECT created_at, action, details FROM logs WHERE table_name = ? OR (filial = ? AND jahr = ? AND monat = ?) ORDER BY datetime(created_at) ASC');
      $stmt->execute([$tbl, $slug, $y, $m]);
      $logs = $stmt->fetchAll();
      // CSV (mit BOM, Semikolon) bauen
      $csv = "\xEF\xBB\xBF" . 'Zeitpunkt;Aktion;Details' . "\r\n";
      foreach ($logs as $lg) {
        $ts = (string)($lg['created_at'] ?? '');
        $ts = preg_replace('/\.\d+$/', '', $ts);
        $action = str_replace(['\r','\n',';'], [' ',' ',' '], (string)($lg['action'] ?? ''));
        $details = str_replace(['\r','\n',';'], [' ',' ',' '], (string)($lg['details'] ?? ''));
        $csv .= $ts . ';' . $action . ';' . $details . "\r\n";
      }
      $attachments[] = [
        'filename' => 'logs_' . $slug . '_' . sprintf('%04d-%02d', $y, $m) . '.csv',
        'content'  => $csv,
        'mime'     => 'text/csv; charset=utf-8',
      ];
    } catch (Throwable $e) {
      // Ignorieren, E-Mail soll dennoch versendet werden
    }
  }

  // Jahres-ZIP + Backup vorbereiten (vor dem Mail-Versand)
  $zipAttached = false; $zipError = ''; $backupPath = ''; $zipAttachment = null;
  // ZIP mit allen 12 Monaten und allen Filialen
  try {
    if (class_exists('ZipArchive')) {
      $zip = new ZipArchive();
      $zipTmp = tempnam(sys_get_temp_dir(), 'schwund_zip_');
      $zipPath = $zipTmp . '.zip';
      @unlink($zipPath);
      if ($zip->open($zipPath, ZipArchive::CREATE) === true) {
        for ($mm = 1; $mm <= 12; $mm++) {
          foreach (['erkner','gosen','ruedersdorf'] as $slug) {
            $tbl  = sprintf('items_%s_%04d_%02d', $slug, $y, $mm);
            $tblQ = '"' . $tbl . '"';
            $pdo->exec("CREATE TABLE IF NOT EXISTS $tblQ (id INTEGER PRIMARY KEY AUTOINCREMENT, artikel TEXT NOT NULL, anzahl INTEGER NOT NULL CHECK(anzahl>=0), preis REAL NOT NULL CHECK(preis>=0), abzug INTEGER NOT NULL DEFAULT 0 CHECK(abzug>=0), sort_order INTEGER)");
            try { $pdo->exec("ALTER TABLE $tblQ ADD COLUMN sort_order INTEGER"); } catch (Throwable $e) {}
            try { $pdo->exec("UPDATE $tblQ SET sort_order = id WHERE sort_order IS NULL"); } catch (Throwable $e) {}
            $rows = $pdo->query("SELECT artikel, anzahl, preis FROM $tblQ ORDER BY COALESCE(sort_order, id) ASC, id ASC")->fetchAll();
            $xml  = makeSpreadsheetML($rows);
            $xlsName = sprintf('%04d/%02d/schwundliste_%s_%04d-%02d.xls', $y, $mm, $slug, $y, $mm);
            $zip->addFromString($xlsName, $xml);

            // Logs CSV
            $pdo->exec('CREATE TABLE IF NOT EXISTS logs (
              id INTEGER PRIMARY KEY AUTOINCREMENT,
              table_name TEXT NOT NULL,
              filial TEXT NOT NULL,
              jahr INTEGER NOT NULL,
              monat INTEGER NOT NULL,
              action TEXT NOT NULL,
              details TEXT,
              created_at TEXT NOT NULL DEFAULT (datetime("now"))
            )');
            $stmt = $pdo->prepare('SELECT created_at, action, details FROM logs WHERE table_name = ? OR (filial = ? AND jahr = ? AND monat = ?) ORDER BY datetime(created_at) ASC');
            $stmt->execute([$tbl, $slug, $y, $mm]);
            $logs = $stmt->fetchAll();
            $csv = "\xEF\xBB\xBF" . 'Zeitpunkt;Aktion;Details' . "\r\n";
            foreach ($logs as $lg) {
              $ts = (string)($lg['created_at'] ?? '');
              $ts = preg_replace('/\.[0-9]+$/', '', $ts);
              $action = str_replace(["\r","\n",";"], [' ',' ',' '], (string)($lg['action'] ?? ''));
              $details = str_replace(["\r","\n",";"], [' ',' ',' '], (string)($lg['details'] ?? ''));
              $csv .= $ts . ';' . $action . ';' . $details . "\r\n";
            }
            $logName = sprintf('%04d/%02d/logs_%s_%04d-%02d.csv', $y, $mm, $slug, $y, $mm);
            $zip->addFromString($logName, $csv);
          }
        }
        $zip->close();
        $zipAttached = true;
        $zipAttachment = [
          'filename' => 'schwundlisten_' . $y . '_alle_filialen.zip',
          'content'  => file_get_contents($zipPath),
          'mime'     => 'application/zip',
        ];
      } else { $zipError = 'zip-open-failed'; }
      @unlink($zipTmp);
      if (isset($zipPath)) { @unlink($zipPath); }
    } else {
      $zipError = 'ziparchive-missing';
    }
  } catch (Throwable $e) { $zipError = 'zip-error:' . $e->getMessage(); }

  // Backup der SQLite-Datenbank
  try {
    $dbPath = isset($dbFileLocal) ? $dbFileLocal : (isset($dbFile) ? $dbFile : (__DIR__ . DIRECTORY_SEPARATOR . 'data' . DIRECTORY_SEPARATOR . 'app.sqlite'));
    $backupDir = __DIR__ . DIRECTORY_SEPARATOR . 'data' . DIRECTORY_SEPARATOR . 'backups';
    if (!is_dir($backupDir)) { @mkdir($backupDir, 0777, true); }
    $stamp = date('Ymd_His');
    $backupPath = $backupDir . DIRECTORY_SEPARATOR . 'app_backup_' . $stamp . '.sqlite';
    @copy($dbPath, $backupPath);
  } catch (Throwable $e) { /* ignore */ }

  // Wenn ZIP erfolgreich erstellt wurde, nur dieses eine Attachment versenden
  if ($zipAttached && $zipAttachment) {
    $attachments = [$zipAttachment];
  }

  try {
    if (!class_exists(\PHPMailer\PHPMailer\PHPMailer::class)) {
      throw new RuntimeException('PHPMailer nicht installiert. Bitte Composer installieren.');
    }
    $mail = new \PHPMailer\PHPMailer\PHPMailer(true);
    $isDebug = isset($_GET['debug']) && (string)$_GET['debug'] === '1';
    $debugBuffer = '';
    if ($isDebug) {
      $mail->SMTPDebug = 2; // Client + Server
      $mail->Debugoutput = function($str, $level) use (&$debugBuffer) { $debugBuffer .= trim($str) . "\n"; };
    }
    $mail->isSMTP();
    $mail->Host = (string)($config['mail']['host'] ?? '');
    $mail->SMTPAuth = true;
    $mail->Username = (string)($config['mail']['username'] ?? '');
    $mail->Password = (string)($config['mail']['password'] ?? '');
    $enc = strtolower((string)($config['mail']['encryption'] ?? 'tls'));
    if ($enc === 'tls') { $mail->SMTPSecure = \PHPMailer\PHPMailer\PHPMailer::ENCRYPTION_STARTTLS; }
    elseif ($enc === 'ssl') { $mail->SMTPSecure = \PHPMailer\PHPMailer\PHPMailer::ENCRYPTION_SMTPS; }
    $mail->Port = (int)($config['mail']['port'] ?? 587);
    $mail->CharSet = 'UTF-8';

    $from = (string)($config['mail']['from'] ?? 'info@example.com');
    $fromName = (string)($config['mail']['from_name'] ?? 'Schwundliste');
    $toField = $config['mail']['to'] ?? '';
    $mail->setFrom($from, $fromName);
    // Mehrere Empfänger unterstützen (Array oder String mit Komma/Semikolon)
    $recipients = [];
    if (is_array($toField)) {
      $recipients = $toField;
    } else if (is_string($toField)) {
      $parts = preg_split('/[;,]+/', $toField) ?: [];
      foreach ($parts as $p) { $p = trim($p); if ($p !== '') { $recipients[] = $p; } }
    }
    foreach ($recipients as $rcpt) { $mail->addAddress($rcpt); }

    global $MONTH_NAMES; $monthName = $MONTH_NAMES[$m] ?? (string)$m;
    $subjectPrefix = (string)($config['mail']['subject_prefix'] ?? 'Schwundlisten');
    // Optional: eigener Betreff via GET subject mit Platzhaltern {monat}, {jahr}
    $customSubject = isset($_GET['subject']) ? (string)$_GET['subject'] : '';
    if ($customSubject !== '') {
      $mail->Subject = str_replace(['{monat}','{jahr}'], [$monthName, (string)$y], $customSubject);
    } else {
      $mail->Subject = $zipAttached ? ($subjectPrefix . ' – Gesamtjahr ' . $y) : ($subjectPrefix . ' – ' . $monthName . ' ' . $y);
    }
    // HTML-Mail aktivieren und kompakten Text setzen
    $mail->isHTML(true);
    $html  = '<!doctype html><html><head><meta charset="utf-8"></head><body style="margin:0;padding:0;background:#f8fafc">';
    $html .= '<div style="font-family:Segoe UI, Roboto, Arial, sans-serif;max-width:640px;margin:24px auto;padding:24px;background:#ffffff;border:1px solid #e5e7eb;border-radius:12px;color:#111827;">';
    $html .= '<h1 style="margin:0 0 12px;font-size:20px;line-height:1.3;font-weight:600;color:#111827;">Schwundlisten – ' . ($zipAttached ? ('Gesamtjahr ' . (int)$y) : (h($monthName) . ' ' . (int)$y)) . '</h1>';
    $html .= '<p style="margin:0 0 12px;font-size:16px;line-height:1.6;">Liebe Silvia,</p>';
    if ($zipAttached) {
      $html .= '<p style="margin:0;font-size:16px;line-height:1.6;">im Anhang findest du das Jahrespaket <strong>' . (int)$y . '</strong> (Erkner, Gosen, Rüdersdorf) als ZIP mit allen 12 Monaten – inklusive Tabellen (.xls) und Aktivitätsprotokollen (.csv).</p>';
    } else {
      $html .= '<p style="margin:0;font-size:16px;line-height:1.6;">im Anhang findest du die Schwundlisten für <strong>' . h($monthName) . ' ' . (int)$y . '</strong> (Erkner, Gosen, Rüdersdorf) sowie die zugehörigen Aktivitätsprotokolle als CSV.</p>';
    }
    $html .= '</div></body></html>';
    $mail->Body = $html;
    // Plaintext-Fallback
    if ($zipAttached) {
      $mail->AltBody = 'Liebe Silvia,\n\nim Anhang findest du das Jahrespaket ' . $y . ' (Erkner, Gosen, Rüdersdorf) als ZIP mit allen 12 Monaten – inklusive Tabellen (.xls) und Aktivitätsprotokollen (.csv).';
    } else {
      $mail->AltBody = 'Liebe Silvia,\n\nim Anhang findest du die Schwundlisten für ' . $monthName . ' ' . $y . ' (Erkner, Gosen, Rüdersdorf) sowie die zugehörigen Aktivitätsprotokolle als CSV.';
    }

    foreach ($attachments as $att) {
      $mail->addStringAttachment($att['content'], $att['filename'], 'base64', $att['mime']);
    }

    $mail->send();
    $annualZipStatus = isset($zipAttached)
      ? ($zipAttached ? 'attached' : ($zipError !== '' ? $zipError : 'skipped'))
      : 'not-run';
    $resp = ['ok'=>true, 'annual_zip' => $annualZipStatus, 'backup' => ($backupPath !== '' ? $backupPath : 'not-created')];
    if ($isDebug) { $resp['debug'] = $debugBuffer; }
    echo json_encode($resp);
  } catch (Throwable $e) {
    http_response_code(500);
    echo json_encode(['ok'=>false, 'error'=>$e->getMessage()]);
  }
  exit;
}

$dbDir  = __DIR__ . DIRECTORY_SEPARATOR . 'data';
$dbFile = $dbDir . DIRECTORY_SEPARATOR . 'app.sqlite';
if (!is_dir($dbDir)) {
    @mkdir($dbDir, 0777, true);
}

$pdo = new PDO('sqlite:' . $dbFile, null, null, [
    PDO::ATTR_ERRMODE => PDO::ERRMODE_EXCEPTION,
    PDO::ATTR_DEFAULT_FETCH_MODE => PDO::FETCH_ASSOC,
    PDO::ATTR_EMULATE_PREPARES => false,
]);

// Dynamische Tabellen (pro Filiale/Monat/Jahr) – benannte Filialen
$branches = [
  'erkner'      => 'Erkner',
  'gosen'       => 'Gosen',
  'ruedersdorf' => 'Rüdersdorf',
];
// Eingabe lesen und auf Slug normalisieren (Rückwärtskompatibilität für 1/2/3)
$filialRaw = $_POST['filial'] ?? ($_GET['filial'] ?? 'erkner');
if (is_numeric($filialRaw)) {
  $mapNum = ['1' => 'erkner', '2' => 'gosen', '3' => 'ruedersdorf'];
  $filialKey = $mapNum[(string)$filialRaw] ?? 'erkner';
} else {
  $filialKey = strtolower((string)$filialRaw);
  if (!array_key_exists($filialKey, $branches)) { $filialKey = 'erkner'; }
}
$jahr   = isset($_POST['jahr']) ? (int)$_POST['jahr'] : (isset($_GET['jahr']) ? (int)$_GET['jahr'] : (int)date('Y'));
$monat  = isset($_POST['monat']) ? max(1, min(12, (int)$_POST['monat'])) : (isset($_GET['monat']) ? max(1, min(12, (int)$_GET['monat'])) : (int)date('n'));
$table  = sprintf('items_%s_%04d_%02d', $filialKey, $jahr, $monat);
$tableSql = '"' . $table . '"';

$pdo->exec("CREATE TABLE IF NOT EXISTS $tableSql (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    artikel    TEXT    NOT NULL,
    anzahl     INTEGER NOT NULL CHECK(anzahl >= 0),
    preis      REAL    NOT NULL CHECK(preis >= 0),
    abzug      INTEGER NOT NULL DEFAULT 0 CHECK(abzug >= 0),
    sort_order INTEGER
)");
// Falls sort_order noch nicht existiert: hinzufügen und initial befüllen
try { $pdo->exec("ALTER TABLE $tableSql ADD COLUMN sort_order INTEGER"); } catch (Throwable $e) {}
try { $pdo->exec("UPDATE $tableSql SET sort_order = id WHERE sort_order IS NULL"); } catch (Throwable $e) {}

// Keine Seed-Daten mehr: neue Tabellen starten leer (0 Einträge)

// ——— GET: Excel-Export (.xls via SpreadsheetML) ———
if ($exportAction === 'export_csv') {
  // Excel 2003 XML (SpreadsheetML) ausgeben -> öffnet ohne Warnung, mit echten Zahlentypen und Styles
  $date = date('Y-m-d');
  $filename = 'schwundliste_' . $filialKey . '_' . sprintf('%04d-%02d', $jahr, $monat) . '_' . $date . '.xls';
  header('Content-Type: application/vnd.ms-excel');
  header('Content-Disposition: attachment; filename="' . $filename . '"');
  header('Pragma: public');
  header('Cache-Control: max-age=0');

  // Daten laden aus selektierter Tabelle (persistente Sortierung)
  $rows = $pdo->query("SELECT artikel, anzahl, preis FROM $tableSql ORDER BY COALESCE(sort_order, id) ASC, id ASC")->fetchAll();

  // SpreadsheetML-Dokument
  echo "<?xml version=\"1.0\"?>\n";
  echo "<?mso-application progid=\"Excel.Sheet\"?>\n";
  echo "<Workbook xmlns=\"urn:schemas-microsoft-com:office:spreadsheet\" \n".
       " xmlns:o=\"urn:schemas-microsoft-com:office:office\" \n".
       " xmlns:x=\"urn:schemas-microsoft-com:office:excel\" \n".
       " xmlns:ss=\"urn:schemas-microsoft-com:office:spreadsheet\" \n".
       " xmlns:html=\"http://www.w3.org/TR/REC-html40\">\n";
  echo "<Styles>\n";
  echo "  <Style ss:ID=\"sHeader\">\n";
  echo "    <Font ss:Bold=\"1\"/>\n";
  echo "    <Interior ss:Color=\"#F3F4F6\" ss:Pattern=\"Solid\"/>\n";
  echo "    <Borders>\n";
  echo "      <Border ss:Position=\"Bottom\" ss:LineStyle=\"Continuous\" ss:Weight=\"1\" ss:Color=\"#CCCCCC\"/>\n";
  echo "    </Borders>\n";
  echo "  </Style>\n";
  echo "  <Style ss:ID=\"sText\">\n";
  echo "    <Borders><Border ss:Position=\"Bottom\" ss:LineStyle=\"Continuous\" ss:Weight=\"1\" ss:Color=\"#DDDDDD\"/></Borders>\n";
  echo "  </Style>\n";
  echo "  <Style ss:ID=\"sInt\">\n";
  echo "    <NumberFormat ss:Format=\"0\"/>\n";
  echo "    <Alignment ss:Horizontal=\"Right\"/>\n";
  echo "    <Borders><Border ss:Position=\"Bottom\" ss:LineStyle=\"Continuous\" ss:Weight=\"1\" ss:Color=\"#DDDDDD\"/></Borders>\n";
  echo "  </Style>\n";
  echo "  <Style ss:ID=\"sNum\">\n";
  echo "    <NumberFormat ss:Format=\"0.00\"/>\n";
  echo "    <Alignment ss:Horizontal=\"Right\"/>\n";
  echo "    <Borders><Border ss:Position=\"Bottom\" ss:LineStyle=\"Continuous\" ss:Weight=\"1\" ss:Color=\"#DDDDDD\"/></Borders>\n";
  echo "  </Style>\n";
  echo "  <Style ss:ID=\"sCur\">\n";
  echo "    <NumberFormat ss:Format=\"&quot;€&quot; #,##0.00\"/>\n";
  echo "    <Alignment ss:Horizontal=\"Right\"/>\n";
  echo "    <Borders><Border ss:Position=\"Bottom\" ss:LineStyle=\"Continuous\" ss:Weight=\"1\" ss:Color=\"#DDDDDD\"/></Borders>\n";
  echo "  </Style>\n";
  echo "</Styles>\n";

  echo "<Worksheet ss:Name=\"Schwundliste\">\n";
  echo "  <Table>\n";
  // Kopfzeile
  echo "    <Row ss:StyleID=\"sHeader\">\n";
  echo "      <Cell><Data ss:Type=\"String\">Artikel</Data></Cell>\n";
  echo "      <Cell><Data ss:Type=\"String\">Anzahl</Data></Cell>\n";
  echo "      <Cell><Data ss:Type=\"String\">Preis</Data></Cell>\n";
  echo "      <Cell><Data ss:Type=\"String\">Gesamt €</Data></Cell>\n";
  echo "    </Row>\n";

  foreach ($rows as $r) {
    $anz = (int)$r['anzahl'];
    $pr  = (float)$r['preis'];
    $sum = $anz * $pr;
    echo "    <Row>\n";
    echo "      <Cell ss:StyleID=\"sText\"><Data ss:Type=\"String\">" . htmlspecialchars((string)$r['artikel'], ENT_QUOTES | ENT_SUBSTITUTE, 'UTF-8') . "</Data></Cell>\n";
    echo "      <Cell ss:StyleID=\"sInt\"><Data ss:Type=\"Number\">" . $anz . "</Data></Cell>\n";
    echo "      <Cell ss:StyleID=\"sNum\"><Data ss:Type=\"Number\">" . number_format($pr, 2, '.', '') . "</Data></Cell>\n";
    echo "      <Cell ss:StyleID=\"sCur\"><Data ss:Type=\"Number\">" . number_format($sum, 2, '.', '') . "</Data></Cell>\n";
    echo "    </Row>\n";
  }

  echo "  </Table>\n";
  echo "</Worksheet>\n";
  echo "</Workbook>";
  exit;
}

// ——— GET: PDF-Export (DIN A4) ———
if ($exportAction === 'export_pdf') {
  $date = date('Y-m-d');
  $filename = 'schwundliste_' . $filialKey . '_' . sprintf('%04d-%02d', $jahr, $monat) . '_' . $date . '.pdf';
  header('Content-Type: application/pdf');
  header('Content-Disposition: attachment; filename="' . $filename . '"');
  header('Pragma: public');
  header('Cache-Control: max-age=0');

  // Daten laden (persistente Sortierung)
  $rows = $pdo->query("SELECT artikel, anzahl, preis FROM $tableSql ORDER BY COALESCE(sort_order, id) ASC, id ASC")->fetchAll();
  $branchLabel = $branches[$filialKey] ?? ucfirst($filialKey);
  $monthName = $MONTH_NAMES[$monat] ?? (string)$monat;
  $title = 'Schwundliste — ' . $branchLabel . ' / ' . $monthName . ' ' . $jahr;

  // Hilfsfunktionen
  $to1252 = function(string $s): string {
    // Windows-1252, Euro-Zeichen behalten (//IGNORE statt //TRANSLIT)
    $s = str_replace(["\r","\n"], ' ', $s);
    $t = @iconv('UTF-8', 'Windows-1252//IGNORE', $s);
    if ($t === false) { $t = $s; }
    return $t;
  };
  $pdfEscape = function(string $s) use ($to1252): string {
    $s = $to1252($s);
    return str_replace(['\\','(',')'], ['\\\\','\\(','\\)'], $s);
  };
  $fmtMoney = function(float $v): string {
    return number_format($v, 2, ',', '.') . ' EUR'; // bewusst EUR statt € (Kompatibilität)
  };

  // Seitengröße A4 Portrait (pt)
  $W = 595.28; $H = 841.89; // 72dpi
  $margin = 36.0; // 0,5 Zoll
  $contentW = $W - 2*$margin;
  // Spaltenbreiten (optimiert)
  $colAnz = 70.0; $colPreis = 80.0; $colSum = 90.0; // feste Breiten für Zahlen
  $colArtikel = $contentW - ($colAnz + $colPreis + $colSum); // Rest für Artikel
  $lineH = 16.0;

  // Seiten-Streams sammeln
  $pages = [];
  $y = $H - $margin;
  $buf = '';
  // Text-Helfer (müssen vor erster Verwendung definiert sein)
  $estWidth = function(string $s, float $size) use ($to1252): float {
    $s = $to1252($s);
    return strlen($s) * 0.5 * $size; // grobe Breiten-Schätzung für Helvetica
  };
  $textAbs = function(float $x, float $yy, string $txt, float $size = 10.0, string $font = 'F1') use (&$buf, $pdfEscape) {
    $buf .= "BT /" . $font . " " . (string)$size . " Tf 0 0 0 rg " . sprintf('%.2f %.2f Td ', $x, $yy) . "(" . $pdfEscape($txt) . ") Tj ET\n";
  };
  $textRightInCell = function(float $xLeft, float $yy, float $cellW, string $txt, float $size = 10.0, string $font = 'F1') use ($estWidth, $textAbs) {
    $w = $estWidth($txt, $size);
    $x = $xLeft + $cellW - 4.0 - $w; // 4pt Innenabstand rechts
    if ($x < $xLeft + 2.0) { $x = $xLeft + 2.0; }
    $textAbs($x, $yy, $txt, $size, $font);
  };

  // (entfernt) Unbenutzte Helper wurden entfernt, um Fehlerquellen zu minimieren
  // Start erste Seite
  $pages = [];
  $buf = '';
  $y = $H - $margin;
  // Titel
  $textAbs($margin, $y, $title, 16, 'F2');
  $y -= 18.0;
  // Tabellenkopf-Hintergrund (optisch zentriert, leicht nach unten versetzt)
  $buf .= sprintf("0.95 g %.2f %.2f %.2f %.2f re f\n", $margin, $y - 9.0, $contentW, 18.0);

  // Spalten-Start-X
  $xArtikel = $margin;                     $wArtikel = $colArtikel;
  $xAnz     = $margin + $colArtikel;       $wAnz     = $colAnz;
  $xPreis   = $xAnz + $colAnz;             $wPreis   = $colPreis;
  $xSum     = $xPreis + $colPreis;         $wSum     = $colSum;

  // Tabellenkopf-Text (Artikel links, Zahlen rechtsbündig)
  $textAbs($xArtikel + 4, $y, 'Artikel', 10, 'F2');
  $textRightInCell($xAnz,   $y, $wAnz,   'Anzahl', 10, 'F2');
  $textRightInCell($xPreis, $y, $wPreis, 'Preis', 10, 'F2');
  $textRightInCell($xSum,   $y, $wSum,   'Gesamt', 10, 'F2');
  $y -= 22.0;

  // Zeilen
  $fontSize = 10.0;
  $sepOffset = $fontSize * 0.6; // Abstand der Trennlinie unterhalb der vorigen Textzeile (ca. 60% der Schriftgr f6 dfe)
  $avgCharW = 0.5 * $fontSize; // grobe Schätzung
  $maxCharsArtikel = (int)floor(($colArtikel - 8.0) / $avgCharW);
  $total = 0.0;
  $rowOnPage = 0; // Zeilenzähler pro Seite für korrekte Linienposition
  foreach ($rows as $r) {
    $art = (string)$r['artikel'];
    $anz = (int)$r['anzahl'];
    $pr  = (float)$r['preis'];
    $sum = $anz * $pr; $total += $sum;
    $artShort = function_exists('mb_substr') ? mb_substr($art, 0, $maxCharsArtikel) : substr($art, 0, $maxCharsArtikel);

    // Seitenumbruch
    if ($y < ($margin + 40)) {
      $pages[] = $buf; $buf = '';
      $y = $H - $margin;
      // Kopf neu
      $textAbs($margin, $y, $title, 16, 'F2');
      $y -= 18.0;
      $buf .= sprintf("0.95 g %.2f %.2f %.2f %.2f re f\n", $margin, $y - 9.0, $contentW, 18.0);
      // Kopf auf Folgeseiten
      $textAbs($xArtikel + 4, $y, 'Artikel', 10, 'F2');
      $textRightInCell($xAnz,   $y, $wAnz,   'Anzahl', 10, 'F2');
      $textRightInCell($xPreis, $y, $wPreis, 'Preis', 10, 'F2');
      $textRightInCell($xSum,   $y, $wSum,   'Gesamt', 10, 'F2');
      $y -= 22.0;
      $rowOnPage = 0; // Neustart auf neuer Seite
    }

    // Trennlinie zwischen vorheriger und aktueller Zeile (vor dem Text zeichnen -> Linie liegt hinter Text)
    if ($rowOnPage > 0) {
      $lineY = $y + $lineH - $sepOffset; // exakte Position relativ zur vorigen Zeile
      $buf .= sprintf("0.70 g %.2f %.2f m %.2f %.2f l 0.25 w S\n", $margin, $lineY, $margin + $contentW, $lineY);
    }

    // Zeile
    $textAbs($xArtikel + 4, $y, $artShort, 10);
    $textRightInCell($xAnz,   $y, $wAnz,   (string)$anz, 10);
    $textRightInCell($xPreis, $y, $wPreis, number_format($pr, 2, ',', '.') . ' €', 10);
    $textRightInCell($xSum,   $y, $wSum,   number_format($sum, 2, ',', '.') . ' €', 10);
    $y -= $lineH;
    $rowOnPage++;
  }

  // Gesamtsumme
  if ($y < ($margin + 30)) { $pages[] = $buf; $buf = ''; $y = $H - $margin; $textAbs($margin, $y, $title, 16, 'F2'); $y -= 22.0; }
  $buf .= sprintf("0.90 g %.2f %.2f %.2f %.2f re f\n", $margin, $y - 9.0, $contentW, 18.0);
  $textAbs($xArtikel + 4, $y, 'Gesamtsumme:', 10, 'F2');
  $textRightInCell($xSum, $y, $wSum, number_format($total, 2, ',', '.') . ' €', 10);
  $pages[] = $buf; $buf = '';

  // PDF-Objekte bauen
  $objs = [];
  $addObj = function(string $s) use (&$objs): int { $objs[] = $s; return count($objs); };

  // 1) Fonts (Helvetica normal + bold, WinAnsi)
  $fontId = $addObj("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>");
  $fontBoldId = $addObj("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>");

  // 2) Content Streams + Page Objs
  $pageIds = [];
  $contentIds = [];
  foreach ($pages as $content) {
    $stream = $content;
    $contentIds[] = $addObj("<< /Length " . strlen($stream) . " >>\nstream\n" . $stream . "endstream");
  }
  foreach ($contentIds as $cid) {
    $pageIds[] = $addObj("<< /Type /Page /Parent 0 0 R /MediaBox [0 0 " . sprintf('%.2f %.2f', $W, $H) . "] /Contents $cid 0 R /Resources << /Font << /F1 $fontId 0 R /F2 $fontBoldId 0 R >> >> >>");
  }

  // 3) Pages-Node mit Kids (Page-Objekte einsetzen)
  $kids = implode(' ', array_map(fn($pid) => $pid . ' 0 R', $pageIds));
  $pagesId = $addObj("<< /Type /Pages /Kids [ $kids ] /Count " . count($pageIds) . " >>");

  // 4) Page-Parent Referenzen fixen (ersetzen 0 0 R -> tatsächliche Pages-ID)
  foreach ($pageIds as $i => $pid) {
    $objs[$pid-1] = str_replace('/Parent 0 0 R', '/Parent ' . $pagesId . ' 0 R', $objs[$pid-1]);
  }

  // 5) Catalog
  $catalogId = $addObj("<< /Type /Catalog /Pages $pagesId 0 R >>");

  // 6) xref und Output
  $out = "%PDF-1.4\n";
  $offsets = [0];
  $byteCount = strlen($out);
  foreach ($objs as $i => $obj) {
    $offsets[] = $byteCount;
    $out .= ($i+1) . " 0 obj\n" . $obj . "\nendobj\n";
    $byteCount = strlen($out);
  }
  $xrefPos = $byteCount;
  $out .= "xref\n0 " . (count($objs)+1) . "\n";
  $out .= sprintf("%010d %05d f\n", 0, 65535);
  for ($i=1;$i<=count($objs);$i++) {
    $out .= sprintf("%010d %05d n\n", $offsets[$i], 0);
  }
  $out .= "trailer\n<< /Size " . (count($objs)+1) . " /Root $catalogId 0 R >>\nstartxref\n$xrefPos\n%%EOF";

  echo $out;
  exit;
}

// ——— POST: Items speichern ———
$notice = '';
if ($_SERVER['REQUEST_METHOD'] === 'POST') {
    $action = $_POST['action'] ?? '';
    if ($action === 'save_items') {
        $artikel = $_POST['artikel'] ?? [];
        $anzahl  = $_POST['anzahl'] ?? [];
        $preis   = $_POST['preis'] ?? [];

        if (!is_array($artikel)) { $artikel = []; }
        if (!is_array($anzahl))  { $anzahl  = []; }
        if (!is_array($preis))   { $preis   = []; }
        
        // IDs nur aus Feldern, die wirklich gespeichert werden (Abzug wird NICHT gespeichert)
        $ids = array_unique(array_merge(array_keys($artikel), array_keys($anzahl), array_keys($preis)));
        // Abzug grundsätzlich auf 0 zurücksetzen
        $sel    = $pdo->prepare("SELECT artikel, anzahl, preis FROM $tableSql WHERE id = ?");
        $update = $pdo->prepare("UPDATE $tableSql SET artikel = ?, anzahl = ?, preis = ?, abzug = 0 WHERE id = ?");

        $pdo->beginTransaction();
        try {
            $changedCount = 0;
            foreach ($ids as $rawId) {
                if (!is_numeric($rawId)) { continue; }
                $id = (int)$rawId;

                // Alte Werte laden
                $sel->execute([$id]);
                $old = $sel->fetch() ?: ['artikel'=>'', 'anzahl'=>0, 'preis'=>0.0];
                $oldArt = (string)$old['artikel'];
                $oldAnz = (int)$old['anzahl'];
                $oldPr  = (float)$old['preis'];

                // Neue Werte aus Request
                $art = isset($artikel[$rawId]) ? trim((string)$artikel[$rawId]) : '';
                if ($art === '') { $art = '(ohne Name)'; }

                $anz = isset($anzahl[$rawId]) ? (int)$anzahl[$rawId] : 0;
                if ($anz < 0) { $anz = 0; }

                $prStr = isset($preis[$rawId]) ? (string)$preis[$rawId] : '0';
                $prStr = str_replace([' ', ','], ['', '.'], $prStr);
                $pr    = (float)$prStr;
                if ($pr < 0) { $pr = 0.0; }

                // Prüfen, ob sich etwas geändert hat
                $difs = [];
                if ($oldArt !== $art) { $difs[] = 'Artikel: ' . $oldArt . ' -> ' . $art; }
                if ($oldAnz !== $anz) { $difs[] = 'Anzahl: ' . $oldAnz . ' -> ' . $anz; }
                if (abs($oldPr - $pr) > 0.00001) { $difs[] = 'Preis: ' . number_format($oldPr,2,',','.') . ' -> ' . number_format($pr,2,',','.'); }

                // Abzug wird nicht gespeichert -> in DB stets 0
                $update->execute([$art, $anz, $pr, $id]);

                if (!empty($difs)) {
                    $changedCount++;
                    $details = 'Update #' . $id . ' – ' . $art . ' | ' . implode('; ', $difs);
                    try { add_log($pdo, $filialKey, $jahr, $monat, 'update', $details, $table); } catch (Throwable $e) {}
                }
            }
            $pdo->commit();
            $notice = 'Daten wurden gespeichert.';
            if ($changedCount === 0) {
                try { add_log($pdo, $filialKey, $jahr, $monat, 'save', 'Speichern ohne Änderungen', $table); } catch (Throwable $e) {}
            } else {
                try { add_log($pdo, $filialKey, $jahr, $monat, 'save', 'Speichern: ' . $changedCount . ' Einträge geändert', $table); } catch (Throwable $e) {}
            }
        } catch (Throwable $e) {
            $pdo->rollBack();
            $notice = 'Fehler beim Speichern: ' . h($e->getMessage());
        }
    } elseif ($action === 'delete_item') {
        $id = isset($_POST['id']) && is_numeric($_POST['id']) ? (int)$_POST['id'] : 0;
        $ok = false;
        if ($id > 0) {
            // Produktname vor dem Löschen ermitteln
            $sel = $pdo->prepare("SELECT artikel FROM $tableSql WHERE id = ?");
            $sel->execute([$id]);
            $row = $sel->fetch();
            $artName = $row ? (string)$row['artikel'] : '';

            $stmt = $pdo->prepare("DELETE FROM $tableSql WHERE id = ?");
            $ok = $stmt->execute([$id]);
            if ($ok) {
              $details = 'Löschen #' . $id . ($artName !== '' ? ' – ' . $artName : '');
              try { add_log($pdo, $filialKey, $jahr, $monat, 'delete', $details, $table); } catch (Throwable $e) {}
            }
        }
        header('Content-Type: application/json; charset=utf-8');
        echo json_encode(['ok' => (bool)$ok]);
        exit;
    } elseif ($action === 'reorder_items') {
        // Reihenfolge speichern: erwartet order als kommaseparierte Liste oder JSON-Array von IDs
        header('Content-Type: application/json; charset=utf-8');
        $orderRaw = $_POST['order'] ?? '';
        $ids = [];
        if (is_string($orderRaw)) {
          $tryJson = json_decode($orderRaw, true);
          if (is_array($tryJson)) { $ids = $tryJson; }
          else { $ids = array_filter(array_map('intval', preg_split('/\s*,\s*/', $orderRaw) ?: [])); }
        } elseif (is_array($orderRaw)) {
          $ids = array_map('intval', $orderRaw);
        }
        if (!empty($ids)) {
          $pdo->beginTransaction();
          try {
            $pos = 0;
            $upd = $pdo->prepare("UPDATE $tableSql SET sort_order = ? WHERE id = ?");
            foreach ($ids as $id) {
              if ($id > 0) { $pos++; $upd->execute([$pos, $id]); }
            }
            $pdo->commit();
            try { add_log($pdo, $filialKey, $jahr, $monat, 'reorder', 'Reihenfolge aktualisiert: ' . count($ids) . ' Einträge', $table); } catch (Throwable $e) {}
            echo json_encode(['ok'=>true]);
          } catch (Throwable $e) {
            $pdo->rollBack();
            echo json_encode(['ok'=>false,'error'=>$e->getMessage()]);
          }
        } else {
          echo json_encode(['ok'=>false,'error'=>'no-order']);
        }
        exit;
    } elseif ($action === 'add_item') {
        $art = trim((string)($_POST['artikel'] ?? 'Neues Produkt'));
        if ($art === '') { $art = 'Neues Produkt'; }
        $anz = (int)($_POST['anzahl'] ?? 0); if ($anz < 0) { $anz = 0; }
        $prStr = (string)($_POST['preis'] ?? '0');
        $prStr = str_replace([' ', ','], ['', '.'], $prStr);
        $pr = (float)$prStr; if ($pr < 0) { $pr = 0.0; }
        // Abzug wird nicht gespeichert -> immer 0
        $maxStmt = $pdo->query("SELECT COALESCE(MAX(sort_order),0) FROM $tableSql");
        $nextSort = (int)$maxStmt->fetchColumn() + 1;
        $ins = $pdo->prepare("INSERT INTO $tableSql(artikel, anzahl, preis, abzug, sort_order) VALUES(?,?,?,?,?)");
        $ok = $ins->execute([$art, $anz, $pr, 0, $nextSort]);
        $id = $ok ? (int)$pdo->lastInsertId() : 0;
        if ($ok) { try { add_log($pdo, $filialKey, $jahr, $monat, 'add', 'Neuer Eintrag: #' . $id . ' – ' . $art . ' (Anz: ' . $anz . ', Preis: ' . $pr . ')', $table); } catch (Throwable $e) {} }
        header('Content-Type: application/json; charset=utf-8');
        echo json_encode(['ok' => (bool)$ok, 'id' => $id]);
        exit;
    } elseif ($action === 'import_from') {
        // Inhalte aus anderer Filiale/Monat/Jahr in die aktuelle Tabelle kopieren (append)
        $srcFilialRaw = $_POST['source_filial'] ?? $filialKey;
        if (is_numeric($srcFilialRaw)) {
          $mapNum = ['1' => 'erkner', '2' => 'gosen', '3' => 'ruedersdorf'];
          $srcFil = $mapNum[(string)$srcFilialRaw] ?? 'erkner';
        } else {
          $srcFil = strtolower((string)$srcFilialRaw);
          if (!array_key_exists($srcFil, $branches)) { $srcFil = 'erkner'; }
        }
        $srcMon = isset($_POST['source_monat']) ? max(1, min(12, (int)$_POST['source_monat'])) : $monat;
        $srcJahr= isset($_POST['source_jahr']) ? (int)$_POST['source_jahr'] : $jahr;

        $srcTable  = sprintf('items_%s_%04d_%02d', $srcFil, $srcJahr, $srcMon);
        $srcTableSql = '"' . $srcTable . '"';
        // Sicherstellen, dass Quelle existiert (sonst leere Tabelle anlegen, damit SELECT nicht fehlschlägt)
        $pdo->exec("CREATE TABLE IF NOT EXISTS $srcTableSql (
          id INTEGER PRIMARY KEY AUTOINCREMENT,
          artikel TEXT NOT NULL,
          anzahl INTEGER NOT NULL CHECK(anzahl >= 0),
          preis REAL NOT NULL CHECK(preis >= 0),
          abzug INTEGER NOT NULL DEFAULT 0 CHECK(abzug >= 0)
        )");

        $rows = $pdo->query("SELECT artikel, anzahl, preis FROM $srcTableSql ORDER BY COALESCE(sort_order, id) ASC, id ASC")->fetchAll();
        $ins  = $pdo->prepare("INSERT INTO $tableSql(artikel, anzahl, preis, abzug, sort_order) VALUES(?,?,?,?,?)");
        $pdo->beginTransaction();
        try {
          // Vorhandene Einträge der aktuellen Tabelle löschen
          $delBeforeStmt = $pdo->query("SELECT COUNT(*) FROM $tableSql");
          $deletedBefore = (int)$delBeforeStmt->fetchColumn();
          $pdo->exec("DELETE FROM $tableSql");

          $importDetails = [];
          $ord = 0;
          foreach ($rows as $r) {
            $art = (string)$r['artikel'];
            $anz = max(0, (int)$r['anzahl']);
            $pr  = max(0.0, (float)$r['preis']);
            $ord++;
            $ins->execute([$art, $anz, $pr, 0, $ord]);
            // Item-Log vorbereiten (erst nach Commit schreiben)
            $importDetails[] = 'Import: ' . $art . ' (Anz: ' . $anz . ', Preis: ' . number_format($pr,2,',','.') . ')';
          }
          $pdo->commit();
          $branchLabel = $branches[$srcFil] ?? ucfirst($srcFil);
          $monthNames = [1=>'Januar',2=>'Februar',3=>'März',4=>'April',5=>'Mai',6=>'Juni',7=>'Juli',8=>'August',9=>'September',10=>'Oktober',11=>'November',12=>'Dezember'];
          $notice = count($rows) . ' Einträge wurden aus ' . $branchLabel . ' / ' . ($monthNames[$srcMon] ?? (string)$srcMon) . ' ' . $srcJahr . ' übertragen – zuvor ' . $deletedBefore . ' Einträge gelöscht.';
          try {
            // Zusammenfassung
            add_log($pdo, $filialKey, $jahr, $monat, 'import_from', 'Import aus ' . $srcFil . ' ' . sprintf('%04d-%02d',$srcJahr,$srcMon) . ': ' . count($rows) . ' Zeilen (vorher ' . $deletedBefore . ' gelöscht)', $table);
            // Einzel-Items
            foreach ($importDetails as $d) {
              add_log($pdo, $filialKey, $jahr, $monat, 'import_item', $d, $table);
            }
          } catch (Throwable $e) {}
        } catch (Throwable $e) {
          $pdo->rollBack();
          $notice = 'Import fehlgeschlagen: ' . h($e->getMessage());
        }
        // Kein exit -> Seite mit aktualisierten Daten rendern
    } elseif ($action === 'excel_import') {
        // Excel/CSV Import in aktuelle Tabelle
        $count = 0;
        if (!isset($_FILES['excel_file']) || !is_uploaded_file($_FILES['excel_file']['tmp_name'])) {
            $notice = 'Keine Datei ausgewählt.';
        } else {
            $tmp = $_FILES['excel_file']['tmp_name'];
            $name = $_FILES['excel_file']['name'] ?? 'upload';
            $ext  = strtolower(pathinfo($name, PATHINFO_EXTENSION));

            $rows = [];
            $content = file_get_contents($tmp);
            if ($content === false) { $content = ''; }

            // Erkennen SpreadsheetML (.xls aus unserem Export) anhand XML-Header
            if ($ext === 'xls' || str_starts_with(ltrim($content), '<?xml')) {
                libxml_use_internal_errors(true);
                $xml = simplexml_load_string($content);
                if ($xml !== false) {
                    // Suche alle Row-Knoten nach dem ersten (Header)
                    $ns = $xml->getDocNamespaces(true);
                    $ss = $ns['ss'] ?? null; // namespace prefix
                    // Fallback ohne Namespaces
                    $rowsXml = $xml->xpath('//Worksheet/Table/Row');
                    if ($rowsXml === false || count($rowsXml) === 0) {
                        $rowsXml = $xml->xpath('//*[local-name()="Worksheet"]/*[local-name()="Table"]/*[local-name()="Row"]');
                    }
                    $i = 0;
                    foreach ($rowsXml as $rowNode) {
                        $i++;
                        if ($i === 1) { continue; } // Kopfzeile überspringen
                        $cells = $rowNode->xpath('./Cell/Data');
                        if ($cells === false || count($cells) < 4) { continue; }
                        $artikel = (string)$cells[0];
                        $anz     = (int)((string)$cells[1]);
                        $preisS  = (string)$cells[2];
                        $preisS  = str_replace([' ', ','], ['', '.'], $preisS);
                        $preis   = (float)$preisS;
                        if ($artikel !== '') {
                            $rows[] = [$artikel, max(0,$anz), max(0.0,$preis)];
                        }
                    }
                }
                libxml_clear_errors();
            }
            // CSV (Semikolon) – Kopfzeile erwartet
            if (empty($rows)) {
                $bom = "\xEF\xBB\xBF";
                if (str_starts_with($content, $bom)) { $content = substr($content, 3); }
                $lines = preg_split('/\r\n|\n|\r/', $content);
                $lineNo = 0;
                foreach ($lines as $line) {
                    if ($line === '') continue;
                    $lineNo++;
                    if ($lineNo === 1) continue; // Header
                    $parts = str_getcsv($line, ';');
                    if (count($parts) < 3) continue;
                    $artikel = trim((string)$parts[0]);
                    $anz     = (int)($parts[1]);
                    $preisS  = str_replace([' ', ','], ['', '.'], (string)$parts[2]);
                    $preis   = (float)$preisS;
                    if ($artikel !== '') {
                        $rows[] = [$artikel, max(0,$anz), max(0.0,$preis)];
                    }
                }
            }

            if (!empty($rows)) {
                $startOrder = (int)$pdo->query("SELECT COALESCE(MAX(sort_order),0) FROM $tableSql")->fetchColumn();
                $ins = $pdo->prepare("INSERT INTO $tableSql(artikel, anzahl, preis, abzug, sort_order) VALUES(?,?,?,?,?)");
                $pdo->beginTransaction();
                try {
                    $ord = $startOrder;
                    foreach ($rows as [$art,$anz,$pr]) {
                        $ord++;
                        $ins->execute([$art,$anz,$pr,0,$ord]);
                        $count++;
                    }
                    $pdo->commit();
                    $notice = $count . ' Zeilen importiert.';
                    try { add_log($pdo, $filialKey, $jahr, $monat, 'excel_import', 'Datei: ' . ($name ?? 'upload') . ' – ' . $count . ' Zeilen', $table); } catch (Throwable $e) {}
                } catch (Throwable $e) {
                    $pdo->rollBack();
                    $notice = 'Import-Fehler: ' . h($e->getMessage());
                }
            } else {
                $notice = 'Keine importierbaren Daten gefunden.';
            }
        }
    }
}

// Daten laden (Abzug wird nicht geladen/verwendet) aus selektierter Tabelle
$items = $pdo->query("SELECT id, artikel, anzahl, preis, sort_order FROM $tableSql ORDER BY COALESCE(sort_order, id) ASC, id ASC")->fetchAll();

?><!doctype html>
<html lang="de">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Schwundliste</title>
  <link rel="icon" type="image/png" href="favicon.png">
  <script src="https://cdn.tailwindcss.com"></script>
  <style>
    /* Kleine UX-Verbesserungen */
    input[type=number]::-webkit-outer-spin-button,
    input[type=number]::-webkit-inner-spin-button { -webkit-appearance: none; margin: 0; }
    input[type=number] { -moz-appearance: textfield; }
    /* Während Drag keine Textselektion (verhindert Cursor-/Caret-Artefakte) */
    html.dnd-active, html.dnd-active * { user-select: none !important; }
    /* Während Drag keine Textselektion */
    html.dnd-active, html.dnd-active * { user-select: none !important; }
    /* Dragging-Styles: dezenter Schatten und Drop-Indikator */
    #itemsBody tr.dragging {
      background: #ffffff;
      box-shadow: 0 12px 24px rgba(0,0,0,0.12), 0 2px 6px rgba(0,0,0,0.06);
      /* Kein Scale, damit die Tabellenspalten nicht springen */
      border-radius: 10px;
      opacity: 0.98;
      position: relative;
      z-index: 20;
    }
    #itemsBody tr.dragging td { background: inherit; }
    #itemsBody tr.dragging td.handle { position: relative; z-index: 40; }
    /* Overlay-Drop-Linie nutzt absolute Position innerhalb des TBODY */
    #itemsBody { position: relative; }
    /* Inputs stabilisieren */
    #itemsBody input { box-sizing: border-box; }
    /* Inputs stabilisieren */
    #itemsBody input { box-sizing: border-box; }
    /* Drag-Handle: konsistente Cursor-Darstellung */
    #itemsBody td.handle { cursor: grab; }
    #itemsBody tr.dragging td.handle { cursor: grabbing; }
  </style>
</head>
<body class="bg-gray-50 text-gray-900">
  <div class="max-w-6xl mx-auto p-6">

    <?php
      $monthNames = [1=>'Januar',2=>'Februar',3=>'März',4=>'April',5=>'Mai',6=>'Juni',7=>'Juli',8=>'August',9=>'September',10=>'Oktober',11=>'November',12=>'Dezember'];
      $branchLabel = $branches[$filialKey] ?? ucfirst($filialKey);
      $subtitle = sprintf('Schwundliste für %s / %s %d', $branchLabel, $monthNames[$monat] ?? (string)$monat, $jahr);
    ?>
    <h1 class="text-2xl font-semibold mb-2 text-center"><?php echo h($subtitle); ?></h1>

    <!-- Auswahl: Filiale / Monat / Jahr -->
    <form method="get" id="filterForm" class="mb-6 flex flex-wrap items-end gap-3 justify-center">
      <div>
        <label class="block text-xs text-gray-600 mb-1">Filiale</label>
        <select name="filial" class="px-3 py-2 border rounded-full shadow-sm bg-white focus:outline-none focus:ring-2 focus:ring-blue-500"
                onchange="document.getElementById('filterForm').submit()">
          <?php foreach ($branches as $slug => $label): ?>
            <option value="<?php echo h($slug); ?>" <?php if ($filialKey === $slug) echo 'selected'; ?>><?php echo h($label); ?></option>
          <?php endforeach; ?>
        </select>
      </div>
      <div>
        <label class="block text-xs text-gray-600 mb-1">Monat</label>
        <select name="monat" class="px-3 py-2 border rounded-full shadow-sm bg-white focus:outline-none focus:ring-2 focus:ring-blue-500"
                onchange="document.getElementById('filterForm').submit()">
          <?php for ($m=1;$m<=12;$m++): ?>
            <option value="<?php echo $m; ?>" <?php if ($monat===$m) echo 'selected'; ?>><?php echo sprintf('%02d', $m); ?></option>
          <?php endfor; ?>
        </select>
      </div>
      <div>
        <label class="block text-xs text-gray-600 mb-1">Jahr</label>
        <input type="number" name="jahr" value="<?php echo $jahr; ?>" class="w-28 px-3 py-2 border rounded-full shadow-sm bg-white focus:outline-none focus:ring-2 focus:ring-blue-500"
               onchange="document.getElementById('filterForm').submit()">
      </div>
      <!-- Button entfällt, da Auto-Submit bei Änderung -->
    </form>

    <?php if ($notice): ?>
      <div class="mb-4 p-3 rounded-md bg-emerald-50 text-emerald-800 border border-emerald-200"><?php echo h($notice); ?></div>
    <?php endif; ?>


    <form method="post" enctype="multipart/form-data" class="bg-white shadow-sm rounded-lg border border-gray-200 overflow-hidden">
      <input type="hidden" name="action" value="save_items">
      <input type="hidden" name="filial" value="<?php echo h($filialKey); ?>">
      <input type="hidden" name="monat" value="<?php echo (int)$monat; ?>">
      <input type="hidden" name="jahr" value="<?php echo (int)$jahr; ?>">
      <div class="hidden items-center justify-end gap-3 px-4 py-3 bg-gray-50 border-b"></div>

      <div class="overflow-x-auto">
        <table class="min-w-full table-fixed">
          <colgroup>
            <col style="width: 2.5rem;"> <!-- Sort -->
            <col>
            <col style="width: 6rem;"> <!-- Anzahl -->
            <col style="width: 8rem;"> <!-- Preis -->
            <col style="width: 8rem;"> <!-- Gesamt € -->
            <col style="width: 14rem;"> <!-- Hinzufügen (Input + Button) -->
            <col style="width: 8rem;"> <!-- Aktionen -->
          </colgroup>
          <thead class="bg-gray-100">
            <tr>
              <th class="px-2 py-3 text-sm font-medium text-gray-400">⇅</th>
              <th class="text-left px-4 py-3 text-sm font-medium text-gray-600">Artikel</th>
              <th class="text-left px-4 py-3 text-sm font-medium text-gray-600">Anzahl</th>
              <th class="text-right px-4 py-3 text-sm font-medium text-gray-600">Preis</th>
              <th class="text-right px-4 py-3 text-sm font-medium text-gray-600">Gesamt €</th>
              <th class="text-right pl-4 pr-0 py-3 text-sm font-medium text-gray-600">Hinzufügen</th>
              <th class="text-right pl-0 pr-4 py-3 text-sm font-medium text-gray-600">Aktionen</th>
            </tr>
          </thead>
          <tbody id="itemsBody" class="divide-y divide-gray-100">
            <?php foreach ($items as $row):
              // Hinzufügen ist temporär (UI-only) -> serverseitig immer 0 gespeichert, Summe = (Anzahl + Hinzufügen) * Preis (Vorschau)
              $sum  = ((int)$row['anzahl']) * (float)$row['preis'];
            ?>
              <tr class="hover:bg-gray-50" data-row-id="<?php echo (int)$row['id']; ?>" draggable="true">
                <td class="handle px-2 py-3 text-center text-gray-400 select-none" title="Ziehen zum Sortieren">⋮⋮</td>
                <td class="px-4 py-3 text-sm">
                  <input name="artikel[<?php echo (int)$row['id']; ?>]" type="text" value="<?php echo h($row['artikel']); ?>" class="w-full px-2 py-1 border rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 focus:border-blue-500">
                </td>
                <td class="px-4 py-3 text-sm text-left">
                  <input name="anzahl[<?php echo (int)$row['id']; ?>]" class="anzahl w-20 text-left px-2 py-1 border rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 focus:border-blue-500" type="text" inputmode="numeric" pattern="[0-9]*" value="<?php echo (int)$row['anzahl']; ?>">
                </td>
                <td class="px-4 py-3 text-sm text-right">
                  <div class="flex justify-end">
                    <div class="relative w-28">
                      <input name="preis[<?php echo (int)$row['id']; ?>]" class="preis w-full text-right pr-7 px-2 py-1 border rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 focus:border-blue-500" type="text" value="<?php echo number_format((float)$row['preis'], 2, ',', ''); ?>">
                      <span class="absolute right-2 top-1/2 -translate-y-1/2 text-gray-500 pointer-events-none">€</span>
                    </div>
                  </div>
                </td>
                <td class="px-4 py-3 text-sm text-right">
                  <span class="gesamtEuro"><?php echo h(format_euro($sum)); ?></span>
              </td>
              <td class="pl-4 pr-0 py-3 text-sm text-left">
                <div class="flex items-center justify-end gap-2 whitespace-nowrap">
                  <input class="addqty w-20 text-left px-2 py-1 border rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 focus:border-blue-500" type="number" min="0" step="1" value="0">
                  <button type="button" class="btn-apply-addqty hidden px-3 py-1 text-xs border rounded-full text-gray-700 border-gray-300 hover:bg-gray-50" title="Hinzufügen">Hinzufügen</button>
                </div>
              </td>
                <td class="pl-0 pr-4 py-3 text-sm text-right">
                  <button type="button" class="btn-delete text-red-600 hover:text-red-700 hover:bg-red-50 px-3 py-1 rounded-full" data-id="<?php echo (int)$row['id']; ?>">Löschen</button>
                </td>
              </tr>
            <?php endforeach; ?>
          </tbody>
          <tfoot class="bg-gray-50">
            <tr>
              <th colspan="4" class="px-4 py-3 text-right text-sm font-semibold text-gray-700">Gesamtsumme:</th>
              <th class="px-4 py-3 text-right text-sm font-semibold text-gray-900"><span id="totalEuro">0,00 €</span></th>
              <th class="px-4 py-3 text-right text-sm font-semibold text-gray-900"></th>
              <th class="px-4 py-3 text-right text-sm font-semibold text-gray-900"></th>
            </tr>
          </tfoot>
        </table>
      </div>

      <div class="flex flex-col md:flex-row md:items-center md:justify-between gap-3 px-4 py-3 bg-gray-50 border-t">
        <div class="flex items-center gap-3 order-2 md:order-1">
          <div id="unsavedNotice" class="hidden text-xs p-2 rounded-md bg-yellow-50 text-yellow-800 border border-yellow-200">Änderungen sind noch nicht gespeichert.</div>
        </div>
        <div class="flex items-center gap-2 flex-wrap justify-end order-1 md:order-2">
          <a href="?filial=<?php echo h($filialKey); ?>&monat=<?php echo $monat; ?>&jahr=<?php echo $jahr; ?>&action=export_pdf" id="exportPdfBtn" class="px-4 py-2 bg-gray-100 hover:bg-gray-200 text-gray-900 rounded-full border border-gray-300 shadow-sm focus:outline-none focus:ring-2 focus:ring-gray-300">Als PDF (A4) exportieren</a>
          <button type="button" id="undoBtn" class="px-4 py-2 bg-gray-100 hover:bg-gray-200 text-gray-900 rounded-full border border-gray-300 shadow-sm focus:outline-none focus:ring-2 focus:ring-gray-300 disabled:opacity-50 disabled:cursor-not-allowed">Rückgängig</button>
          <button type="button" id="redoBtn" class="px-4 py-2 bg-gray-100 hover:bg-gray-200 text-gray-900 rounded-full border border-gray-300 shadow-sm focus:outline-none focus:ring-2 focus:ring-gray-300 disabled:opacity-50 disabled:cursor-not-allowed">Wiederholen</button>
          <button type="button" id="addItem" class="px-4 py-2 bg-gray-100 hover:bg-gray-200 text-gray-900 rounded-full border border-gray-300 shadow-sm focus:outline-none focus:ring-2 focus:ring-gray-300">Neues Produkt hinzufügen</button>
          <button type="submit" class="px-4 py-2 bg-blue-500 hover:bg-blue-600 text-white rounded-full shadow-sm focus:outline-none focus:ring-2 focus:ring-blue-400">Speichern</button>
          <!-- Import aus anderer Filiale/Monat/Jahr in aktuelle Tabelle -->
          <div class="basis-full h-0"></div>
          <div class="flex items-center flex-wrap gap-2 w-full md:w-auto">
            <label class="text-xs text-gray-600">Import aus:</label>
            <select name="source_filial" class="px-3 py-2 border rounded-full shadow-sm bg-white focus:outline-none focus:ring-2 focus:ring-blue-500">
              <?php foreach ($branches as $slug => $label): ?>
                <option value="<?php echo h($slug); ?>" <?php if ($slug === $filialKey) echo 'selected'; ?>><?php echo h($label); ?></option>
              <?php endforeach; ?>
            </select>
            <select name="source_monat" class="px-3 py-2 border rounded-full shadow-sm bg-white focus:outline-none focus:ring-2 focus:ring-blue-500">
              <?php for ($m=1;$m<=12;$m++): ?>
                <option value="<?php echo $m; ?>" <?php if ($m === $monat) echo 'selected'; ?>><?php echo sprintf('%02d', $m); ?></option>
              <?php endfor; ?>
            </select>
            <input type="number" name="source_jahr" value="<?php echo $jahr; ?>" class="w-28 px-3 py-2 border rounded-full shadow-sm bg-white focus:outline-none focus:ring-2 focus:ring-blue-500">
            <input type="file" name="excel_file" id="excelFile" accept=".xls,.csv" class="hidden">
            <button type="button" id="chooseFileBtn" class="hidden px-4 py-2 bg-gray-100 hover:bg-gray-200 text-gray-900 rounded-full border border-gray-300 shadow-sm focus:outline-none focus:ring-2 focus:ring-gray-300">Datei auswählen</button>
            <span id="excelFileName" class="hidden text-xs text-gray-500">Keine Datei gewählt</span>
            <button type="submit" name="action" value="excel_import" class="hidden px-4 py-2 bg-gray-100 hover:bg-gray-200 text-gray-900 rounded-full border border-gray-300 shadow-sm focus:outline-none focus:ring-2 focus:ring-gray-300">Excel-Import</button>
            <button type="submit" name="action" value="import_from" class="px-4 py-2 bg-emerald-500 hover:bg-emerald-600 text-white rounded-full shadow-sm focus:outline-none focus:ring-2 focus:ring-emerald-400">< diese Inhalte in die aktuelle Tabelle übertragen</button>
          </div>
        </div>
      </div>
    </form>
  </div>

  <script src="assets/app.js?v=<?php echo filemtime(__DIR__ . '/assets/app.js'); ?>"></script>
  <?php
    // Logs für aktuelle Auswahl laden
    try {
      $pdo->exec('CREATE TABLE IF NOT EXISTS logs (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        table_name TEXT NOT NULL,
        filial TEXT NOT NULL,
        jahr INTEGER NOT NULL,
        monat INTEGER NOT NULL,
        action TEXT NOT NULL,
        details TEXT,
        created_at TEXT NOT NULL DEFAULT (datetime("now"))
      )');
      $logStmt = $pdo->prepare('SELECT action, details, created_at FROM logs WHERE filial = ? AND jahr = ? AND monat = ? ORDER BY datetime(created_at) DESC LIMIT 100');
      $logStmt->execute([$filialKey, $jahr, $monat]);
      $logs = $logStmt->fetchAll();
    } catch (Throwable $e) { $logs = []; }
  ?>
  <div class="max-w-6xl mx-auto px-6 pb-10">
    <div class="mt-6 bg-white rounded-2xl border border-gray-200 shadow-sm">
      <div class="px-5 py-4 border-b border-gray-100">
        <h2 class="text-base font-semibold text-gray-900">Aktivitätsprotokoll</h2>
        <p class="text-xs text-gray-500">Änderungen für <?php echo h($branches[$filialKey] ?? ucfirst($filialKey)); ?> / <?php echo h(($MONTH_NAMES[$monat] ?? (string)$monat) . ' ' . $jahr); ?></p>
      </div>
      <ul class="divide-y divide-gray-100">
        <?php if (empty($logs)): ?>
          <li class="px-5 py-4 text-sm text-gray-500">Keine Einträge vorhanden.</li>
        <?php else: ?>
          <?php foreach ($logs as $log): ?>
            <?php if (($log['action'] ?? '') === 'save') continue; ?>
            <?php
              $ts = (string)($log['created_at'] ?? '');
              // Millisekunden entfernen, falls vorhanden
              $ts = preg_replace('/\.\d+$/', '', $ts);
            ?>
            <li class="px-5 py-4 flex items-start gap-3">
              <div class="mt-1 h-2 w-2 rounded-full bg-gray-300"></div>
              <div class="flex-1">
                <div class="text-sm text-gray-900">
                  <span class="font-medium capitalize"><?php echo h(str_replace('_',' ',$log['action'])); ?></span>
                  <span class="text-gray-500">— <?php echo h($log['details'] ?? ''); ?></span>
                </div>
                <div class="text-xs text-gray-500 mt-1"><?php echo h($ts); ?></div>
              </div>
            </li>
          <?php endforeach; ?>
        <?php endif; ?>
      </ul>
    </div>
  </div>
  <script>
    (function(){
      const btn = document.getElementById('chooseFileBtn');
      const inp = document.getElementById('excelFile');
      const nameEl = document.getElementById('excelFileName');
      if (btn && inp && nameEl) {
        btn.addEventListener('click', function(){ inp.click(); });
        inp.addEventListener('change', function(){
          const f = inp.files && inp.files.length ? inp.files[0].name : 'Keine Datei gewählt';
          nameEl.textContent = f;
        });
      }
    })();
  </script>
</body>
</html>
