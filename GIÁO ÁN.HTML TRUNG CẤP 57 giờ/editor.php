<?php
declare(strict_types=1);

session_set_cookie_params(['httponly' => true, 'samesite' => 'Strict']);
session_start();
header('X-Frame-Options: SAMEORIGIN');

// ===== Đăng nhập bằng mật khẩu (chuỗi băm lưu trong .editor_auth.php) =====
/** Chống dò mật khẩu theo IP: sai 5 lần khóa 5 phút. Trả về số giây còn bị khóa. */
function editorThrottle(?bool $success = null): int
{
    $file = sys_get_temp_dir() . '/editor_throttle_' . substr(hash('sha256', __DIR__), 0, 12) . '.json';
    $key = hash('sha256', (string)($_SERVER['REMOTE_ADDR'] ?? ''));
    $handle = fopen($file, 'c+b');
    if (!$handle) return 0;
    try {
        flock($handle, LOCK_EX);
        $data = json_decode((string)stream_get_contents($handle), true);
        $data = is_array($data) ? array_filter($data, static fn($r) => is_array($r) && ($r['at'] ?? 0) > time() - 3600) : [];
        $row = $data[$key] ?? ['fails' => 0, 'until' => 0, 'at' => time()];
        if ($success === true) unset($data[$key]);
        elseif ($success === false) {
            $row['fails']++;
            $row['at'] = time();
            if ($row['fails'] >= 5) $row = ['fails' => 0, 'until' => time() + 300, 'at' => time()];
            $data[$key] = $row;
        }
        ftruncate($handle, 0);
        rewind($handle);
        fwrite($handle, json_encode($data));
        return $success === null ? max(0, (int)$row['until'] - time()) : 0;
    } finally {
        flock($handle, LOCK_UN);
        fclose($handle);
    }
}

if (($_GET['action'] ?? '') === 'logout') {
    $_SESSION = [];
    session_destroy();
    header('Location: editor.php');
    exit;
}
if (empty($_SESSION['editor_auth'])) {
    $loginError = '';
    if ($_SERVER['REQUEST_METHOD'] === 'POST' && isset($_POST['login_password'])) {
        $wait = editorThrottle();
        $hash = is_file(__DIR__ . '/.editor_auth.php') ? (string)(include __DIR__ . '/.editor_auth.php') : '';
        if ($wait > 0) {
            $loginError = 'Nhập sai quá nhiều lần. Thử lại sau ' . ceil($wait / 60) . ' phút.';
        } elseif ($hash === '') {
            $loginError = 'Chưa cấu hình mật khẩu chỉnh sửa.';
        } elseif (password_verify((string)$_POST['login_password'], $hash)) {
            editorThrottle(true);
            session_regenerate_id(true);
            $_SESSION['editor_auth'] = true;
            header('Location: editor.php' . (isset($_GET['file']) ? '?file=' . rawurlencode((string)$_GET['file']) : ''));
            exit;
        } else {
            editorThrottle(false);
            sleep(1);
            $loginError = 'Mật khẩu không đúng.';
        }
    }
    // Yêu cầu tải/lưu khi chưa đăng nhập (ví dụ phiên hết hạn): trả lỗi JSON.
    if (isset($_GET['action']) || ($_SERVER['REQUEST_METHOD'] === 'POST' && !isset($_POST['login_password']))) {
        http_response_code(401);
        header('Content-Type: application/json; charset=utf-8');
        echo json_encode(['ok' => false, 'message' => 'Phiên đăng nhập đã hết. Hãy tải lại trang và nhập mật khẩu.'], JSON_UNESCAPED_UNICODE);
        exit;
    }
    ?>
<!doctype html>
<html lang="vi"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Đăng nhập chỉnh sửa bài giảng</title>
<style>
body{margin:0;min-height:100vh;display:grid;place-items:center;background:#f3f5f9;font:15px/1.5 "Segoe UI",Arial,sans-serif;color:#172033}
form{width:min(380px,92vw);background:#fff;border:1px solid #dce2ec;border-radius:14px;padding:26px 24px;box-shadow:0 12px 40px #0f172a14}
h1{margin:0 0 6px;font-size:1.2rem}p{margin:0 0 16px;color:#526075;font-size:.9rem}
label{display:block;font-weight:600;font-size:.9rem;margin-bottom:6px}
input{width:100%;box-sizing:border-box;height:42px;padding:0 12px;border:1px solid #cbd3df;border-radius:8px;font:inherit}
input:focus{outline:none;border-color:#155eef;box-shadow:0 0 0 3px #dce8ff}
button{width:100%;margin-top:14px;height:42px;border:0;border-radius:8px;background:#155eef;color:#fff;font:600 15px inherit;cursor:pointer}
.err{margin:12px 0 0;padding:9px 12px;border-radius:8px;background:#fef2f2;color:#b42318;font-size:.88rem}
a{display:block;margin-top:14px;text-align:center;color:#526075;font-size:.88rem}
</style></head><body>
<form method="post">
<h1>Chỉnh sửa bài giảng</h1>
<p>Nhập mật khẩu để sửa nội dung bài giảng Chuyển đổi số trong PCCC &amp; CNCH.</p>
<label for="pw">Mật khẩu</label>
<input id="pw" name="login_password" type="password" required autofocus autocomplete="current-password">
<?php if ($loginError !== ''): ?><p class="err" role="alert"><?= htmlspecialchars($loginError, ENT_QUOTES, 'UTF-8') ?></p><?php endif; ?>
<button type="submit">Đăng nhập</button>
<a href="index.html">← Về mục lục bài giảng</a>
</form>
</body></html>
<?php
    exit;
}

// Liệt kê file .html được phép sửa (index.html, chuong-N/bai-giang, chuong-N/thuc-hanh), dạng đường dẫn tương đối "thu_muc/file.html".
function listHtmlFiles(string $root): array
{
    $directory = new RecursiveDirectoryIterator($root, FilesystemIterator::SKIP_DOTS);
    $filter = new RecursiveCallbackFilterIterator($directory, static fn(SplFileInfo $item): bool => !str_starts_with($item->getFilename(), '.'));
    $files = [];
    foreach (new RecursiveIteratorIterator($filter) as $item) {
        if ($item->isFile() && strtolower($item->getExtension()) === 'html') {
            $rel = str_replace(DIRECTORY_SEPARATOR, '/', substr($item->getPathname(), strlen($root) + 1));
            // Chỉ cho sửa mục lục, bài giảng và phiếu thực hành; không bao giờ mở thư mục đáp án, đề thi, app cũ.
            if (preg_match('~^(index\.html|chuong-[1-5]/(bai-giang|thuc-hanh)/[^/]+\.html)$~', $rel)) {
                $files[] = $rel;
            }
        }
    }
    usort($files, static fn(string $a, string $b): int => strnatcasecmp(dirname($a), dirname($b)) ?: strnatcasecmp(basename($a), basename($b)));
    return $files;
}

$allowedFiles = listHtmlFiles(__DIR__);
if (!isset($_SESSION['editor_csrf'])) {
    $_SESSION['editor_csrf'] = bin2hex(random_bytes(32));
}
$csrf = $_SESSION['editor_csrf'];

function chooseFile(mixed $name, array $allowed): string
{
    if (!is_string($name) || !in_array($name, $allowed, true)) {
        http_response_code(400);
        throw new RuntimeException('Tên file không hợp lệ.');
    }
    return __DIR__ . DIRECTORY_SEPARATOR . str_replace('/', DIRECTORY_SEPARATOR, $name);
}

function sendJson(array $payload, int $status = 200): never
{
    http_response_code($status);
    header('Content-Type: application/json; charset=utf-8');
    echo json_encode($payload, JSON_UNESCAPED_UNICODE | JSON_INVALID_UTF8_SUBSTITUTE);
    exit;
}

try {
    if ($_SERVER['REQUEST_METHOD'] === 'GET' && ($_GET['action'] ?? '') === 'load') {
        $file = $_GET['file'] ?? null;
        $path = chooseFile($file, $allowedFiles);
        if (!is_file($path) || !is_readable($path)) {
            sendJson(['ok' => false, 'message' => 'Không đọc được file HTML.'], 404);
        }
        $content = file_get_contents($path);
        if ($content === false) {
            sendJson(['ok' => false, 'message' => 'Đọc file thất bại.'], 500);
        }
        sendJson(['ok' => true, 'file' => $file, 'content' => $content]);
    }

    if ($_SERVER['REQUEST_METHOD'] === 'POST') {
        $file = $_POST['file'] ?? null;
        $content = $_POST['content'] ?? null;
        $token = $_POST['csrf'] ?? '';
        if (!is_string($token) || !hash_equals($csrf, $token)) {
            sendJson(['ok' => false, 'message' => 'Phiên chỉnh sửa không hợp lệ. Hãy tải lại trang.'], 403);
        }
        $path = chooseFile($file, $allowedFiles);
        // Bài giảng dạng slide chứa nhiều công thức MathML nên giới hạn 4 MB.
        if (!is_string($content) || strlen($content) > 4000000) {
            sendJson(['ok' => false, 'message' => 'Nội dung không hợp lệ hoặc vượt quá 4 MB.'], 400);
        }
        if (!preg_match('//u', $content) || stripos($content, '<!doctype html') === false || stripos($content, '</html>') === false) {
            sendJson(['ok' => false, 'message' => 'HTML cần có mã hóa UTF-8 và thẻ mở/đóng tài liệu HTML.'], 400);
        }
        $written = file_put_contents($path, $content, LOCK_EX);
        if ($written === false) {
            sendJson(['ok' => false, 'message' => 'Không lưu được file. Kiểm tra quyền ghi thư mục.'], 500);
        }
        sendJson(['ok' => true, 'message' => 'Đã lưu ' . $file . '.']);
    }
} catch (RuntimeException $error) {
    sendJson(['ok' => false, 'message' => $error->getMessage()], 400);
}

$initialFile = $allowedFiles[0] ?? '';
$initialContent = $initialFile !== '' ? file_get_contents(chooseFile($initialFile, $allowedFiles)) : '';
if ($initialContent === false) {
    $initialContent = '';
}
$fileGroups = [];
foreach ($allowedFiles as $name) {
    $directoryName = dirname($name);
    $fileGroups[$directoryName === '.' ? 'Thư mục gốc' : $directoryName][] = $name;
}
?>
<!doctype html>
<html lang="vi">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <title>Trình chỉnh sửa bài giảng Tin học trung cấp</title>
    <link rel="stylesheet" href="assets/Temml-Local.css">
    <script src="assets/temml.min.js"></script>
    <style>
        :root { color-scheme: light; font: 15px/1.5 "Segoe UI", Arial, sans-serif; color: #172033; background: #f3f5f9; }
        * { box-sizing: border-box; }
        body { margin: 0; }
        header { display: flex; align-items: center; justify-content: space-between; gap: 16px; padding: 14px 20px; background: #fff; border-bottom: 1px solid #dce2ec; }
        h1 { margin: 0; font-size: 1.15rem; }
        .controls { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }
        select, button { min-height: 38px; padding: 7px 12px; border: 1px solid #cbd3df; border-radius: 7px; background: white; color: inherit; font: inherit; }
        button { cursor: pointer; }
        button.primary { border-color: #155eef; background: #155eef; color: white; font-weight: 600; }
        button:disabled { opacity: .55; cursor: wait; }
        #status { min-width: 120px; color: #526075; }
        .layout { display: grid; grid-template-columns: minmax(0, 1fr) minmax(0, 1fr); gap: 14px; min-height: calc(100vh - 70px); padding: 14px; }
        .panel { display: flex; min-width: 0; flex-direction: column; overflow: hidden; border: 1px solid #dce2ec; border-radius: 9px; background: white; }
        .panel h2 { margin: 0; padding: 9px 12px; border-bottom: 1px solid #e2e7ef; font-size: .9rem; }
        .fields { display: grid; gap: 12px; overflow: auto; padding: 14px; }
        .fields[hidden] { display: none; }
        .field { display: grid; gap: 5px; }
        .field label, .formula-label { font-size: .85rem; font-weight: 600; color: #344054; }
        input, .text-box { width: 100%; border: 1px solid #cbd3df; border-radius: 6px; padding: 9px 10px; color: #172033; background: white; font: inherit; }
        .text-box { min-height: 58px; resize: vertical; }
        .source-box { min-height: 60vh; font: 13px/1.45 Consolas, monospace; white-space: pre; }
        .examples-edit { display: grid; gap: 10px; }
        .example-edit { display: grid; grid-template-columns: 1fr 1fr auto; gap: 10px; align-items: start; }
        .example-edit .remove-example { margin-top: 26px; min-height: 32px; padding: 4px 9px; color: #b42318; }
        .add-example { justify-self: start; }
        .math-tools { display: flex; flex-wrap: wrap; gap: 6px; }
        .math-tools button { min-height: 32px; padding: 4px 9px; font-size: .85rem; }
        .formula-edit { min-height: 76px; overflow-x: auto; padding: 14px; border: 1px solid #9db7eb; border-radius: 7px; background: #f8faff; outline: none; }
        .formula-edit:focus { box-shadow: 0 0 0 3px #dce8ff; }
        .formula-edit math { font-size: 1.35rem; }
        iframe { flex: 1; width: 100%; border: 0; background: white; }
        /* Xem trước bên trái, chỉnh sửa bên phải */
        .layout > .panel:last-child { order: -1; }
        .src-wrap { position: relative; overflow: hidden; border-radius: 6px; }
        .src-wrap .source-box { display: block; white-space: pre-wrap; overflow-wrap: anywhere; overflow-x: hidden; }
        .src-mirror { position: absolute; visibility: hidden; top: 0; left: -9999px; white-space: pre-wrap; overflow-wrap: anywhere; box-sizing: border-box; }
        .src-hl { position: absolute; left: 1px; right: 1px; pointer-events: none; background: #fde68a66; border-left: 4px solid #f59e0b; }
        .src-pos { font-weight: 600; color: #b54708; margin-left: 8px; }
        .hint { margin: 0; padding: 7px 12px; color: #667085; background: #fafbfc; font-size: .82rem; }
        .math-tools .latex-btn { border-color: #155eef; color: #155eef; font-weight: 600; }
        dialog.tex-dialog { width: min(760px, calc(100% - 24px)); padding: 0; border: 1px solid #cbd3df; border-radius: 12px; box-shadow: 0 24px 70px #0003; }
        dialog.tex-dialog::backdrop { background: #10182766; }
        .tex-dialog form { display: grid; gap: 10px; padding: 16px 18px; }
        .tex-dialog h3 { margin: 0; font-size: 1.05rem; }
        .tex-dialog .tabs { display: flex; gap: 6px; }
        .tex-dialog .tabs button.on { background: #155eef; border-color: #155eef; color: #fff; }
        .tex-dialog textarea { width: 100%; min-height: 110px; border: 1px solid #cbd3df; border-radius: 7px; padding: 9px 10px; font: 14px/1.5 Consolas, monospace; resize: vertical; }
        .tex-dialog label { display: flex; align-items: center; gap: 8px; font-size: .9rem; }
        .tex-dialog label input { width: auto; margin: 0; }
        .tex-preview { min-height: 64px; overflow-x: auto; padding: 12px; border: 1px dashed #9db7eb; border-radius: 7px; background: #f8faff; text-align: center; }
        .tex-preview math { font-size: 1.35rem; }
        .tex-error { min-height: 1.2em; margin: 0; color: #b42318; font-size: .85rem; }
        .tex-actions { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 8px; }
        .tex-actions div { display: flex; gap: 8px; }
        @media (max-width: 800px) { header { align-items: flex-start; flex-direction: column; } .layout { height: auto; grid-template-columns: 1fr; } .panel { min-height: 55vh; } .example-edit { grid-template-columns: 1fr; } .example-edit .remove-example { margin-top: 0; justify-self: start; } }
    </style>
</head>
<body>
<header>
    <h1>Chỉnh sửa nội dung và công thức HTML/MathML</h1>
    <div class="controls">
        <label for="file">File:</label>
        <select id="file">
            <?php foreach ($fileGroups as $group => $names): ?>
                <optgroup label="<?= htmlspecialchars($group, ENT_QUOTES, 'UTF-8') ?>">
                    <?php foreach ($names as $name): ?>
                        <option value="<?= htmlspecialchars($name, ENT_QUOTES, 'UTF-8') ?>" <?= $name === $initialFile ? 'selected' : '' ?>><?= htmlspecialchars(pathinfo($name, PATHINFO_FILENAME), ENT_QUOTES, 'UTF-8') ?></option>
                    <?php endforeach; ?>
                </optgroup>
            <?php endforeach; ?>
        </select>
        <button id="reload" type="button">Tải lại</button>
        <button id="save" class="primary" type="button">Lưu file</button>
        <span id="status" role="status" aria-live="polite">Sẵn sàng</span>
        <a href="?action=logout" style="color:#526075;font-size:.9rem">Đăng xuất</a>
    </div>
</header>
<main class="layout">
    <section class="panel">
        <h2 id="panel-title">Chỉnh sửa trực quan</h2>
        <div id="problem-fields" class="fields">
            <div class="field"><label for="title">Tiêu đề</label><input id="title" type="text"></div>
            <div class="field"><label for="statement">Đề bài</label><textarea class="text-box" id="statement"></textarea></div>
            <div class="field">
                <span class="formula-label">Công thức hiển thị</span>
                <div class="math-tools" aria-label="Công cụ công thức">
                    <button type="button" class="latex-btn" data-latex="formula" title="Viết lại toàn bộ công thức bằng LaTeX">Σ Sửa bằng LaTeX</button>
                    <button type="button" data-insert="sqrt" title="Chèn căn bậc hai">√ Căn</button>
                    <button type="button" data-insert="fraction" title="Chèn phân số">a⁄b Phân số</button>
                    <button type="button" data-insert="power" title="Chèn số mũ">x² Số mũ</button>
                    <button type="button" data-insert="abs" title="Chèn trị tuyệt đối">|x| Trị tuyệt đối</button>
                    <button type="button" data-insert="symbol" data-value="+">+</button>
                    <button type="button" data-insert="symbol" data-value="−">−</button>
                    <button type="button" data-insert="symbol" data-value="=">=</button>
                    <button type="button" data-insert="symbol" data-value="·">·</button>
                    <button type="button" data-insert="symbol" data-value="π">π</button>
                </div>
                <div id="formula" class="formula-edit" contenteditable="true" role="textbox" aria-label="Công thức có thể chỉnh sửa"></div>
                <p class="hint">Bấm vào công thức để sửa ký hiệu hoặc đặt con trỏ rồi chèn cấu trúc. Chọn x trong căn, a/b trong phân số, cơ số và số mũ tương ứng.</p>
            </div>
            <div class="field"><label for="inputs">Dữ liệu vào (mỗi dòng nhập một mô tả)</label><textarea class="text-box" id="inputs"></textarea></div>
            <div class="field"><label for="result">Kết quả (mỗi dòng nhập một mô tả)</label><textarea class="text-box" id="result"></textarea></div>
            <div id="examples" class="examples-edit"></div>
            <button id="add-example" class="add-example" type="button">+ Thêm ví dụ</button>
            <p class="hint">Lưu sẽ ghi đè file HTML đang chọn.</p>
        </div>
        <div id="generic-fields" class="fields" hidden>
            <p class="hint">Bấm trực tiếp vào khung xem trước bên trái để sửa chữ; ô mã HTML bên dưới sẽ tự cuộn tới và tô vàng đoạn mã tương ứng. Sửa trong ô mã thì khung xem trước cập nhật theo. Lưu sẽ ghi đè file HTML đang chọn.</p>
            <div class="field">
                <span class="formula-label">Công thức trong bản xem trước</span>
                <div class="math-tools" aria-label="Công cụ công thức cho bản xem trước">
                    <button type="button" class="latex-btn" data-latex="new" title="Chèn công thức mới tại vị trí con trỏ">Σ Chèn công thức</button>
                    <button type="button" class="latex-btn" data-latex="edit" title="Sửa công thức chứa con trỏ (hoặc nháy đúp vào công thức)">✎ Sửa công thức</button>
                    <button type="button" data-pinsert="sqrt" title="Chèn căn bậc hai">√ Căn</button>
                    <button type="button" data-pinsert="fraction" title="Chèn phân số">a⁄b Phân số</button>
                    <button type="button" data-pinsert="power" title="Chèn số mũ">x² Số mũ</button>
                    <button type="button" data-pinsert="sub" title="Chèn chỉ số dưới">x₁ Chỉ số</button>
                    <button type="button" data-pinsert="abs" title="Chèn trị tuyệt đối">|x|</button>
                    <button type="button" data-pinsert="symbol" data-value="⇒">⇒</button>
                    <button type="button" data-pinsert="symbol" data-value="⇔">⇔</button>
                    <button type="button" data-pinsert="symbol" data-value="≠">≠</button>
                    <button type="button" data-pinsert="symbol" data-value="⋮">⋮</button>
                    <button type="button" data-pinsert="symbol" data-value="−">−</button>
                    <button type="button" data-pinsert="symbol" data-value="·">·</button>
                </div>
                <p class="hint">Đặt con trỏ trong bản xem trước rồi bấm nút. Nháy đúp vào một công thức để sửa bằng LaTeX; công thức không có mã LaTeX sẽ mở ở chế độ MathML.</p>
            </div>
            <div class="field"><label for="source">Mã HTML nội dung<span id="src-pos" class="src-pos" aria-live="polite"></span></label>
                <div class="src-wrap"><textarea class="text-box source-box" id="source" spellcheck="false"></textarea><div id="src-hl" class="src-hl" hidden></div></div></div>
        </div>
    </section>
    <section class="panel">
        <h2>Xem trước</h2>
        <iframe id="preview" title="Xem trước HTML" sandbox="allow-same-origin"></iframe>
    </section>
</main>
<dialog id="tex-dialog" class="tex-dialog" aria-labelledby="tex-title">
    <form method="dialog">
        <h3 id="tex-title">Sửa công thức</h3>
        <div class="tabs" role="tablist">
            <button type="button" data-tab="latex" class="on">LaTeX</button>
            <button type="button" data-tab="mathml">Mã MathML</button>
        </div>
        <textarea id="tex-source" spellcheck="false" aria-label="Mã công thức"></textarea>
        <label><input type="checkbox" id="tex-display"> Hiển thị riêng một dòng (căn giữa)</label>
        <div id="tex-preview" class="tex-preview" aria-live="polite"></div>
        <p id="tex-error" class="tex-error"></p>
        <div class="tex-actions">
            <span class="hint" style="padding:0;background:none">Ví dụ: <code>\frac{a}{b}</code>, <code>x^{2}</code>, <code>\sqrt{x}</code>, <code>\begin{cases}x=1\\y=2\end{cases}</code></span>
            <div><button type="button" id="tex-cancel">Huỷ</button><button type="button" id="tex-apply" class="primary">Áp dụng</button></div>
        </div>
    </form>
</dialog>
<script>
(() => {
    const fileSelect = document.getElementById('file');
    const fields = {
        title: document.getElementById('title'),
        statement: document.getElementById('statement'),
        formula: document.getElementById('formula'),
        inputs: document.getElementById('inputs'),
        result: document.getElementById('result')
    };
    const examplesBox = document.getElementById('examples');
    const problemFields = document.getElementById('problem-fields');
    const genericFields = document.getElementById('generic-fields');
    const panelTitle = document.getElementById('panel-title');
    const source = document.getElementById('source');
    const preview = document.getElementById('preview');
    const status = document.getElementById('status');
    const saveButton = document.getElementById('save');
    const csrf = <?= json_encode($csrf) ?>;
    const initialFile = <?= json_encode($initialFile, JSON_UNESCAPED_UNICODE) ?>;
    let originalDocument = null;
    let mode = 'problem';
    let savedContent = '';
    let dirty = false;
    let previewTimer;

    function getParts(doc) {
        const sections = Array.from(doc.querySelectorAll('main section'));
        const sectionByTitle = title => sections.find(section => section.querySelector('h2')?.textContent.trim().toLocaleLowerCase('vi') === title);
        const inputSection = sectionByTitle('dữ liệu vào');
        const outputSection = sectionByTitle('kết quả');
        const legacyTable = doc.querySelector('main table');
        const ioTable = doc.querySelector('main table.io-table');
        return {
            title: doc.querySelector('main h1'),
            statement: doc.querySelector('main > p'),
            formula: doc.querySelector('main .formula'),
            inputTable: inputSection?.querySelector('table') || null,
            outputTable: outputSection?.querySelector('table') || null,
            ioTable,
            ioInput: ioTable?.querySelector('tbody tr td:first-child') || null,
            ioOutput: ioTable?.querySelector('tbody tr td:last-child') || null,
            legacyInput: !inputSection ? legacyTable?.querySelector('tbody tr td:first-child') || null : null,
            legacyResult: !outputSection ? legacyTable?.querySelector('tbody tr td:last-child') || null : null,
            examples: Array.from(doc.querySelectorAll('main .samples, main .examples .example')).map(readExampleBlock)
        };
    }
    function isProblemDocument(parts) {
        const hasIo = parts.ioInput && parts.ioOutput;
        const examplesOk = parts.examples.length && parts.examples.every(example => example.input && example.output);
        return Boolean(parts.title && parts.statement && examplesOk && (hasIo || ((parts.inputTable || parts.legacyInput) && (parts.outputTable || parts.legacyResult))));
    }
    function contentRoot(doc) {
        return doc.querySelector('body > main') || doc.body;
    }
    function readExampleBlock(block) {
        return {
            block,
            input: block.querySelector(':scope > div:first-child pre'),
            output: block.querySelector(':scope > div:last-child pre')
        };
    }
    function parseHtml(html) {
        return new DOMParser().parseFromString(html, 'text/html');
    }
    function setMode(next) {
        mode = next;
        problemFields.hidden = mode !== 'problem';
        genericFields.hidden = mode !== 'generic';
        panelTitle.textContent = mode === 'problem' ? 'Chỉnh sửa trực quan · Đề bài' : 'Chỉnh sửa trực quan · Sửa trực tiếp trên bản xem trước';
    }
    function loadFields(html) {
        originalDocument = parseHtml(html);
        const parts = getParts(originalDocument);
        savedContent = html;
        dirty = false;
        if (!isProblemDocument(parts)) {
            setMode('generic');
            source.value = contentRoot(originalDocument).innerHTML.trim();
            hlRange = null; drawHl(); srcPos.textContent = '';
            preview.srcdoc = withPreviewStyle(buildHtml());
            return;
        }
        setMode('problem');
        const hasIo = parts.ioInput && parts.ioOutput;
        fields.title.value = parts.title.textContent.trim();
        fields.statement.value = parts.statement.textContent.trim();
        fields.formula.innerHTML = parts.formula ? parts.formula.innerHTML : '';
        fields.inputs.value = hasIo ? readSpecCell(parts.ioInput) : (parts.inputTable ? readSpecTable(parts.inputTable) : parts.legacyInput.textContent.trim());
        fields.result.value = hasIo ? readSpecCell(parts.ioOutput) : (parts.outputTable ? readSpecTable(parts.outputTable) : parts.legacyResult.textContent.trim());
        examplesBox.replaceChildren();
        parts.examples.forEach(example => addExampleRow(example.input.textContent, example.output.textContent));
        updatePreview();
    }
    function buildHtml() {
        const doc = originalDocument.cloneNode(true);
        if (mode === 'generic') {
            contentRoot(doc).innerHTML = source.value;
            return '<!doctype html>\n' + doc.documentElement.outerHTML;
        }
        const parts = getParts(doc);
        parts.title.textContent = fields.title.value;
        parts.statement.textContent = fields.statement.value;
        if (parts.formula) {
            parts.formula.innerHTML = fields.formula.innerHTML;
        } else if (fields.formula.textContent.trim()) {
            const formula = doc.createElement('div');
            formula.className = 'formula';
            formula.innerHTML = fields.formula.innerHTML;
            (parts.ioTable || parts.inputTable || parts.legacyInput.closest('table')).before(formula);
        }
        if (parts.ioInput && parts.ioOutput) {
            writeSpecCell(parts.ioInput, fields.inputs.value);
            writeSpecCell(parts.ioOutput, fields.result.value);
        } else {
            if (parts.inputTable) writeSpecTable(parts.inputTable, fields.inputs.value);
            else parts.legacyInput.textContent = fields.inputs.value;
            if (parts.outputTable) writeSpecTable(parts.outputTable, fields.result.value);
            else parts.legacyResult.textContent = fields.result.value;
        }
        writeExamples(parts.examples, readExampleRows());
        return '<!doctype html>\n' + doc.documentElement.outerHTML;
    }
    function writeExamples(examples, values) {
        const template = examples[0].block;
        examples.slice(Math.max(values.length, 1)).forEach(example => example.block.remove());
        let anchor = null;
        values.forEach((value, index) => {
            let example = examples[index];
            if (!example) {
                const block = template.cloneNode(true);
                anchor.after(block);
                example = readExampleBlock(block);
            }
            example.input.textContent = value.input;
            example.output.textContent = value.output;
            anchor = example.block;
        });
    }
    function readExampleRows() {
        return Array.from(examplesBox.querySelectorAll('.example-edit')).map(row => ({
            input: row.querySelector('.example-in').value,
            output: row.querySelector('.example-out').value
        }));
    }
    function addExampleRow(input = '', output = '') {
        const row = document.createElement('div');
        row.className = 'example-edit';
        row.innerHTML = '<label class="field"><span class="formula-label">Ví dụ <span class="example-no"></span> · Luồng vào</span><textarea class="text-box example-in"></textarea></label>'
            + '<label class="field"><span class="formula-label">Luồng ra</span><textarea class="text-box example-out"></textarea></label>'
            + '<button type="button" class="remove-example" title="Xóa ví dụ này">✕</button>';
        row.querySelector('.example-in').value = input;
        row.querySelector('.example-out').value = output;
        examplesBox.append(row);
        renumberExamples();
        return row;
    }
    function renumberExamples() {
        const rows = Array.from(examplesBox.querySelectorAll('.example-edit'));
        rows.forEach((row, index) => {
            row.querySelector('.example-no').textContent = index + 1;
            row.querySelector('.remove-example').disabled = rows.length === 1;
        });
    }
    function readSpecTable(table) {
        const rows = Array.from(table.querySelectorAll('tbody tr'));
        return rows.map(row => {
            const cell = row.cells.length > 1 ? row.cells[1] : row.cells[0];
            return cell ? cell.textContent.trim().replace(/^Dòng\s+\d+(?:\s+đến\s+dòng\s+[^:]+)?:\s*/i, '') : '';
        }).join('\n');
    }
    function writeSpecTable(table, value) {
        const body = table.tBodies[0] || table.createTBody();
        while (body.rows.length) body.deleteRow(0);
        const lines = value.split(/\r?\n/).map(line => line.trim()).filter(Boolean);
        lines.forEach((line, index) => {
            const row = body.insertRow();
            const number = row.insertCell();
            const content = row.insertCell();
            number.outerHTML = `<th scope="row">${index + 1}</th>`;
            content.textContent = line;
        });
    }
    function readSpecCell(cell) {
        const entries = Array.from(cell.querySelectorAll('.io-line'));
        return entries.length ? entries.map(entry => entry.textContent.trim()).join('\n') : cell.textContent.trim();
    }
    function writeSpecCell(cell, value) {
        cell.replaceChildren();
        value.split(/\r?\n/).map(line => line.trim()).filter(Boolean).forEach(line => {
            const entry = cell.ownerDocument.createElement('div');
            entry.className = 'io-line';
            entry.textContent = line;
            cell.append(entry);
        });
    }
    function updatePreview() {
        if (!originalDocument || mode !== 'problem') return;
        preview.srcdoc = buildHtml();
    }
    // Bài giảng dạng slide chỉ hiện một slide nhờ JavaScript; khung xem trước không chạy script
    // nên chèn tạm CSS để hiện mọi slide. CSS này nằm trong <head> của bản xem trước, không được lưu vào file.
    const PREVIEW_STYLE = '<style id="editor-preview-style">html,body{height:auto!important;overflow:auto!important}body{display:block!important}'
        + '#st{overflow:visible!important}.sl[hidden]{display:block!important}.sl{animation:none!important;padding-bottom:26px;margin-bottom:26px;border-bottom:3px dashed #c7d2fe}'
        + 'nav,#bar{display:none!important}.cover{min-height:auto!important}math{cursor:pointer}math:hover{outline:2px dashed #93b4f5;outline-offset:3px}</style>';
    function withPreviewStyle(html) {
        return html.replace(/<\/head>/i, PREVIEW_STYLE + '</head>');
    }
    function syncPreview() {
        const doc = preview.contentDocument;
        if (!doc) return;
        source.value = contentRoot(doc).innerHTML.trim();
        markChanged();
    }
    // Ở chế độ chung, bản xem trước chính là vùng soạn thảo: bật designMode và đồng bộ nội dung sang ô mã HTML.
    preview.addEventListener('load', () => {
        const doc = preview.contentDocument;
        if (mode !== 'generic' || !doc) return;
        doc.designMode = 'on';
        doc.addEventListener('keydown', saveShortcut);
        doc.addEventListener('input', () => {
            dropAnnotation(previewSelection()?.math);
            syncPreview();
            locateInSource();
        });
        let locTimer;
        doc.addEventListener('selectionchange', () => { clearTimeout(locTimer); locTimer = setTimeout(locateInSource, 120); });
        doc.addEventListener('dblclick', event => {
            const math = event.target.closest?.('math');
            if (!math) return;
            event.preventDefault();
            openTex(math, html => { math.replaceWith(mathFromHtml(doc, html)); syncPreview(); });
        });
    });
    source.addEventListener('input', () => {
        const doc = preview.contentDocument;
        if (doc) contentRoot(doc).innerHTML = source.value;
        hlRange = null; drawHl(); srcPos.textContent = '';
        markChanged();
    });
    // Tìm đoạn mã HTML ứng với chỗ đang đặt con trỏ trong bản xem trước, cuộn ô mã tới đó và tô sáng.
    const srcHl = document.getElementById('src-hl'), srcPos = document.getElementById('src-pos');
    const EDPOS = ' data-edpos=""';
    let hlRange = null, charWidth = 0;
    function pathTo(root, el) {
        const path = [];
        while (el && el !== root) {
            if (!el.parentElement) return null;
            path.unshift(Array.prototype.indexOf.call(el.parentElement.children, el));
            el = el.parentElement;
        }
        return el === root ? path : null;
    }
    function locateInSource() {
        const doc = preview.contentDocument;
        if (mode !== 'generic' || !doc) return;
        const sel = doc.getSelection();
        if (!sel || !sel.rangeCount) return;
        const node = sel.anchorNode;
        let el = node && (node.nodeType === 1 ? node : node.parentElement);
        if (!el) return;
        el = el.closest('math') || el.closest('p,li,td,th,h1,h2,h3,h4,figcaption,.fm,.sol-h,.badge') || el;
        const root = contentRoot(doc);
        const path = pathTo(root, el);
        if (!path || !path.length) return;
        // Đánh dấu trên bản sao để không làm thay đổi bản xem trước
        const clone = root.cloneNode(true);
        let target = clone;
        for (const i of path) target = target.children[i];
        if (!target) return;
        target.setAttribute('data-edpos', '');
        const html = clone.innerHTML.trim();
        const mark = html.indexOf(EDPOS);
        if (mark < 0) return;
        const start = html.lastIndexOf('<', mark);
        showSourceRange(start, start + target.outerHTML.length - EDPOS.length);
    }
    function lineOf(text, pos) { return text.slice(0, pos).split('\n').length - 1; }
    // Ô mã tự xuống dòng nên vị trí hiển thị được đo bằng một bản sao ẩn có cùng kiểu chữ và bề rộng.
    let hlBox = null;
    function measureRange(a, b) {
        const cs = getComputedStyle(source);
        const mirror = document.createElement('div');
        mirror.className = 'src-mirror';
        ['fontFamily', 'fontSize', 'lineHeight', 'letterSpacing', 'paddingTop', 'paddingRight', 'paddingBottom', 'paddingLeft', 'borderTopWidth', 'borderRightWidth', 'borderBottomWidth', 'borderLeftWidth', 'tabSize']
            .forEach(k => { mirror.style[k] = cs[k]; });
        mirror.style.borderStyle = 'solid';
        mirror.style.width = source.offsetWidth - (source.offsetWidth - source.clientWidth - parseFloat(cs.borderLeftWidth) - parseFloat(cs.borderRightWidth)) + 'px';
        const mark = document.createElement('span');
        mark.textContent = source.value.slice(a, b) || ' ';
        mirror.append(source.value.slice(0, a), mark, source.value.slice(b));
        document.body.append(mirror);
        const base = mirror.getBoundingClientRect().top;
        const rects = mark.getClientRects();
        const box = rects.length
            ? { top: rects[0].top - base, bottom: rects[rects.length - 1].bottom - base }
            : { top: mark.offsetTop, bottom: mark.offsetTop + mark.offsetHeight };
        mirror.remove();
        return box;
    }
    function showSourceRange(a, b) {
        hlRange = [a, b];
        hlBox = measureRange(a, b);
        const text = source.value;
        const line = lineOf(text, a), endLine = lineOf(text, b);
        try { source.setSelectionRange(a, b); } catch (e) {}
        source.scrollTop = Math.max(0, hlBox.top - source.clientHeight / 3);
        srcPos.textContent = ' · đang sửa dòng ' + (line + 1) + (endLine > line ? '–' + (endLine + 1) : '');
        drawHl();
    }
    function drawHl() {
        if (!hlRange || !hlBox) { srcHl.hidden = true; return; }
        srcHl.style.top = (hlBox.top - source.scrollTop) + 'px';
        srcHl.style.height = (hlBox.bottom - hlBox.top) + 'px';
        srcHl.hidden = false;
    }
    source.addEventListener('scroll', drawHl);
    window.addEventListener('resize', () => { if (hlRange) { hlBox = measureRange(hlRange[0], hlRange[1]); drawHl(); } });
    function setStatus(message, isError = false) {
        status.textContent = message;
        status.style.color = isError ? '#b42318' : '#526075';
    }
    async function loadFile() {
        if (dirty && !window.confirm('Bạn có thay đổi chưa lưu. Bỏ thay đổi và tải file khác?')) {
            fileSelect.value = fileSelect.dataset.current || initialFile;
            return;
        }
        setStatus('Đang tải…');
        try {
            const response = await fetch(`?action=load&file=${encodeURIComponent(fileSelect.value)}`, { headers: { 'Accept': 'application/json' } });
            const data = await response.json();
            if (!response.ok || !data.ok) throw new Error(data.message || 'Không tải được file.');
            loadFields(data.content);
            fileSelect.dataset.current = data.file;
            setStatus('Đã tải ' + data.file);
        } catch (error) { setStatus(error.message, true); }
    }
    async function saveFile() {
        if (!fileSelect.value) return;
        saveButton.disabled = true;
        setStatus('Đang lưu…');
        try {
            const content = buildHtml();
            const body = new URLSearchParams({ file: fileSelect.value, content, csrf });
            const response = await fetch(location.href, { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded;charset=UTF-8', 'Accept': 'application/json' }, body });
            const data = await response.json();
            if (!response.ok || !data.ok) throw new Error(data.message || 'Không lưu được file.');
            savedContent = content;
            dirty = false;
            setStatus(data.message);
        } catch (error) { setStatus(error.message, true); }
        finally { saveButton.disabled = false; }
    }
    function markChanged() {
        dirty = true;
        setStatus('Có thay đổi chưa lưu');
        clearTimeout(previewTimer);
        previewTimer = setTimeout(updatePreview, 180);
    }
    Object.values(fields).forEach(field => field.addEventListener('input', markChanged));
    examplesBox.addEventListener('input', markChanged);
    examplesBox.addEventListener('click', event => {
        const button = event.target.closest('.remove-example');
        if (!button || examplesBox.children.length <= 1) return;
        button.closest('.example-edit').remove();
        renumberExamples();
        markChanged();
    });
    document.getElementById('add-example').addEventListener('click', () => {
        addExampleRow().querySelector('.example-in').focus();
        markChanged();
    });
    function makeMathNode(tag, value = '') {
        const node = document.createElementNS('http://www.w3.org/1998/Math/MathML', tag);
        if (value) node.textContent = value;
        return node;
    }
    document.querySelectorAll('[data-insert]').forEach(button => button.addEventListener('click', () => {
        fields.formula.focus();
        const kind = button.dataset.insert;
        let node;
        if (kind === 'sqrt') { node = makeMathNode('msqrt'); node.append(makeMathNode('mi', 'x')); }
        else if (kind === 'fraction') { node = makeMathNode('mfrac'); node.append(makeMathNode('mi', 'a'), makeMathNode('mi', 'b')); }
        else if (kind === 'power') { node = makeMathNode('msup'); node.append(makeMathNode('mi', 'x'), makeMathNode('mn', '2')); }
        else if (kind === 'abs') { node = makeMathNode('mrow'); node.append(makeMathNode('mo', '|'), makeMathNode('mi', 'x'), makeMathNode('mo', '|')); }
        else node = makeMathNode('mo', button.dataset.value || '+');
        const selection = window.getSelection();
        if (selection && selection.rangeCount && fields.formula.contains(selection.anchorNode)) {
            const range = selection.getRangeAt(0);
            range.deleteContents();
            range.insertNode(node);
            range.setStartAfter(node);
            range.collapse(true);
            selection.removeAllRanges();
            selection.addRange(range);
        } else {
            fields.formula.append(node);
        }
        markChanged();
    }));
    // ---------- Sửa công thức bằng LaTeX (Temml) hoặc mã MathML ----------
    const MATHNS = 'http://www.w3.org/1998/Math/MathML';
    const texDialog = document.getElementById('tex-dialog');
    const texSource = document.getElementById('tex-source');
    const texDisplay = document.getElementById('tex-display');
    const texPreview = document.getElementById('tex-preview');
    const texError = document.getElementById('tex-error');
    const hasTemml = typeof window.temml !== 'undefined';
    let texTab = 'latex';
    let texApply = null;
    let texTimer;

    // Công thức sinh bằng Temml giữ mã LaTeX gốc trong <annotation encoding="application/x-tex">.
    function latexOf(math) {
        const annotation = math?.querySelector('annotation[encoding="application/x-tex"]');
        return annotation ? annotation.textContent : null;
    }
    // Khi sửa trực tiếp phần MathML, mã LaTeX gốc không còn khớp nên bỏ đi để lần sau mở bằng MathML.
    function dropAnnotation(math) {
        math?.querySelectorAll('annotation').forEach(annotation => annotation.remove());
    }
    function mathFromHtml(doc, html) {
        const template = doc.createElement('template');
        template.innerHTML = html;
        return template.content.querySelector('math');
    }
    function setTexTab(tab) {
        texTab = tab;
        texDialog.querySelectorAll('[data-tab]').forEach(button => button.classList.toggle('on', button.dataset.tab === tab));
        texDisplay.disabled = tab !== 'latex';
    }
    function texHtml() {
        if (texTab === 'latex') {
            if (!hasTemml) throw new Error('Không tải được assets/temml.min.js nên chưa dùng được LaTeX; hãy sửa ở tab Mã MathML.');
            if (!texSource.value.trim()) throw new Error('Nhập công thức LaTeX.');
            return temml.renderToString(texSource.value, { displayMode: texDisplay.checked, annotate: true, throwOnError: true });
        }
        const html = texSource.value.trim();
        if (!/^<math[\s>]/i.test(html) || !/<\/math>$/i.test(html)) throw new Error('Mã MathML phải nằm trong một cặp thẻ <math>…</math>.');
        return html;
    }
    function refreshTexPreview() {
        texError.textContent = '';
        try { texPreview.innerHTML = texHtml(); }
        catch (error) { texPreview.textContent = ''; texError.textContent = error.message.replace(/^ParseError:\s*/, 'Lỗi LaTeX: '); }
    }
    function openTex(math, apply) {
        texApply = apply;
        const tex = math ? latexOf(math) : '';
        if ((math && tex === null) || !hasTemml) {
            setTexTab('mathml');
            texSource.value = math ? math.outerHTML : '<math><mi>x</mi></math>';
        } else {
            setTexTab('latex');
            texSource.value = tex;
        }
        texDisplay.checked = math ? math.getAttribute('display') === 'block' : false;
        document.getElementById('tex-title').textContent = math ? 'Sửa công thức' : 'Chèn công thức mới';
        refreshTexPreview();
        texDialog.showModal();
        texSource.focus();
    }
    function applyTex() {
        let html;
        try { html = texHtml(); }
        catch (error) { texError.textContent = error.message; return; }
        texDialog.close();
        if (texApply) texApply(html);
    }
    texDialog.querySelectorAll('[data-tab]').forEach(button => button.addEventListener('click', () => {
        const tab = button.dataset.tab;
        if (tab === texTab) return;
        if (tab === 'mathml') {
            try { texSource.value = texHtml(); } catch (error) { /* giữ nguyên nội dung đang gõ */ }
        } else {
            const tex = latexOf(mathFromHtml(document, texSource.value));
            if (tex === null) {
                if (!window.confirm('Công thức này không có mã LaTeX gốc. Chuyển sang LaTeX sẽ phải gõ lại công thức. Tiếp tục?')) return;
                texSource.value = '';
            } else {
                texSource.value = tex;
            }
        }
        setTexTab(tab);
        refreshTexPreview();
    }));
    texSource.addEventListener('input', () => { clearTimeout(texTimer); texTimer = setTimeout(refreshTexPreview, 150); });
    texSource.addEventListener('keydown', event => { if ((event.ctrlKey || event.metaKey) && event.key === 'Enter') { event.preventDefault(); applyTex(); } });
    texDisplay.addEventListener('change', refreshTexPreview);
    document.getElementById('tex-apply').addEventListener('click', applyTex);
    document.getElementById('tex-cancel').addEventListener('click', () => texDialog.close());

    // Vị trí con trỏ trong khung xem trước (chế độ sửa trực tiếp).
    function previewSelection() {
        const doc = preview.contentDocument;
        if (!doc) return null;
        const selection = doc.getSelection();
        if (!selection || !selection.rangeCount) return { doc, selection: null, range: null, math: null };
        const range = selection.getRangeAt(0);
        const node = range.startContainer;
        const element = node.nodeType === 1 ? node : node.parentElement;
        if (!element || !contentRoot(doc).contains(element)) return { doc, selection, range: null, math: null };
        return { doc, selection, range, math: element.closest('math') };
    }
    function placeNode(ctx, node) {
        ctx.range.deleteContents();
        ctx.range.insertNode(node);
        ctx.range.setStartAfter(node);
        ctx.range.collapse(true);
        ctx.selection.removeAllRanges();
        ctx.selection.addRange(ctx.range);
    }
    function mathStructure(doc, kind, value) {
        const make = (tag, text = '') => { const node = doc.createElementNS(MATHNS, tag); if (text) node.textContent = text; return node; };
        let node;
        if (kind === 'sqrt') { node = make('msqrt'); node.append(make('mi', 'x')); }
        else if (kind === 'fraction') { node = make('mfrac'); node.append(make('mi', 'a'), make('mi', 'b')); }
        else if (kind === 'power') { node = make('msup'); node.append(make('mi', 'x'), make('mn', '2')); }
        else if (kind === 'sub') { node = make('msub'); node.append(make('mi', 'x'), make('mn', '1')); }
        else if (kind === 'abs') { node = make('mrow'); node.append(make('mo', '|'), make('mi', 'x'), make('mo', '|')); }
        else node = make('mo', value || '+');
        return { node, make };
    }
    document.querySelectorAll('[data-pinsert]').forEach(button => button.addEventListener('click', () => {
        const ctx = previewSelection();
        if (!ctx?.range) { setStatus('Hãy bấm vào vị trí cần chèn trong khung xem trước.', true); return; }
        const { node, make } = mathStructure(ctx.doc, button.dataset.pinsert, button.dataset.value);
        if (ctx.math) {
            dropAnnotation(ctx.math);
            placeNode(ctx, node);
        } else {
            const math = make('math');
            math.append(node);
            placeNode(ctx, math);
        }
        syncPreview();
    }));
    document.querySelectorAll('[data-latex]').forEach(button => button.addEventListener('click', () => {
        const kind = button.dataset.latex;
        if (kind === 'formula') {
            const math = fields.formula.querySelector('math');
            openTex(math, html => { fields.formula.innerHTML = html; markChanged(); });
            return;
        }
        const ctx = previewSelection();
        if (kind === 'edit') {
            if (!ctx?.math) { setStatus('Hãy bấm vào một công thức trong khung xem trước (hoặc nháy đúp vào nó).', true); return; }
            const math = ctx.math;
            openTex(math, html => { math.replaceWith(mathFromHtml(ctx.doc, html)); syncPreview(); });
            return;
        }
        if (!ctx?.range) { setStatus('Hãy bấm vào vị trí cần chèn trong khung xem trước.', true); return; }
        openTex(null, html => {
            const math = mathFromHtml(ctx.doc, html);
            if (ctx.math) ctx.math.after(math);
            else placeNode(ctx, math);
            syncPreview();
        });
    }));
    fields.formula.addEventListener('dblclick', event => {
        const math = event.target.closest?.('math');
        if (!math) return;
        event.preventDefault();
        openTex(math, html => { math.replaceWith(mathFromHtml(document, html)); markChanged(); });
    });
    fields.formula.addEventListener('input', () => fields.formula.querySelectorAll('annotation').forEach(annotation => annotation.remove()));
    document.querySelectorAll('[data-insert]').forEach(button => button.addEventListener('click', () => fields.formula.querySelectorAll('annotation').forEach(annotation => annotation.remove())));

    fileSelect.addEventListener('change', loadFile);
    document.getElementById('reload').addEventListener('click', loadFile);
    saveButton.addEventListener('click', saveFile);
    function saveShortcut(event) {
        if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 's') { event.preventDefault(); saveFile(); }
    }
    document.addEventListener('keydown', saveShortcut);
    window.addEventListener('beforeunload', event => { if (dirty) event.preventDefault(); });
    fileSelect.dataset.current = initialFile;
    if (!initialFile) setStatus('Không tìm thấy file HTML nào trong dự án.', true);
    else loadFields(<?= json_encode($initialContent, JSON_UNESCAPED_UNICODE | JSON_HEX_TAG | JSON_HEX_AMP | JSON_HEX_APOS | JSON_HEX_QUOT) ?>);
})();
</script>
</body>
</html>
