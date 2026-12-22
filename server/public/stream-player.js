// Trình xem màn hình giáo viên. Giao thức mô tả ở đầu grader/screen_share.py.
(() => {
    const canvas = document.getElementById('screen');
    const config = window.STREAM_CONFIG;
    if (!canvas || !config) return;

    const context = canvas.getContext('2d', { alpha: false });
    const shell = document.getElementById('player-shell');
    const wrap = document.getElementById('screen-wrap');
    const cursor = document.getElementById('screen-cursor');
    const message = document.getElementById('player-message');
    const status = document.getElementById('stream-status');
    const sizeLabel = document.getElementById('stream-size');
    const fitButton = document.getElementById('fit-button');
    const fullscreenButton = document.getElementById('fullscreen-button');

    const MSG = { PING: 0, HELLO: 1, TILE: 2, COMMIT: 3, CURSOR: 4, LIVE: 5 };
    const HEADER_SIZE = 5;
    const STALL_MS = 8000;
    const RETRY_MS = 2000;
    const CURSOR_HIDDEN = 0xFFFF;

    let actualSize = false;
    let hasPicture = false;

    const showMessage = (title, detail = '') => {
        message.hidden = false;
        message.querySelector('strong').textContent = title;
        message.querySelector('small').textContent = detail;
    };
    const setStatus = (live) => {
        status.classList.toggle('is-live', live);
        status.querySelector('span').textContent = live ? 'Đang chiếu' : 'Ngoại tuyến';
    };

    const layout = () => {
        if (!hasPicture) return;
        const scale = actualSize ? 1 : Math.min(shell.clientWidth / canvas.width, shell.clientHeight / canvas.height);
        wrap.style.width = `${canvas.width * scale}px`;
        wrap.style.height = `${canvas.height * scale}px`;
        shell.classList.toggle('is-actual-size', actualSize);
    };

    const setCursor = (x, y) => {
        // toggleAttribute: phần tử SVG không có thuộc tính .hidden như phần tử HTML.
        cursor.toggleAttribute('hidden', x === CURSOR_HIDDEN);
        if (x === CURSOR_HIDDEN) return;
        cursor.style.left = `${x / canvas.width * 100}%`;
        cursor.style.top = `${y / canvas.height * 100}%`;
    };

    // Đọc một phiên kết nối; kết thúc (hoặc ném lỗi) khi mất kết nối.
    const session = async () => {
        const controller = new AbortController();
        let watchdog = setTimeout(() => controller.abort(), STALL_MS);
        let pending = [];
        let buffer = new Uint8Array(1 << 20);
        let start = 0;
        let end = 0;

        const append = (chunk) => {
            if (end + chunk.length > buffer.length) {
                const remaining = end - start;
                const target = remaining + chunk.length > buffer.length
                    ? new Uint8Array(Math.max(buffer.length * 2, remaining + chunk.length))
                    : buffer;
                target.set(buffer.subarray(start, end));
                buffer = target;
                start = 0;
                end = remaining;
            }
            buffer.set(chunk, end);
            end += chunk.length;
        };

        const handle = async (kind, view, offset, length) => {
            if (kind === MSG.LIVE) {
                const live = view.getUint8(offset) === 1;
                setStatus(live);
                if (live) {
                    if (hasPicture) message.hidden = true;
                } else {
                    showMessage('Tạm dừng', 'Màn hình giáo viên đang khóa hoặc chưa sẵn sàng.');
                }
            } else if (kind === MSG.HELLO) {
                const width = view.getUint16(offset);
                const height = view.getUint16(offset + 2);
                if (canvas.width !== width || canvas.height !== height) {
                    canvas.width = width;
                    canvas.height = height;
                }
                hasPicture = true;
                wrap.hidden = false;
                layout();
                sizeLabel.textContent = `${width} × ${height}`;
            } else if (kind === MSG.TILE) {
                const x = view.getUint16(offset);
                const y = view.getUint16(offset + 2);
                // slice: bộ đệm sẽ bị ghi đè trước khi ảnh giải mã xong.
                const data = buffer.slice(offset + 4, offset + length);
                // Ô đã đứng yên được gửi lại dạng PNG (byte đầu 0x89) cho nét; còn lại là JPEG.
                const type = data[0] === 0x89 ? 'image/png' : 'image/jpeg';
                pending.push(createImageBitmap(new Blob([data], { type })).then(bitmap => ({ x, y, bitmap })));
            } else if (kind === MSG.COMMIT) {
                // Vẽ cả khung một lượt để không thấy ô cũ lẫn ô mới.
                const tiles = await Promise.all(pending);
                pending = [];
                for (const { x, y, bitmap } of tiles) {
                    context.drawImage(bitmap, x, y);
                    bitmap.close();
                }
                if (status.classList.contains('is-live')) message.hidden = true;
            } else if (kind === MSG.CURSOR) {
                setCursor(view.getUint16(offset), view.getUint16(offset + 2));
            }
        };

        try {
            const response = await fetch(config.stream_url, { cache: 'no-store', signal: controller.signal, credentials: 'same-origin' });
            if (response.status === 401) throw Object.assign(new Error('login'), { login: true });
            if (!response.ok) throw new Error(`HTTP ${response.status}`);
            const reader = response.body.getReader();
            while (true) {
                const { done, value } = await reader.read();
                if (done) return;
                clearTimeout(watchdog);
                watchdog = setTimeout(() => controller.abort(), STALL_MS);
                append(value);
                const view = new DataView(buffer.buffer);
                while (end - start >= HEADER_SIZE) {
                    const length = view.getUint32(start + 1);
                    if (end - start < HEADER_SIZE + length) break;
                    const kind = buffer[start];
                    // Chờ vẽ xong trước khi đọc tiếp: máy chậm tự giảm tốc, máy chủ gộp các thay đổi.
                    await handle(kind, view, start + HEADER_SIZE, length);
                    start += HEADER_SIZE + length;
                }
            }
        } finally {
            clearTimeout(watchdog);
            controller.abort();
        }
    };

    const run = async () => {
        if (!window.fetch || !window.createImageBitmap || !window.ReadableStream) {
            showMessage('Trình duyệt quá cũ', 'Hãy dùng Chrome, Edge hoặc Firefox bản mới.');
            return;
        }
        while (true) {
            let needLogin = false;
            try {
                await session();
            } catch (error) {
                // Máy chủ chưa bật hoặc mất mạng: thử lại bên dưới.
                needLogin = !!error.login;
            }
            setStatus(false);
            cursor.toggleAttribute('hidden', true);
            if (needLogin) {
                showMessage('Bạn cần đăng nhập', 'Đăng nhập ở trang chấm bài (tab khác) rồi quay lại, hình sẽ tự hiện.');
                await new Promise(resolve => setTimeout(resolve, 5000));
                continue;
            }
            showMessage('Đang chờ giáo viên bắt đầu chiếu', 'Hình sẽ tự hiện, không cần tải lại trang.');
            await new Promise(resolve => setTimeout(resolve, RETRY_MS));
        }
    };

    const toggleFullscreen = () => {
        if (document.fullscreenElement) document.exitFullscreen();
        else shell.requestFullscreen();
    };

    fitButton.addEventListener('click', () => {
        actualSize = !actualSize;
        fitButton.textContent = actualSize ? 'Vừa khung' : 'Xem 100%';
        layout();
    });
    fullscreenButton.addEventListener('click', toggleFullscreen);
    canvas.addEventListener('dblclick', toggleFullscreen);
    new ResizeObserver(layout).observe(shell);

    run();
})();
