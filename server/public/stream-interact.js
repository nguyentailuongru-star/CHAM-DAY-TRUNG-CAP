// Giơ tay / đặt câu hỏi cho giáo viên trong lúc xem chiếu. API ở server/stream.js.
// Khối #interact ẩn sẵn, chỉ hiện khi /api/stream/me xác nhận là sinh viên đã đăng nhập.
(() => {
    const api = window.STREAM_INTERACT;
    if (!api) return;

    const $ = (id) => document.getElementById(id);
    const handButton = $('hand-button');
    const askToggle = $('ask-toggle');
    const panel = $('interact-panel');
    const form = $('ask-form');
    const input = $('ask-input');
    const sendButton = $('ask-send');
    const count = $('ask-count');
    const msg = $('interact-msg');
    const list = $('ask-list');
    const box = $('interact');
    const POLL_MS = 5000;

    let hand = false;
    let busy = false;

    const showMsg = (text, ok = false) => {
        msg.hidden = !text;
        msg.textContent = text || '';
        msg.classList.toggle('ok', ok);
    };

    const render = (state) => {
        hand = !!state.hand;
        handButton.classList.toggle('is-raised', hand);
        handButton.querySelector('span').textContent = hand ? 'Đang giơ tay · Hạ tay' : 'Giơ tay';
        handButton.title = hand ? 'Giáo viên đã thấy bạn giơ tay. Bấm để hạ tay.' : 'Giơ tay để giáo viên gọi';

        list.replaceChildren(...(state.questions || []).map((q) => {
            const li = document.createElement('li');
            const badge = document.createElement('b');
            const done = q.status !== 'open';
            badge.className = done ? 'done' : '';
            badge.textContent = done ? 'Đã trả lời' : 'Đang chờ';
            li.append(badge, document.createTextNode(q.content));
            return li;
        }));
    };

    const call = async (url, data) => {
        const options = { headers: { 'X-Requested-With': 'XMLHttpRequest' }, credentials: 'same-origin' };
        if (data) {
            options.method = 'POST';
            options.body = new URLSearchParams(data);
        }
        const response = await fetch(url, options);
        if (response.status === 401) {
            box.hidden = true; // không phải sinh viên (giáo viên xem thử / hết phiên)
            throw new Error('Bạn cần đăng nhập tài khoản sinh viên.');
        }
        let result;
        try {
            result = await response.json();
        } catch (e) {
            throw new Error(`Máy chủ lỗi (HTTP ${response.status}), báo giáo viên kiểm tra.`);
        }
        if (result.hand !== undefined) {
            box.hidden = false;
            render(result);
        }
        return result;
    };

    const poll = () => {
        if (document.hidden || busy) return;
        call(api.state).catch(() => {});
    };

    handButton.addEventListener('click', async () => {
        if (busy) return;
        busy = true;
        handButton.disabled = true;
        try {
            const result = await call(hand ? api.lower : api.raise, {});
            if (!result.ok) showMsg(result.message);
        } catch (e) {
            showMsg(e.message.startsWith('Máy chủ') ? e.message : 'Không gửi được, kiểm tra kết nối mạng.');
            panel.hidden = false;
        } finally {
            busy = false;
            handButton.disabled = false;
        }
    });

    askToggle.addEventListener('click', () => {
        panel.hidden = !panel.hidden;
        if (!panel.hidden) input.focus();
    });

    input.addEventListener('input', () => { count.textContent = `${input.value.length}/500`; });
    input.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' && !e.shiftKey) {
            e.preventDefault();
            form.requestSubmit();
        }
    });

    form.addEventListener('submit', async (e) => {
        e.preventDefault();
        const content = input.value.trim();
        if (!content || busy) return;
        busy = true;
        sendButton.disabled = true;
        try {
            const result = await call(api.ask, { content });
            if (result.ok) {
                input.value = '';
                count.textContent = '0/500';
                showMsg('Đã gửi câu hỏi cho giáo viên.', true);
            } else {
                showMsg(result.message || 'Không gửi được câu hỏi.');
            }
        } catch (err) {
            showMsg(err.message.startsWith('Máy chủ') ? err.message : 'Không gửi được, kiểm tra kết nối mạng.');
        } finally {
            busy = false;
            sendButton.disabled = false;
        }
    });

    poll();
    setInterval(poll, POLL_MS);
    document.addEventListener('visibilitychange', poll);
})();
