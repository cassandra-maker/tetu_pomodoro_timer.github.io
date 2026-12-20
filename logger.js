const PomodoroLogger = (() => {
    const byId = id => document.getElementById(id);
    const destination = byId('logDestination');
    const sheetUrl = byId('sheetUrl');
    const endpoint = byId('logUrl');
    const token = byId('logToken');
    const status = byId('syncStatus');
    const PREFIX = 'teru-pomodoro:';
    const LOCAL_PREFIX = PREFIX + 'local:';
    const PENDING_PREFIX = PREFIX + 'pending:';
    const memory = new Map();
    let syncing = false;
    let retryAt = 0;
    let sequence = 0;
    let connectionMessage = '';

    function createId() {
        if (globalThis.crypto?.randomUUID) return crypto.randomUUID();
        return Array.from(crypto.getRandomValues(new Uint8Array(16)), b => b.toString(16).padStart(2, '0')).join('');
    }

    function read(key) {
        try { return localStorage.getItem(key) || ''; } catch { return ''; }
    }

    function save(key, value) {
        try { localStorage.setItem(key, value); return true; } catch { return false; }
    }

    function records(prefix) {
        const entries = new Map();
        try {
            for (let i = 0; i < localStorage.length; i++) {
                const key = localStorage.key(i);
                if (key?.startsWith(prefix)) entries.set(key, JSON.parse(localStorage.getItem(key)));
            }
        } catch (error) { console.warn('Log storage unavailable', error); }
        for (const [key, value] of memory) if (key.startsWith(prefix)) entries.set(key, value);
        return [...entries.values()].sort((a, b) => a.timestamp.localeCompare(b.timestamp) || a.sequence - b.sequence);
    }

    function remove(key) {
        memory.delete(key);
        try { localStorage.removeItem(key); } catch { /* retry remains safe */ }
    }

    let deviceId = read(PREFIX + 'device');
    endpoint.value = read(PREFIX + 'endpoint');
    token.value = read(PREFIX + 'token');

    function spreadsheetId() {
        return /^https:\/\/docs\.google\.com\/spreadsheets\/d\/([A-Za-z0-9_-]+)(?:\/|$)/.exec(sheetUrl.value.trim())?.[1] || '';
    }

    function validEndpoint() {
        return /^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(endpoint.value.trim());
    }

    function canStart() {
        return Boolean(destination.value === 'none' || destination.value === 'local' ||
            (destination.value === 'sheets' && spreadsheetId() && validEndpoint() && token.value.trim()));
    }

    function setLocked(locked) {
        for (const input of [destination, sheetUrl, endpoint, token, byId('saveLogConfig')]) input.disabled = locked;
    }

    function updateStatus() {
        const pending = records(PENDING_PREFIX).length;
        const storedLocal = records(LOCAL_PREFIX).length;
        byId('exportLog').disabled = storedLocal === 0;
        const parts = [];
        if (destination.value === 'local') parts.push(`ローカル履歴 ${storedLocal}件`);
        else if (destination.value === 'none') parts.push('今回の操作ログは記録しません');
        else if (destination.value === 'sheets') parts.push(connectionMessage || sheetSettingsError() || '接続確認・再同期を押してください');
        else parts.push('開始前にログ保存方法を選択してください');
        if (pending) parts.push(`Sheets 未送信 ${pending}件`);
        if (memory.size) parts.push('端末保存に失敗しています。ページを閉じる前に同期・CSV出力してください');
        status.textContent = parts.join(' ／ ');
    }

    function settingsChanged() {
        byId('sheetSettings').hidden = destination.value !== 'sheets';
        connectionMessage = '';
        updateStatus();
        document.dispatchEvent(new Event('pomodoro-log-settings'));
    }

    function sheetSettingsError() {
        if (!spreadsheetId()) return '保存先のGoogleスプレッドシートURLを入力してください';
        if (!validEndpoint()) return '初回接続設定に /exec で終わるウェブアプリURLを入力してください';
        if (!token.value.trim()) return '初回接続設定にログ用トークンを入力してください';
        return '';
    }

    function record(data) {
        if (!canStart() || destination.value === 'none') return;
        if (!deviceId) {
            deviceId = createId();
            save(PREFIX + 'device', deviceId);
        }
        const now = new Date();
        const event = {
            eventId: createId(), timestamp: now.toISOString(),
            timezoneOffset: -now.getTimezoneOffset(), deviceId, sequence: sequence++, ...data
        };
        if (destination.value === 'sheets') event.spreadsheetId = spreadsheetId();
        const prefix = destination.value === 'local' ? LOCAL_PREFIX : PENDING_PREFIX;
        const key = prefix + event.eventId;
        if (!save(key, JSON.stringify(event))) memory.set(key, event);
        updateStatus();
        if (destination.value === 'sheets') void sync();
    }

    function sendViaForm(payload, credentials) {
        return new Promise((resolve, reject) => {
            const nonce = createId();
            const frame = document.createElement('iframe');
            frame.name = 'pomodoro-log-' + nonce;
            frame.hidden = true;
            frame.setAttribute('aria-hidden', 'true');
            const form = document.createElement('form');
            form.method = 'POST';
            form.action = credentials.url;
            form.target = frame.name;
            form.hidden = true;
            const input = document.createElement('input');
            input.type = 'hidden';
            input.name = 'payload';
            input.value = JSON.stringify({ ...payload, callbackNonce: nonce });
            form.appendChild(input);

            function finish(error, result) {
                clearTimeout(timeout);
                window.removeEventListener('message', receive);
                form.remove();
                frame.remove();
                if (error) reject(error);
                else resolve(result);
            }
            function receive(event) {
                let origin;
                try { origin = new URL(event.origin); } catch { return; }
                const googleOrigin = origin.protocol === 'https:' && (origin.hostname === 'script.google.com' || origin.hostname.endsWith('.googleusercontent.com'));
                if (!googleOrigin || event.data?.type !== 'pomodoro-log-response' || event.data.nonce !== nonce) return;
                finish(null, event.data.result);
            }
            const timeout = setTimeout(() => finish(new Error('代替通信でも応答を確認できません。Apps Scriptを最新版に再デプロイしてください')), 30000);
            window.addEventListener('message', receive);
            document.body.append(frame, form);
            try { form.submit(); } catch { finish(new Error('代替通信を開始できませんでした')); }
        });
    }

    async function send(target, events, credentials) {
        let response;
        let result;
        const payload = { token: credentials.token, spreadsheetId: target, events };
        try {
            const options = {
                method: 'POST', headers: { 'Content-Type': 'text/plain;charset=UTF-8' },
                body: JSON.stringify(payload),
                redirect: 'follow'
            };
            if (typeof AbortSignal !== 'undefined' && typeof AbortSignal.timeout === 'function') options.signal = AbortSignal.timeout(20000);
            response = await fetch(credentials.url, options);
        } catch (error) {
            connectionMessage = '通常通信に失敗したため代替通信を試しています…';
            updateStatus();
            result = await sendViaForm(payload, credentials);
        }
        if (response) {
            if (!response.ok) throw new Error('HTTP ' + response.status);
            try { result = await response.json(); }
            catch { throw new Error('Apps ScriptからJSON応答がありません。ウェブアプリのデプロイ設定を確認してください'); }
        }
        if (!result.ok || !Array.isArray(result.accepted)) throw new Error(result.error || 'ログの確認に失敗しました');
        const ids = new Set(result.accepted);
        for (const event of events) {
            if (!ids.has(event.eventId)) throw new Error('未確認のログが残っています');
        }
        for (const event of events) remove(PENDING_PREFIX + event.eventId);
    }

    async function sync(force = false) {
        if (syncing || destination.value !== 'sheets' || !canStart() || (!force && Date.now() < retryAt)) return;
        const pending = records(PENDING_PREFIX);
        if (!pending.length && !force) return;
        syncing = true;
        const credentials = { url: endpoint.value.trim(), token: token.value.trim() };
        connectionMessage = '同期中…';
        updateStatus();
        try {
            const targets = new Set(pending.map(event => event.spreadsheetId));
            if (force) targets.add(spreadsheetId());
            let failure = '';
            for (const target of targets) {
                const batch = pending.filter(event => event.spreadsheetId === target);
                try {
                    if (!batch.length) await send(target, [], credentials);
                    for (let index = 0; index < batch.length; index += 100) await send(target, batch.slice(index, index + 100), credentials);
                } catch (error) {
                    if (!failure) failure = error.message;
                    console.warn('Pomodoro log sync failed', error.message);
                }
            }
            if (failure) throw new Error(failure);
            connectionMessage = 'Googleスプレッドシートに同期済み';
            retryAt = 0;
        } catch (error) {
            retryAt = Date.now() + 30000;
            connectionMessage = '同期失敗：' + error.message + '。未送信ログは端末に保持します';
            console.warn('Pomodoro log sync failed', error.message);
        } finally {
            syncing = false;
            updateStatus();
        }
    }

    function jstTimestamp(value) {
        return new Date(new Date(value).getTime() + 9 * 60 * 60 * 1000).toISOString().replace(/Z$/, '+09:00');
    }

    function exportCsv() {
        const header = ['イベントID', '時刻(JST)', 'UTCオフセット(分)', '端末ID', '実行ID', 'モード', 'フェーズ', '操作', '経過秒', '残り秒'];
        const rows = records(LOCAL_PREFIX).map(row => [row.eventId, jstTimestamp(row.timestamp), row.timezoneOffset, row.deviceId, row.runId, row.mode, row.phase, row.event, row.elapsedSeconds, row.remainingSeconds]);
        const csv = [header, ...rows].map(row => row.map(value => '"' + String(value).replaceAll('"', '""') + '"').join(',')).join('\r\n');
        const url = URL.createObjectURL(new Blob(['\uFEFF', csv], { type: 'text/csv;charset=utf-8' }));
        const link = document.createElement('a');
        link.href = url;
        link.download = 'pomodoro-log-' + jstTimestamp(new Date()).slice(0, 10) + '.csv';
        link.click();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
    }

    for (const input of [destination, sheetUrl, endpoint, token]) input.addEventListener('input', settingsChanged);
    byId('saveLogConfig').addEventListener('click', () => {
        const settingsError = sheetSettingsError();
        if (settingsError) { connectionMessage = settingsError; updateStatus(); return; }
        const saved = save(PREFIX + 'endpoint', endpoint.value.trim()) && save(PREFIX + 'token', token.value.trim());
        connectionMessage = saved ? '接続設定を端末に保存しました' : '接続設定の端末保存に失敗しました';
        updateStatus();
        void sync(true);
    });
    byId('retryLog').addEventListener('click', () => { void sync(true); });
    byId('exportLog').addEventListener('click', exportCsv);
    window.addEventListener('online', () => { void sync(true); });
    window.addEventListener('storage', updateStatus);
    setInterval(() => { void sync(); }, 30000);
    updateStatus();

    return { createId, canStart, setLocked, record };
})();
