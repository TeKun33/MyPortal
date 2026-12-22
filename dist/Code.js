"use strict";
/**
 * ==========================================================================
 * マイポータル (MyPortal) - Google Apps Script サーバーサイドバックエンド
 * ==========================================================================
 *
 * 【システム概要】
 * 本スクリプトは、個人・複数ユーザー共有向けの統合ポータルWebアプリケーション「マイポータル」の
 * サーバー側バックエンドロジック (Google Apps Script) を担当します。
 * ユーザーごとの個人データ（設定・ブックマーク）は
 * PropertiesService.getUserProperties() に完全分離して保存し、
 * Google Workspace API (Gmail, Calendar, Tasks, Drive) と連携して各種機能を提供します。
 *
 * 【主な機能モジュール】
 * 1. Webアプリの配信 (doGet による HTML/SPA のレンダリング)
 * 2. 構造化監査ログ出力 (console.log / Cloud Logging 連携)
 * 3. ユーザー設定管理 (UserProperties によるユーザー完全分離)
 * 4. ブックマーク管理 (チャンク分割保存・CRUD処理・ドラッグ＆ドロップ並び替え)
 * 5. Gmail 連携 (受信トレイの最新メール一覧取得・プレビュー)
 * 6. Google カレンダー連携 (週単位の予定取得〔登録カレンダーID含む〕、終日・時間指定予定の追加/編集/削除、表示カレンダーID管理)
 * 7. Google Tasks 連携 (タスク一覧取得、完了チェック、タスクの追加/編集/削除/リスト間移動、タスクリスト管理)
 * 8. QRコード Drive 保存 (生成したQRコード画像の本人マイドライブへの保存)
 * 9. 一時メモ (UserProperties へのチャンク分割自動保存)
 *
 * 【UserProperties キー構成（各ユーザーごとに完全隔離）】
 * - settings        : ユーザー設定 JSON ({ theme, darkMode, categoryOrder, tabOrder, hiddenTabs })
 * - bookmarks_count : ブックマーク保存チャンク数（文字列）
 * - bookmarks_0..N  : ブックマーク配列の分割JSON（1チャンク最大8000バイト、合計最大400KB / 500件）
 * - qrFolderId      : QRコード保存先フォルダID（本人所有フォルダ）
 * - calendarIds     : 追加表示するカレンダーIDの配列 JSON（最大10件）
 * - memo_count      : メモのチャンク数（文字列）
 * - memo_chunk_0..N : メモ本文の分割文字列（1チャンク最大8000バイト、最大10,000文字）
 * - memo_updatedAt  : メモの最終保存日時（ISO文字列）
 * ==========================================================================
 */
/* ==========================================================================
 * 定数定義
 * ========================================================================== */
const ALLOWED_THEMES = ['ocean', 'sunset', 'forest', 'lavender', 'rose'];
const ALLOWED_TABS = ['gmail', 'calendar', 'tasks', 'qrcode', 'memo'];
const PROP_SETTINGS = 'settings';
const PROP_BM_COUNT = 'bookmarks_count';
const PROP_BM_PREFIX = 'bookmarks_';
const PROP_QR_FOLDER = 'qrFolderId';
const PROP_CALENDAR_IDS = 'calendarIds';
const MAX_CALENDAR_IDS = 10;
const MAX_CALENDAR_ID_LEN = 256;
const PROP_MEMO_COUNT = 'memo_count';
const PROP_MEMO_PREFIX = 'memo_chunk_';
const PROP_MEMO_UPDATED = 'memo_updatedAt';
const MAX_MEMO_CHARS = 10000;
const CHUNK_MAX_BYTES = 8000; // UserProperties の1値あたりの上限(9KB)に対する安全マージン
const BOOKMARKS_MAX_TOTAL_BYTES = 400000; // UserProperties 全体の上限(500KB)に対する安全マージン
const MAX_BOOKMARKS = 500;
const MAX_TITLE = 200;
const MAX_URL = 2048;
const MAX_CATEGORY = 50;
const MAX_CATEGORIES = 100;
const QR_MAX_BASE64_LEN = 2800000; // 約2MB
const QR_MIME_EXT = {
    'image/png': '.png',
    'image/jpeg': '.jpg',
    'image/svg+xml': '.svg'
};
const QR_FOLDER_NAME = "マイポータル - QRコード";
/* ==========================================================================
 * 内部ヘルパー関数（末尾 `_` により google.script.run から非公開）
 * ========================================================================== */
/**
 * クライアントへそのまま返してよい業務エラーを生成する
 * @param {string} msg - エラーメッセージ
 * @returns {Error} UserError インスタンス
 */
function userError_(msg) {
    const err = new Error(msg);
    err.name = 'UserError';
    return err;
}
/**
 * 例外をクライアント向けの安全なエラーメッセージに変換する
 * - UserError はそのまま返し、予期しない内部エラーは console.error に記録して汎用文言を返す
 * @param {unknown} e - 捕捉された例外
 * @returns {string} クライアント返却用メッセージ
 */
function toClientError_(e) {
    if (e instanceof Error && e.name === 'UserError') {
        return e.message;
    }
    console.error(e);
    return "処理中にエラーが発生しました";
}
/**
 * 現在実行中の認証済みユーザーのメールアドレスを取得する
 * @returns {string} メールアドレス
 */
function getActiveEmail_() {
    const email = Session.getActiveUser().getEmail();
    if (!email) {
        throw userError_("ユーザーを特定できません。Googleアカウントでログインしてください");
    }
    return email;
}
/**
 * 例外を投げずにメールアドレスを取得する（ログ出力・catchブロック用）
 * @returns {string} メールアドレス（取得失敗時は空文字）
 */
function safeEmail_() {
    try {
        return Session.getActiveUser().getEmail() || '';
    }
    catch (_e) {
        return '';
    }
}
/**
 * 操作ログを構造化JSONとして console.log (Cloud Logging) へ出力する
 * - 絶対に例外を投げず、再帰呼び出しも行わない
 * @param {string} action - 操作カテゴリ
 * @param {string} detail - 操作概要（ユーザー入力の生値は含めない）
 */
function log_(action, detail) {
    try {
        console.log(JSON.stringify({
            ts: new Date().toISOString(),
            user: safeEmail_(),
            action: action,
            detail: detail
        }));
    }
    catch (_e) {
        // ログ出力失敗時は握りつぶす
    }
}
/**
 * ユーザー単位の排他ロックを取得して処理を実行する
 * @param {() => T} fn - ロック内で実行する処理
 * @returns {T} 実行結果
 */
function withUserLock_(fn) {
    const lock = LockService.getUserLock();
    if (!lock.tryLock(10000)) {
        throw userError_("他の処理が実行中です。しばらくしてから再度お試しください");
    }
    try {
        return fn();
    }
    finally {
        lock.releaseLock();
    }
}
/**
 * 現在のユーザー専用の UserProperties ストアを取得する
 * @returns {GoogleAppsScript.Properties.Properties} UserProperties
 */
function props_() {
    return PropertiesService.getUserProperties();
}
/**
 * 文字列の UTF-8 バイト長を算出する（純粋JS実装）
 * @param {string} s - 対象文字列
 * @returns {number} UTF-8 バイト数
 */
function utf8Bytes_(s) {
    let bytes = 0;
    for (let i = 0; i < s.length; i++) {
        const code = s.charCodeAt(i);
        if (code < 0x80) {
            bytes += 1;
        }
        else if (code < 0x800) {
            bytes += 2;
        }
        else if (code >= 0xd800 && code <= 0xdbff && i + 1 < s.length) {
            const next = s.charCodeAt(i + 1);
            if (next >= 0xdc00 && next <= 0xdfff) {
                bytes += 4;
                i++;
            }
            else {
                bytes += 3;
            }
        }
        else {
            bytes += 3;
        }
    }
    return bytes;
}
/**
 * 単一行文字列をサニタイズし、制御文字除去・前後空白トリム・文字数制限を行う
 * @param {unknown} input_value - 入力値
 * @param {number} max - 最大文字数
 * @returns {string} サニタイズ済み文字列
 */
function sanitizeString_(input_value, max) {
    if (typeof input_value !== 'string')
        return '';
    return input_value.replace(/[\u0000-\u001F\u007F]/g, '').trim().slice(0, max);
}
/**
 * 複数行テキスト（説明・メモ等）から改行・タブ以外の制御文字を除去して長さを制限する
 * @param {unknown} input_value - 入力値
 * @param {number} max - 最大文字数
 * @returns {string} サニタイズ済み文字列
 */
function sanitizeMultilineString_(input_value, max) {
    if (typeof input_value !== 'string')
        return '';
    return input_value.replace(/\r\n?/g, '\n').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '').slice(0, max);
}
/**
 * URL が安全な http:// または https:// 形式かを検証する
 * @param {unknown} url - 検証対象
 * @returns {boolean} 安全なURLであれば true
 */
function isSafeUrl_(url) {
    if (typeof url !== 'string')
        return false;
    if (url.length === 0 || url.length > MAX_URL)
        return false;
    if (/[\u0000-\u001F\u007F]/.test(url))
        return false;
    return /^https?:\/\/[^\s<>"'`]+$/i.test(url);
}
/**
 * Material Symbols アイコン名をサニタイズする
 * @param {unknown} icon_name - アイコン名
 * @returns {string} 許可された形式のアイコン名、または 'language'
 */
function sanitizeIcon_(icon_name) {
    if (typeof icon_name === 'string' && /^[a-z0-9_]{1,64}$/.test(icon_name)) {
        return icon_name;
    }
    return 'language';
}
/**
 * ブックマーク1件分の入力値を検証・正規化する
 * @param {unknown} bookmark_raw - 生のブックマークオブジェクト
 * @returns {StoredBookmark} 正規化済みブックマーク
 */
function sanitizeBookmark_(bookmark_raw) {
    if (!bookmark_raw || typeof bookmark_raw !== 'object') {
        throw userError_("ブックマークの形式が不正です");
    }
    const bookmark_obj = bookmark_raw;
    const title = sanitizeString_(bookmark_obj['title'], MAX_TITLE);
    if (!title) {
        throw userError_("タイトルを入力してください");
    }
    const rawUrl = typeof bookmark_obj['url'] === 'string' ? bookmark_obj['url'].trim() : '';
    if (!isSafeUrl_(rawUrl)) {
        throw userError_("URLは http:// または https:// で始まる必要があります");
    }
    const category = sanitizeString_(bookmark_obj['category'], MAX_CATEGORY);
    const icon = sanitizeIcon_(bookmark_obj['icon']);
    let addedAt = new Date().toISOString();
    if (typeof bookmark_obj['addedAt'] === 'string' && bookmark_obj['addedAt'].trim()) {
        const parsed = new Date(bookmark_obj['addedAt']);
        if (!isNaN(parsed.getTime())) {
            addedAt = bookmark_obj['addedAt'];
        }
    }
    return {
        title: title,
        url: rawUrl,
        category: category,
        icon: icon,
        addedAt: addedAt
    };
}
/**
 * カテゴリ並び順配列を検証・重複排除して正規化する
 * @param {unknown} category_array - カテゴリ配列
 * @returns {string[]} 正規化済みカテゴリ配列
 */
function sanitizeCategoryOrder_(category_array) {
    if (!Array.isArray(category_array))
        return [];
    const seen = new Set();
    const result = [];
    for (let i = 0; i < category_array.length; i++) {
        const cleaned = sanitizeString_(category_array[i], MAX_CATEGORY);
        if (!cleaned || seen.has(cleaned))
            continue;
        seen.add(cleaned);
        result.push(cleaned);
        if (result.length >= MAX_CATEGORIES)
            break;
    }
    return result;
}
/**
 * タブ並び順を検証し、許可外・重複を除去したうえで不足タブを既定順で末尾に補う
 * @param {unknown} value - タブ並び順配列
 * @returns {string[]} 正規化済みタブ並び順配列
 */
function sanitizeTabOrder_(value) {
    const result = [];
    if (Array.isArray(value)) {
        for (let i = 0; i < value.length; i++) {
            const v = value[i];
            if (typeof v === 'string' && ALLOWED_TABS.indexOf(v) !== -1 && result.indexOf(v) === -1) {
                result.push(v);
            }
        }
    }
    for (let i = 0; i < ALLOWED_TABS.length; i++) {
        const t = ALLOWED_TABS[i];
        if (result.indexOf(t) === -1) {
            result.push(t);
        }
    }
    return result;
}
/**
 * 非表示タブ一覧を検証する（全タブ非表示は不正として空配列に戻す）
 * @param {unknown} value - 非表示タブ配列
 * @returns {string[]} 正規化済み非表示タブ配列
 */
function sanitizeHiddenTabs_(value) {
    const result = [];
    if (Array.isArray(value)) {
        for (let i = 0; i < value.length; i++) {
            const v = value[i];
            if (typeof v === 'string' && ALLOWED_TABS.indexOf(v) !== -1 && result.indexOf(v) === -1) {
                result.push(v);
            }
        }
    }
    return result.length >= ALLOWED_TABS.length ? [] : result;
}
/**
 * UserProperties から JSON 値を読み出す
 * @param {string} key - プロパティキー
 * @param {T} fallback - 読み込み/パース失敗時のフォールバック値
 * @returns {T} パース結果またはフォールバック値
 */
function readJson_(key, fallback) {
    try {
        const raw = props_().getProperty(key);
        if (!raw)
            return fallback;
        return JSON.parse(raw);
    }
    catch (_e) {
        return fallback;
    }
}
/**
 * ユーザー設定 (theme, darkMode, categoryOrder, tabOrder, hiddenTabs) を読み出す
 * @returns {StoredSettings} 正規化済み設定
 */
function readSettings_() {
    const raw = readJson_(PROP_SETTINGS, {});
    const theme = typeof raw['theme'] === 'string' && ALLOWED_THEMES.indexOf(raw['theme']) !== -1
        ? raw['theme']
        : 'ocean';
    const darkMode = raw['darkMode'] === true;
    const categoryOrder = sanitizeCategoryOrder_(raw['categoryOrder']);
    const tabOrder = sanitizeTabOrder_(raw['tabOrder']);
    const hiddenTabs = sanitizeHiddenTabs_(raw['hiddenTabs']);
    return {
        theme: theme,
        darkMode: darkMode,
        categoryOrder: categoryOrder,
        tabOrder: tabOrder,
        hiddenTabs: hiddenTabs
    };
}
/**
 * ユーザー設定を UserProperties に書き込む
 * @param {StoredSettings} setting_save - 保存する設定
 */
function writeSettings_(setting_save) {
    props_().setProperty(PROP_SETTINGS, JSON.stringify(setting_save));
}
/**
 * 分割保存されたブックマーク配列を UserProperties から全件読み出す
 * @returns {StoredBookmark[]} ブックマーク配列
 */
function readBookmarks_() {
    const props = props_();
    const countRaw = props.getProperty(PROP_BM_COUNT);
    const count = parseInt(countRaw || '0', 10);
    if (!Number.isFinite(count) || count <= 0) {
        return [];
    }
    const bookmarks = [];
    for (let i = 0; i < count; i++) {
        const raw = props.getProperty(PROP_BM_PREFIX + i);
        if (!raw)
            continue;
        try {
            const parsed = JSON.parse(raw);
            if (Array.isArray(parsed)) {
                for (let j = 0; j < parsed.length; j++) {
                    const item = parsed[j];
                    if (item && typeof item === 'object') {
                        bookmarks.push(item);
                    }
                }
            }
        }
        catch (_e) {
            // 壊れたチャンクは読み飛ばす
        }
    }
    return bookmarks;
}
/**
 * サニタイズ済みブックマーク配列をチャンク分割して UserProperties に保存する
 * - 件数上限および合計バイト上限を書き込み前に検証する
 * - 書き込み後に不要になった古いチャンクキーを削除する
 * @param {StoredBookmark[]} bookmarks_save - 保存するブックマーク配列
 */
function writeBookmarks_(bookmarks_save) {
    if (bookmarks_save.length > MAX_BOOKMARKS) {
        throw userError_(`ブックマークは最大${MAX_BOOKMARKS}件まで保存できます`);
    }
    const chunks = [];
    let currentChunk = [];
    let currentBytes = 2; // "[]"
    for (let i = 0; i < bookmarks_save.length; i++) {
        const bm = bookmarks_save[i];
        const itemJson = JSON.stringify(bm);
        const itemBytes = utf8Bytes_(itemJson);
        if (itemBytes + 2 > CHUNK_MAX_BYTES) {
            throw userError_("ブックマーク1件あたりのデータが大きすぎます");
        }
        const addedBytes = currentChunk.length === 0 ? itemBytes : 1 + itemBytes; // カンマ分 +1
        if (currentChunk.length > 0 && currentBytes + addedBytes > CHUNK_MAX_BYTES) {
            chunks.push(JSON.stringify(currentChunk));
            currentChunk = [bm];
            currentBytes = 2 + itemBytes;
        }
        else {
            currentChunk.push(bm);
            currentBytes += addedBytes;
        }
    }
    if (currentChunk.length > 0) {
        chunks.push(JSON.stringify(currentChunk));
    }
    let totalBytes = 0;
    for (let i = 0; i < chunks.length; i++) {
        totalBytes += utf8Bytes_(chunks[i]);
    }
    if (totalBytes > BOOKMARKS_MAX_TOTAL_BYTES) {
        throw userError_("保存容量の上限を超えています");
    }
    const props = props_();
    const oldCountRaw = props.getProperty(PROP_BM_COUNT);
    const oldCount = Math.max(0, parseInt(oldCountRaw || '0', 10) || 0);
    const payload = {};
    payload[PROP_BM_COUNT] = String(chunks.length);
    for (let i = 0; i < chunks.length; i++) {
        payload[PROP_BM_PREFIX + i] = chunks[i];
    }
    // 第2引数 false で既存キー（settings / qrFolderId 等）を保持したまま一括更新
    props.setProperties(payload, false);
    for (let i = chunks.length; i < oldCount; i++) {
        props.deleteProperty(PROP_BM_PREFIX + i);
    }
}
/**
 * 文字列をサロゲートペアを分断せずに UTF-8 で maxBytes 以下のチャンクへ分割する
 * @param {string} text - 分割対象文字列
 * @param {number} maxBytes - 1チャンクあたりの最大UTF-8バイト数
 * @returns {string[]} 分割済み文字列配列
 */
function splitUtf8Chunks_(text, maxBytes) {
    const chunks = [];
    let start = 0;
    let bytes = 0;
    let i = 0;
    while (i < text.length) {
        const code = text.charCodeAt(i);
        let charLen = 1;
        let charBytes;
        if (code < 0x80) {
            charBytes = 1;
        }
        else if (code < 0x800) {
            charBytes = 2;
        }
        else if (code >= 0xd800 && code <= 0xdbff && i + 1 < text.length) {
            const next = text.charCodeAt(i + 1);
            if (next >= 0xdc00 && next <= 0xdfff) {
                charBytes = 4;
                charLen = 2;
            }
            else {
                charBytes = 3;
            }
        }
        else {
            charBytes = 3;
        }
        if (bytes + charBytes > maxBytes && i > start) {
            chunks.push(text.slice(start, i));
            start = i;
            bytes = 0;
        }
        bytes += charBytes;
        i += charLen;
    }
    if (start < text.length) {
        chunks.push(text.slice(start));
    }
    return chunks;
}
/**
 * UserProperties から一時メモを読み出す
 * @returns {{ text: string, updatedAt: string }} メモ本文と最終保存日時
 */
function readMemo_() {
    const props = props_();
    const count = Math.max(0, parseInt(props.getProperty(PROP_MEMO_COUNT) || '0', 10) || 0);
    let text = '';
    for (let i = 0; i < count; i++) {
        text += props.getProperty(PROP_MEMO_PREFIX + i) || '';
    }
    return {
        text: text,
        updatedAt: props.getProperty(PROP_MEMO_UPDATED) || ''
    };
}
/**
 * 一時メモをチャンク分割して UserProperties に保存する
 * @param {string} text - 保存するメモ本文
 * @returns {string} 最終保存日時（ISO文字列）
 */
function writeMemo_(text) {
    const props = props_();
    const oldCount = Math.max(0, parseInt(props.getProperty(PROP_MEMO_COUNT) || '0', 10) || 0);
    const chunks = text ? splitUtf8Chunks_(text, CHUNK_MAX_BYTES) : [];
    const updatedAt = new Date().toISOString();
    const payload = {};
    payload[PROP_MEMO_COUNT] = String(chunks.length);
    payload[PROP_MEMO_UPDATED] = updatedAt;
    for (let i = 0; i < chunks.length; i++) {
        payload[PROP_MEMO_PREFIX + i] = chunks[i];
    }
    // 第2引数 false で既存キー（settings / bookmarks 等）を保持したまま一括更新
    props.setProperties(payload, false);
    for (let i = chunks.length; i < oldCount; i++) {
        props.deleteProperty(PROP_MEMO_PREFIX + i);
    }
    return updatedAt;
}
/**
 * 日時文字列を Date オブジェクトへパースして検証する
 * @param {unknown} s - 日時文字列
 * @returns {Date} パース済み Date
 */
function parseDate_(s) {
    if (typeof s !== 'string' || !s.trim()) {
        throw userError_("日時の形式が不正です");
    }
    const d = new Date(s);
    if (isNaN(d.getTime())) {
        throw userError_("日時の形式が不正です");
    }
    return d;
}
/**
 * タスクリストID・タスクID などの識別子形式を検証する
 * @param {unknown} task_id - 検証対象ID
 * @param {string} label - エラー表示用の項目名
 */
function assertId_(task_id, label) {
    if (typeof task_id !== 'string' || !/^[A-Za-z0-9_\-@.]{1,256}$/.test(task_id)) {
        throw userError_(`${label}の形式が不正です`);
    }
}
/**
 * デフォルトカレンダーを取得する
 * @returns {GoogleAppsScript.Calendar.Calendar} デフォルトカレンダー
 */
function getCalendar_() {
    return CalendarApp.getDefaultCalendar();
}
/**
 * カレンダーID文字列を検証・正規化する
 * - 制御文字除去・前後空白トリム・URLエンコードされた `%` のデコードを行う
 * @param {unknown} value - 検証対象のカレンダーID
 * @returns {string} 正規化済みカレンダーID（不正な場合は空文字）
 */
function sanitizeCalendarId_(value) {
    if (typeof value !== 'string')
        return '';
    let cleaned = value.replace(/[\u0000-\u001F\u007F]/g, '').trim();
    if (!cleaned)
        return '';
    if (cleaned.indexOf('%') !== -1) {
        try {
            cleaned = decodeURIComponent(cleaned).replace(/[\u0000-\u001F\u007F]/g, '').trim();
        }
        catch (_e) {
            return '';
        }
    }
    if (!/^[A-Za-z0-9_\-.#+@]{1,256}$/.test(cleaned)) {
        return '';
    }
    return cleaned;
}
/**
 * UserProperties に保存された追加表示カレンダーID一覧を読み出す
 * @returns {string[]} 正規化・重複排除済みカレンダーID配列（最大 MAX_CALENDAR_IDS 件）
 */
function readCalendarIds_() {
    const raw = readJson_(PROP_CALENDAR_IDS, []);
    if (!Array.isArray(raw))
        return [];
    const seen = new Set();
    const result = [];
    for (let i = 0; i < raw.length; i++) {
        const cleaned = sanitizeCalendarId_(raw[i]);
        if (!cleaned)
            continue;
        const key = cleaned.toLowerCase();
        if (seen.has(key))
            continue;
        seen.add(key);
        result.push(cleaned);
        if (result.length >= MAX_CALENDAR_IDS)
            break;
    }
    return result;
}
/**
 * 追加表示カレンダーID一覧を UserProperties に保存する
 * @param {string[]} ids - 保存するカレンダーID配列
 */
function writeCalendarIds_(ids) {
    props_().setProperty(PROP_CALENDAR_IDS, JSON.stringify(ids));
}
/**
 * カレンダーカラー文字列を `#RRGGBB` 形式か検証する
 * @param {unknown} c - 検証対象のカラー文字列
 * @returns {string} 有効な `#RRGGBB` 文字列、または空文字
 */
function sanitizeHexColor_(c) {
    if (typeof c === 'string' && /^#[0-9A-Fa-f]{6}$/.test(c)) {
        return c;
    }
    return '';
}
/**
 * カレンダーIDからカレンダーを安全に取得する（失敗・未購読時は null）
 * @param {string} id - カレンダーID
 * @returns {GoogleAppsScript.Calendar.Calendar | null} カレンダーまたは null
 */
function getCalendarByIdSafe_(id) {
    try {
        return CalendarApp.getCalendarById(id) || null;
    }
    catch (_e) {
        return null;
    }
}
/**
 * Google カレンダーオブジェクトをクライアント返却用 CalendarSource に変換する
 * @param {GoogleAppsScript.Calendar.Calendar} cal - 対象カレンダー
 * @param {boolean} isDefault - デフォルトカレンダーかどうか
 * @returns {CalendarSource} カレンダー情報
 */
function toCalendarSource_(cal, isDefault) {
    const id = cal.getId();
    return {
        id: id,
        name: sanitizeString_(cal.getName(), 200) || id,
        color: sanitizeHexColor_(cal.getColor()),
        isDefault: isDefault,
        accessible: true
    };
}
/**
 * フォルダが本人の所有かつゴミ箱外であるかを判定する
 * @param {GoogleAppsScript.Drive.Folder} folder - 対象フォルダ
 * @param {string} email - 実行ユーザーのメールアドレス
 * @returns {boolean} 利用可能であれば true
 */
function isOwnedActiveFolder_(folder, email) {
    if (folder.isTrashed())
        return false;
    const owner = folder.getOwner();
    if (!owner)
        return false;
    return owner.getEmail().toLowerCase() === email.toLowerCase();
}
/**
 * 本人所有の QRコード保存先フォルダをマイドライブ直下から取得または作成する
 * @param {string} email - 実行ユーザーのメールアドレス
 * @returns {GoogleAppsScript.Drive.Folder} 保存先フォルダ
 */
function getOrCreateQrFolder_(email) {
    const props = props_();
    const savedId = props.getProperty(PROP_QR_FOLDER);
    if (savedId) {
        try {
            const existing = DriveApp.getFolderById(savedId);
            if (isOwnedActiveFolder_(existing, email)) {
                return existing;
            }
        }
        catch (_e) {
            // 削除済み・アクセス不可の場合は再検索へフォールバック
        }
    }
    const root = DriveApp.getRootFolder();
    const folders = root.getFoldersByName(QR_FOLDER_NAME);
    while (folders.hasNext()) {
        const candidate = folders.next();
        if (isOwnedActiveFolder_(candidate, email)) {
            props.setProperty(PROP_QR_FOLDER, candidate.getId());
            return candidate;
        }
    }
    const created = root.createFolder(QR_FOLDER_NAME);
    props.setProperty(PROP_QR_FOLDER, created.getId());
    return created;
}
/* ==========================================================================
 * 1. Webアプリケーション初期化・エントリーポイント
 * ========================================================================== */
/**
 * Webアプリケーションアクセス時の初期表示処理 (HTTP GET エントリーポイント)
 * @returns {GoogleAppsScript.HTML.HtmlOutput} レンダリングされたHTMLページ
 */
function doGet() {
    return HtmlService.createHtmlOutputFromFile('index')
        .setTitle("マイポータル")
        .addMetaTag('viewport', 'width=device-width, initial-scale=1')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}
/* ==========================================================================
 * 2. ユーザー情報・設定管理
 * ========================================================================== */
/**
 * 現在ログインしているユーザーのメールアドレスを取得する
 * @returns {string} ユーザーのメールアドレス
 */
function getUserEmail() {
    return getActiveEmail_();
}
/**
 * ユーザーの各種設定 (テーマ, ダークモード, カテゴリ並び順) を取得する
 * @param {unknown} [_clientEmail] - 互換用（サーバー側では無視し実行ユーザー本人を使用）
 * @returns {Object} 設定オブジェクト
 */
function getUserSettings(_clientEmail) {
    try {
        getActiveEmail_();
        const settings = readSettings_();
        return {
            theme: settings.theme,
            darkMode: settings.darkMode,
            categoryOrder: settings.categoryOrder,
            tabOrder: settings.tabOrder,
            hiddenTabs: settings.hiddenTabs
        };
    }
    catch (error) {
        console.error(error);
        return {
            theme: 'ocean',
            darkMode: false,
            categoryOrder: [],
            tabOrder: ALLOWED_TABS.slice(),
            hiddenTabs: []
        };
    }
}
/**
 * ユーザーの設定情報 (テーマ, ダークモード, カテゴリ並び順) を保存する
 * @param {unknown} _clientEmail - 互換用（無視）
 * @param {unknown} settings - 保存する設定オブジェクト
 * @returns {Object} { success: boolean, error?: string }
 */
function saveUserSettings(_clientEmail, settings) {
    try {
        getActiveEmail_();
        if (!settings || typeof settings !== 'object' || Array.isArray(settings)) {
            throw userError_("設定の形式が不正です");
        }
        const input = settings;
        return withUserLock_(() => {
            const current = readSettings_();
            if (typeof input['theme'] === 'string' && ALLOWED_THEMES.indexOf(input['theme']) !== -1) {
                current.theme = input['theme'];
            }
            if (typeof input['darkMode'] === 'boolean') {
                current.darkMode = input['darkMode'];
            }
            if (Array.isArray(input['categoryOrder'])) {
                current.categoryOrder = sanitizeCategoryOrder_(input['categoryOrder']);
            }
            if (Array.isArray(input['tabOrder'])) {
                current.tabOrder = sanitizeTabOrder_(input['tabOrder']);
            }
            if (Array.isArray(input['hiddenTabs'])) {
                current.hiddenTabs = sanitizeHiddenTabs_(input['hiddenTabs']);
            }
            writeSettings_(current);
            log_("設定", "ユーザー設定を変更しました");
            return { success: true };
        });
    }
    catch (error) {
        log_("設定", "ユーザー設定の変更に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/**
 * カテゴリの並び順を保存する
 * @param {unknown} _clientEmail - 互換用（無視）
 * @param {unknown} categoryOrder - カテゴリ名の並び順配列
 * @returns {Object} { success: boolean, error?: string }
 */
function saveCategoryOrder(_clientEmail, categoryOrder) {
    try {
        getActiveEmail_();
        return withUserLock_(() => {
            const current = readSettings_();
            current.categoryOrder = sanitizeCategoryOrder_(categoryOrder);
            writeSettings_(current);
            log_("カテゴリ", "カテゴリの並び順を更新しました");
            return { success: true };
        });
    }
    catch (error) {
        log_("カテゴリ", "カテゴリの並び順の更新に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/**
 * 統合タブウィジェットのタブ並び順と非表示タブを保存する
 * @param {unknown} tabOrder - タブ識別名の並び順配列
 * @param {unknown} hiddenTabs - 非表示にするタブ識別名の配列
 * @returns {Object} { success: boolean, tabOrder?: string[], hiddenTabs?: string[], error?: string }
 */
function saveTabLayout(tabOrder, hiddenTabs) {
    try {
        getActiveEmail_();
        if (!Array.isArray(tabOrder) || !Array.isArray(hiddenTabs)) {
            throw userError_("タブ設定の形式が不正です");
        }
        const order = sanitizeTabOrder_(tabOrder);
        const hidden = [];
        for (let i = 0; i < hiddenTabs.length; i++) {
            const v = hiddenTabs[i];
            if (typeof v === 'string' && ALLOWED_TABS.indexOf(v) !== -1 && hidden.indexOf(v) === -1) {
                hidden.push(v);
            }
        }
        if (hidden.length >= ALLOWED_TABS.length) {
            throw userError_("少なくとも1つのタブを表示してください");
        }
        return withUserLock_(() => {
            const current = readSettings_();
            current.tabOrder = order;
            current.hiddenTabs = hidden;
            writeSettings_(current);
            log_("タブ設定", "タブの並び順・表示設定を更新しました");
            return { success: true, tabOrder: order, hiddenTabs: hidden };
        });
    }
    catch (error) {
        log_("タブ設定", "タブの並び順・表示設定の更新に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/* ==========================================================================
 * 3. ブックマーク管理機能 (CRUD & 並び替え)
 * ========================================================================== */
/**
 * ユーザーの登録済みブックマーク一覧を取得する
 * @param {unknown} [_clientEmail] - 互換用（無視）
 * @returns {Array<Object>} ブックマーク配列 [{ index, title, url, category, icon, addedAt }]
 */
function getBookmarks(_clientEmail) {
    try {
        getActiveEmail_();
        const list = readBookmarks_();
        return list.map((bm, idx) => ({
            index: idx,
            title: bm.title,
            url: bm.url,
            category: bm.category,
            icon: bm.icon,
            addedAt: bm.addedAt
        }));
    }
    catch (error) {
        log_("ブックマーク", "ブックマーク一覧の取得に失敗しました");
        return [];
    }
}
/**
 * 新しいブックマークを追加する
 * @param {unknown} _clientEmail - 互換用（無視）
 * @param {unknown} title - タイトル
 * @param {unknown} url - リンク先URL
 * @param {unknown} category - カテゴリ名
 * @param {unknown} icon - Material Symbols アイコン名
 * @returns {Object} { success: boolean, error?: string }
 */
function addBookmark(_clientEmail, title, url, category, icon) {
    try {
        getActiveEmail_();
        return withUserLock_(() => {
            const bm = sanitizeBookmark_({
                title: title,
                url: url,
                category: category,
                icon: icon,
                addedAt: new Date().toISOString()
            });
            const list = readBookmarks_();
            list.push(bm);
            writeBookmarks_(list);
            log_("ブックマーク", "新しいブックマークを追加しました");
            return { success: true };
        });
    }
    catch (error) {
        log_("ブックマーク", "新しいブックマークの追加に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/**
 * 既存のブックマークを更新（編集）する
 * @param {unknown} _clientEmail - 互換用（無視）
 * @param {unknown} index - 更新対象のインデックス (0始まり)
 * @param {unknown} title - タイトル
 * @param {unknown} url - リンク先URL
 * @param {unknown} category - カテゴリ名
 * @param {unknown} icon - アイコン名
 * @returns {Object} { success: boolean, error?: string }
 */
function updateBookmark(_clientEmail, index, title, url, category, icon) {
    try {
        getActiveEmail_();
        return withUserLock_(() => {
            const list = readBookmarks_();
            if (typeof index !== 'number' || !Number.isInteger(index) || index < 0 || index >= list.length) {
                return { success: false, error: "指定されたブックマークが見つかりません" };
            }
            const existing = list[index];
            const updated = sanitizeBookmark_({
                title: title,
                url: url,
                category: category,
                icon: icon,
                addedAt: existing.addedAt
            });
            list[index] = updated;
            writeBookmarks_(list);
            log_("ブックマーク", "ブックマークを更新しました");
            return { success: true };
        });
    }
    catch (error) {
        log_("ブックマーク", "ブックマークの更新に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/**
 * ブックマークを削除する
 * @param {unknown} _clientEmail - 互換用（無視）
 * @param {unknown} index - 削除対象のインデックス (0始まり)
 * @returns {Object} { success: boolean, error?: string }
 */
function deleteBookmark(_clientEmail, index) {
    try {
        getActiveEmail_();
        return withUserLock_(() => {
            const list = readBookmarks_();
            if (typeof index !== 'number' || !Number.isInteger(index) || index < 0 || index >= list.length) {
                return { success: false, error: "指定されたブックマークが見つかりません" };
            }
            list.splice(index, 1);
            writeBookmarks_(list);
            log_("ブックマーク", "ブックマークを削除しました");
            return { success: true };
        });
    }
    catch (error) {
        log_("ブックマーク", "ブックマークの削除に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/**
 * 全ブックマークを並び順通りに一括上書き保存する (ドラッグ＆ドロップ並び替え用)
 * - 書き込み前に全件検証を行い、1件でも不正なら既存データを変更せず拒否する
 * @param {unknown} _clientEmail - 互換用（無視）
 * @param {unknown} bookmarks - 新しい順序に並んだブックマーク配列
 * @returns {Object} { success: boolean, error?: string }
 */
function saveAllBookmarks(_clientEmail, bookmarks) {
    try {
        getActiveEmail_();
        if (!Array.isArray(bookmarks)) {
            throw userError_('ブックマークの形式が不正です');
        }
        if (bookmarks.length > MAX_BOOKMARKS) {
            throw userError_(`ブックマークは最大${MAX_BOOKMARKS}件まで保存できます`);
        }
        // 書き込み前に全件をサニタイズ・検証
        const sanitized = [];
        for (let i = 0; i < bookmarks.length; i++) {
            sanitized.push(sanitizeBookmark_(bookmarks[i]));
        }
        return withUserLock_(() => {
            writeBookmarks_(sanitized);
            log_('ブックマーク', 'ブックマークの並び順を更新しました');
            return { success: true };
        });
    }
    catch (error) {
        log_('ブックマーク', 'ブックマークの並び替えに失敗しました');
        return { success: false, error: toClientError_(error) };
    }
}
/**
 * 互換用: インデックス配列に基づいてブックマークを並び替える
 * @param {unknown} _clientEmail - 互換用（無視）
 * @param {unknown} newOrder - 新しい並び順のインデックス配列
 * @returns {Object} { success: boolean, error?: string }
 */
function reorderBookmarks(_clientEmail, newOrder) {
    try {
        getActiveEmail_();
        if (!Array.isArray(newOrder)) {
            throw userError_("並び順の形式が不正です");
        }
        return withUserLock_(() => {
            const bookmarks = readBookmarks_();
            if (bookmarks.length === 0)
                return { success: true };
            const used = new Set();
            const reordered = [];
            for (let i = 0; i < newOrder.length; i++) {
                const idx = newOrder[i];
                if (typeof idx === 'number' && Number.isInteger(idx) && idx >= 0 && idx < bookmarks.length && !used.has(idx)) {
                    used.add(idx);
                    reordered.push(bookmarks[idx]);
                }
            }
            for (let i = 0; i < bookmarks.length; i++) {
                if (!used.has(i)) {
                    reordered.push(bookmarks[i]);
                }
            }
            writeBookmarks_(reordered);
            log_("ブックマーク", "ブックマークの並び順を更新しました");
            return { success: true };
        });
    }
    catch (error) {
        log_("ブックマーク", "ブックマークの並び替えに失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/* ==========================================================================
 * 4. Gmail 連携機能
 * ========================================================================== */
/**
 * Gmailの受信トレイから最新メッセージ (最大50件) を取得する
 * @returns {Array<Object>} メールメッセージ配列
 */
function getGmailMessages() {
    try {
        getActiveEmail_();
        const threads = GmailApp.getInboxThreads(0, 50);
        const messages = [];
        if (!threads || threads.length === 0) {
            return [];
        }
        for (const thread of threads) {
            const msgs = thread.getMessages();
            const latestMsg = msgs[msgs.length - 1];
            let snippet = (latestMsg === null || latestMsg === void 0 ? void 0 : latestMsg.getPlainBody()) || '';
            snippet = snippet.substring(0, 100);
            messages.push({
                id: latestMsg === null || latestMsg === void 0 ? void 0 : latestMsg.getId(),
                subject: latestMsg === null || latestMsg === void 0 ? void 0 : latestMsg.getSubject(),
                from: latestMsg === null || latestMsg === void 0 ? void 0 : latestMsg.getFrom(),
                date: latestMsg === null || latestMsg === void 0 ? void 0 : latestMsg.getDate().toISOString(),
                snippet: snippet,
                isUnread: thread.isUnread(),
                permalink: thread.getPermalink()
            });
        }
        return messages;
    }
    catch (error) {
        toClientError_(error);
        log_("メール", "メールの取得に失敗しました");
        return [];
    }
}
/* ==========================================================================
 * 5. Google カレンダー連携機能
 * ========================================================================== */
/**
 * 表示対象のカレンダー一覧（メイン + 登録済みカレンダーID）を取得する
 * @returns {Object} { success: boolean, calendars: CalendarSource[], error?: string }
 */
function getCalendarSources() {
    try {
        getActiveEmail_();
        const calendars = [];
        const defaultCal = getCalendar_();
        const defaultIdLower = defaultCal ? defaultCal.getId().toLowerCase() : '';
        if (defaultCal) {
            calendars.push(toCalendarSource_(defaultCal, true));
        }
        const extraIds = readCalendarIds_();
        for (const id of extraIds) {
            if (defaultIdLower && id.toLowerCase() === defaultIdLower)
                continue;
            const cal = getCalendarByIdSafe_(id);
            if (cal) {
                calendars.push(toCalendarSource_(cal, false));
            }
            else {
                calendars.push({
                    id: id,
                    name: id,
                    color: '',
                    isDefault: false,
                    accessible: false
                });
            }
        }
        return { success: true, calendars: calendars };
    }
    catch (error) {
        log_("カレンダー", "カレンダー一覧の取得に失敗しました");
        return { success: false, calendars: [], error: toClientError_(error) };
    }
}
/**
 * 指定週 (7日間) のGoogleカレンダーイベントを取得する（メイン + 登録済みカレンダーID）
 * @param {unknown} weekOffset - 今週を基準とした週オフセット (0:今週, -1:前週, 1:次週)
 * @returns {Array<Object>} イベントオブジェクト配列（各要素に calendarId, calendarName, calendarColor, isDefaultCalendar, readOnly を含む）
 */
function getCalendarEvents(weekOffset) {
    try {
        getActiveEmail_();
        const defaultCal = getCalendar_();
        const defaultIdLower = defaultCal ? defaultCal.getId().toLowerCase() : '';
        const sources = [];
        if (defaultCal) {
            sources.push({ cal: defaultCal, isDefault: true });
        }
        const extraIds = readCalendarIds_();
        for (const id of extraIds) {
            if (defaultIdLower && id.toLowerCase() === defaultIdLower)
                continue;
            const cal = getCalendarByIdSafe_(id);
            if (!cal) {
                log_("カレンダー", "登録済みカレンダーにアクセスできませんでした");
                continue;
            }
            sources.push({ cal: cal, isDefault: false });
        }
        if (sources.length === 0)
            return [];
        const num = Number(weekOffset);
        const offset = Number.isFinite(num) ? Math.max(-520, Math.min(520, Math.trunc(num))) : 0;
        const startDate = new Date();
        startDate.setHours(0, 0, 0, 0);
        startDate.setDate(startDate.getDate() + (offset * 7));
        const endDate = new Date(startDate.getTime() + (7 * 24 * 60 * 60 * 1000));
        const result = [];
        const seen = new Set();
        for (const source of sources) {
            let calendarId = '';
            let calendarName = '';
            let calendarColor = '';
            let events = [];
            try {
                calendarId = source.cal.getId();
                calendarName = sanitizeString_(source.cal.getName(), 200) || calendarId;
                calendarColor = sanitizeHexColor_(source.cal.getColor());
                events = source.cal.getEvents(startDate, endDate);
            }
            catch (calErr) {
                console.error(calErr);
                log_("カレンダー", "カレンダーの予定取得に失敗しました");
                continue;
            }
            if (!events || events.length === 0)
                continue;
            for (const event of events) {
                const isAllDay = event.isAllDayEvent();
                const startTimeISO = event.getStartTime().toISOString();
                const dedupeKey = `${event.getId()}|${startTimeISO}`;
                if (seen.has(dedupeKey))
                    continue;
                seen.add(dedupeKey);
                let endTimeISO = event.getEndTime().toISOString();
                // 終日イベントの endTime は翌日 00:00:00 (exclusive) のため 1 秒減算して補正
                if (isAllDay) {
                    const adjustedEnd = new Date(event.getEndTime().getTime() - 1000);
                    endTimeISO = adjustedEnd.toISOString();
                }
                result.push({
                    id: event.getId(),
                    title: event.getTitle(),
                    startTime: startTimeISO,
                    endTime: endTimeISO,
                    description: event.getDescription() || '',
                    location: event.getLocation() || '',
                    isAllDay: isAllDay,
                    color: event.getColor() || '',
                    calendarId: calendarId,
                    calendarName: calendarName,
                    calendarColor: calendarColor,
                    isDefaultCalendar: source.isDefault,
                    readOnly: !source.isDefault
                });
            }
        }
        return result;
    }
    catch (error) {
        toClientError_(error);
        log_("カレンダー", "カレンダーの取得に失敗しました");
        return [];
    }
}
/**
 * 表示対象のカレンダーIDを追加登録する
 * @param {unknown} calendarId - 登録するカレンダーID
 * @returns {Object} { success: boolean, calendar?: CalendarSource, error?: string }
 */
function addCalendarId(calendarId) {
    try {
        getActiveEmail_();
        const id = sanitizeCalendarId_(calendarId);
        if (!id) {
            throw userError_("カレンダーIDの形式が不正です");
        }
        const defaultCal = getCalendar_();
        if (defaultCal && id.toLowerCase() === defaultCal.getId().toLowerCase()) {
            throw userError_("メインカレンダーは既に表示されています");
        }
        const cal = getCalendarByIdSafe_(id);
        if (!cal) {
            throw userError_("カレンダーが見つからないか、アクセス権限がありません。Googleカレンダー側で対象のカレンダーを追加（購読）してから再度お試しください");
        }
        return withUserLock_(() => {
            const ids = readCalendarIds_();
            const canonical = sanitizeCalendarId_(cal.getId()) || id;
            const idLower = id.toLowerCase();
            const canonicalLower = canonical.toLowerCase();
            if (ids.some((existing) => {
                const exLower = existing.toLowerCase();
                return exLower === idLower || exLower === canonicalLower;
            })) {
                throw userError_("このカレンダーは既に登録されています");
            }
            if (ids.length >= MAX_CALENDAR_IDS) {
                throw userError_(`カレンダーは最大${MAX_CALENDAR_IDS}件まで登録できます`);
            }
            ids.push(canonical);
            writeCalendarIds_(ids);
            log_("カレンダー", "表示カレンダーを追加しました");
            return { success: true, calendar: toCalendarSource_(cal, false) };
        });
    }
    catch (error) {
        log_("カレンダー", "表示カレンダーの追加に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/**
 * 登録済みの追加カレンダーIDを削除する
 * @param {unknown} calendarId - 削除するカレンダーID
 * @returns {Object} { success: boolean, error?: string }
 */
function removeCalendarId(calendarId) {
    try {
        getActiveEmail_();
        if (typeof calendarId !== 'string') {
            throw userError_("カレンダーIDの形式が不正です");
        }
        const target = calendarId.trim();
        if (target.length < 1 || target.length > MAX_CALENDAR_ID_LEN) {
            throw userError_("カレンダーIDの形式が不正です");
        }
        return withUserLock_(() => {
            const ids = readCalendarIds_();
            const targetLower = target.toLowerCase();
            const filtered = ids.filter((existing) => existing.toLowerCase() !== targetLower);
            if (filtered.length === ids.length) {
                return { success: false, error: "登録されていないカレンダーです" };
            }
            writeCalendarIds_(filtered);
            log_("カレンダー", "表示カレンダーを削除しました");
            return { success: true };
        });
    }
    catch (error) {
        log_("カレンダー", "表示カレンダーの削除に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/**
 * Googleカレンダーに予定を新規追加する (終日/時間指定対応)
 * @param {unknown} title - 予定のタイトル
 * @param {unknown} startTime - 開始日時 (ISO文字列)
 * @param {unknown} endTime - 終了日時 (ISO文字列)
 * @param {unknown} description - 予定の説明・詳細
 * @param {unknown} color - Googleカレンダーのカラー番号 (1〜11)
 * @param {unknown} isAllDay - 終日イベントフラグ
 * @param {unknown} [location] - 予定の場所
 * @returns {Object} { success: boolean, id?: string, error?: string }
 */
function addCalendarEvent(title, startTime, endTime, description, color, isAllDay, location) {
    try {
        getActiveEmail_();
        const safeTitle = sanitizeString_(title, 500);
        if (!safeTitle) {
            throw userError_("タイトルを入力してください");
        }
        const safeDesc = sanitizeMultilineString_(description, 8000);
        const safeLocation = sanitizeString_(location, 500);
        const start = parseDate_(startTime);
        const end = parseDate_(endTime);
        if (start.getTime() > end.getTime()) {
            throw userError_("終了日時は開始日時以降を指定してください");
        }
        const calendar = getCalendar_();
        const options = { description: safeDesc, location: safeLocation };
        let event;
        if (isAllDay === true) {
            const startDate = new Date(start.getFullYear(), start.getMonth(), start.getDate());
            const endDate = new Date(end.getFullYear(), end.getMonth(), end.getDate());
            if (startDate.getTime() === endDate.getTime()) {
                event = calendar.createAllDayEvent(safeTitle, startDate, options);
            }
            else {
                const nextDayOfEnd = new Date(endDate.getTime() + (24 * 60 * 60 * 1000));
                event = calendar.createAllDayEvent(safeTitle, startDate, nextDayOfEnd, options);
            }
        }
        else {
            event = calendar.createEvent(safeTitle, start, end, options);
        }
        if (color !== undefined && color !== null && color !== '') {
            try {
                const colorVal = parseInt(String(color), 10);
                if (!isNaN(colorVal) && colorVal >= 1 && colorVal <= 11) {
                    event.setColor(colorVal.toString());
                }
            }
            catch (_colorErr) {
                log_("カレンダー", "カレンダー予定にカラーを設定できませんでした");
            }
        }
        log_("カレンダー", "カレンダー予定を追加しました");
        return { success: true, id: event.getId() };
    }
    catch (error) {
        log_("カレンダー", "カレンダー予定の追加に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/**
 * Googleカレンダーから予定を削除する
 * @param {unknown} eventId - 削除対象のイベントID
 * @returns {Object} { success: boolean, message?: string }
 */
function deleteCalendarEvent(eventId) {
    try {
        getActiveEmail_();
        if (typeof eventId !== 'string' || eventId.length < 1 || eventId.length > 1024) {
            throw userError_("イベントIDが不正です");
        }
        const calendar = getCalendar_();
        const event = calendar.getEventById(eventId);
        if (event) {
            event.deleteEvent();
            log_("カレンダー", "カレンダー予定を削除しました");
            return { success: true };
        }
        else {
            return { success: false, message: "イベントが見つかりませんでした" };
        }
    }
    catch (error) {
        log_("カレンダー", "カレンダー予定の削除に失敗しました");
        return { success: false, message: toClientError_(error) };
    }
}
/**
 * Googleカレンダーの既存予定を更新（編集）する
 * @param {unknown} eventId - 更新対象のイベントID
 * @param {unknown} title - タイトル
 * @param {unknown} startTime - 開始日時 (ISO文字列)
 * @param {unknown} endTime - 終了日時 (ISO文字列)
 * @param {unknown} description - 説明
 * @param {unknown} color - カラー番号 (1〜11)
 * @param {unknown} isAllDay - 終日フラグ
 * @param {unknown} [location] - 場所
 * @returns {Object} { success: boolean, error?: string, message?: string }
 */
function updateCalendarEvent(eventId, title, startTime, endTime, description, color, isAllDay, location) {
    try {
        getActiveEmail_();
        if (typeof eventId !== 'string' || eventId.length < 1 || eventId.length > 1024) {
            throw userError_("イベントIDが不正です");
        }
        const safeTitle = sanitizeString_(title, 500);
        if (!safeTitle) {
            throw userError_("タイトルを入力してください");
        }
        const safeDesc = sanitizeMultilineString_(description, 8000);
        const safeLocation = sanitizeString_(location, 500);
        const start = parseDate_(startTime);
        const end = parseDate_(endTime);
        if (start.getTime() > end.getTime()) {
            throw userError_("終了日時は開始日時以降を指定してください");
        }
        const calendar = getCalendar_();
        const event = calendar.getEventById(eventId);
        if (!event) {
            return { success: false, message: "イベントが見つかりませんでした" };
        }
        event.setTitle(safeTitle);
        event.setDescription(safeDesc);
        event.setLocation(safeLocation);
        if (isAllDay === true) {
            const startDate = new Date(start.getFullYear(), start.getMonth(), start.getDate());
            const endDate = new Date(end.getFullYear(), end.getMonth(), end.getDate());
            if (startDate.getTime() === endDate.getTime()) {
                event.setAllDayDate(startDate);
            }
            else {
                const nextDayOfEnd = new Date(endDate.getTime() + (24 * 60 * 60 * 1000));
                event.setAllDayDates(startDate, nextDayOfEnd);
            }
        }
        else {
            event.setTime(start, end);
        }
        if (color !== undefined && color !== null && color !== '') {
            try {
                const colorVal = parseInt(String(color), 10);
                if (!isNaN(colorVal) && colorVal >= 1 && colorVal <= 11) {
                    event.setColor(colorVal.toString());
                }
            }
            catch (_colorErr) {
                log_("カレンダー", "カレンダー予定にカラーを設定できませんでした");
            }
        }
        log_("カレンダー", "カレンダー予定を更新しました");
        return { success: true };
    }
    catch (error) {
        log_("カレンダー", "カレンダー予定の更新に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/* ==========================================================================
 * 6. Google Tasks 連携機能
 * ========================================================================== */
/**
 * Google Tasksの全タスクリストと、各リストに属するタスクを取得する
 * @returns {Array<Object>|Object} タスクリスト一覧、またはエラーオブジェクト
 */
function getTasks() {
    var _a;
    try {
        getActiveEmail_();
        const taskLists = Tasks === null || Tasks === void 0 ? void 0 : Tasks.Tasklists.list({ maxResults: 100 });
        if (!(taskLists === null || taskLists === void 0 ? void 0 : taskLists.items)) {
            return [];
        }
        let defaultListId = '';
        try {
            defaultListId = ((_a = Tasks === null || Tasks === void 0 ? void 0 : Tasks.Tasklists.get('@default')) === null || _a === void 0 ? void 0 : _a.id) || '';
        }
        catch (_e) {
            defaultListId = '';
        }
        const result = [];
        for (const list of taskLists.items) {
            const listId = list.id;
            const tasks = [];
            let pageToken = undefined;
            do {
                const tasksResult = Tasks === null || Tasks === void 0 ? void 0 : Tasks.Tasks.list(listId || '', {
                    showCompleted: true,
                    showHidden: true,
                    maxResults: 100,
                    pageToken: pageToken
                });
                if (tasksResult === null || tasksResult === void 0 ? void 0 : tasksResult.items) {
                    for (const task of tasksResult.items) {
                        tasks.push({
                            id: task.id,
                            title: task.title || '',
                            notes: task.notes || '',
                            due: task.due ? new Date(task.due).toISOString() : null,
                            status: task.status,
                            completed: task.status === 'completed'
                        });
                    }
                }
                pageToken = tasksResult === null || tasksResult === void 0 ? void 0 : tasksResult.nextPageToken;
            } while (pageToken);
            result.push({
                listId: listId,
                listTitle: list.title,
                isDefault: !!defaultListId && listId === defaultListId,
                tasks: tasks
            });
        }
        return result;
    }
    catch (error) {
        log_("タスク", "タスクリストの取得に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/**
 * Google Tasksに新しいタスクを追加する
 * @param {unknown} taskListId - 対象のタスクリストID
 * @param {unknown} title - タスクのタイトル
 * @param {unknown} notes - メモ・詳細
 * @param {unknown} dueDate - 期限日時 (ISO文字列)
 * @returns {Object} { success: boolean, id?: string, error?: string }
 */
function addTask(taskListId, title, notes, dueDate) {
    try {
        getActiveEmail_();
        assertId_(taskListId, "タスクリストID");
        const safeTitle = sanitizeString_(title, 1024);
        if (!safeTitle) {
            throw userError_("タスク名を入力してください");
        }
        const safeNotes = sanitizeMultilineString_(notes, 8192);
        const newTask = {
            title: safeTitle,
            notes: safeNotes
        };
        if (dueDate !== undefined && dueDate !== null && dueDate !== '') {
            newTask.due = parseDate_(dueDate).toISOString();
        }
        const task = Tasks === null || Tasks === void 0 ? void 0 : Tasks.Tasks.insert(newTask, taskListId);
        log_("タスク", "新しいタスクを追加しました");
        return { success: true, id: task === null || task === void 0 ? void 0 : task.id };
    }
    catch (error) {
        log_("タスク", "タスクの追加に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/**
 * Google Tasksのタスクを削除する
 * @param {unknown} taskListId - 対象のタスクリストID
 * @param {unknown} taskId - 削除するタスクのID
 * @returns {Object} { success: boolean, error?: string }
 */
function deleteTask(taskListId, taskId) {
    try {
        getActiveEmail_();
        assertId_(taskListId, "タスクリストID");
        assertId_(taskId, "タスクID");
        Tasks === null || Tasks === void 0 ? void 0 : Tasks.Tasks.remove(taskListId, taskId);
        log_("タスク", "タスクを削除しました");
        return { success: true };
    }
    catch (error) {
        log_("タスク", "タスクの削除に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/**
 * Google Tasksのタスクを完了済みに更新する
 * @param {unknown} taskListId - 対象のタスクリストID
 * @param {unknown} taskId - 完了にするタスクのID
 * @returns {Object} { success: boolean, error?: string }
 */
function completeTask(taskListId, taskId) {
    try {
        getActiveEmail_();
        assertId_(taskListId, "タスクリストID");
        assertId_(taskId, "タスクID");
        const task = Tasks === null || Tasks === void 0 ? void 0 : Tasks.Tasks.get(taskListId, taskId);
        if (!task) {
            return { success: false, error: "タスクが見つかりませんでした" };
        }
        task.status = 'completed';
        Tasks === null || Tasks === void 0 ? void 0 : Tasks.Tasks.patch(task, taskListId, taskId);
        log_("タスク", "タスクを完了しました");
        return { success: true };
    }
    catch (error) {
        log_("タスク", "タスクの完了に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/**
 * Google Tasksのタスクを更新する (リスト間移動もサポート)
 * @param {unknown} taskListId - 現在のタスクリストID
 * @param {unknown} taskId - 更新対象のタスクID
 * @param {unknown} title - タイトル
 * @param {unknown} notes - メモ
 * @param {unknown} dueDate - 期限日時 (ISO文字列またはnull)
 * @param {unknown} [newTaskListId] - 移動先タスクリストID
 * @returns {Object} { success: boolean, id?: string, error?: string }
 */
function updateTask(taskListId, taskId, title, notes, dueDate, newTaskListId) {
    try {
        getActiveEmail_();
        assertId_(taskListId, "タスクリストID");
        assertId_(taskId, "タスクID");
        let targetListId = taskListId;
        if (newTaskListId !== undefined && newTaskListId !== null && newTaskListId !== '') {
            assertId_(newTaskListId, "移動先タスクリストID");
            targetListId = newTaskListId;
        }
        if (targetListId !== taskListId) {
            const originalTask = Tasks === null || Tasks === void 0 ? void 0 : Tasks.Tasks.get(taskListId, taskId);
            if (!originalTask) {
                return { success: false, error: "タスクが見つかりませんでした" };
            }
            const safeTitle = title !== undefined ? sanitizeString_(title, 1024) : (originalTask.title || '');
            const safeNotes = notes !== undefined ? sanitizeMultilineString_(notes, 8192) : (originalTask.notes || '');
            const newTask = {
                title: safeTitle,
                notes: safeNotes,
                status: originalTask.status || 'needsAction'
            };
            if (dueDate !== undefined && dueDate !== null && dueDate !== '') {
                newTask.due = parseDate_(dueDate).toISOString();
            }
            else if (dueDate === undefined && originalTask.due) {
                newTask.due = originalTask.due;
            }
            const inserted = Tasks === null || Tasks === void 0 ? void 0 : Tasks.Tasks.insert(newTask, targetListId);
            if (!(inserted === null || inserted === void 0 ? void 0 : inserted.id)) {
                return { success: false, error: "タスクの移動に失敗しました" };
            }
            Tasks === null || Tasks === void 0 ? void 0 : Tasks.Tasks.remove(taskListId, taskId);
            log_("タスク", "タスクを更新・移動しました");
            return { success: true, id: inserted.id };
        }
        else {
            const safeTitle = sanitizeString_(title, 1024);
            const safeNotes = sanitizeMultilineString_(notes, 8192);
            const taskPatch = {
                title: safeTitle,
                notes: safeNotes,
                due: (dueDate !== undefined && dueDate !== null && dueDate !== '')
                    ? parseDate_(dueDate).toISOString()
                    : null
            };
            const updated = Tasks === null || Tasks === void 0 ? void 0 : Tasks.Tasks.patch(taskPatch, taskListId, taskId);
            log_("タスク", "タスクを更新しました");
            return { success: true, id: updated === null || updated === void 0 ? void 0 : updated.id };
        }
    }
    catch (error) {
        log_("タスク", "タスクの更新に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/**
 * Google Tasksに新しいタスクリストを作成する
 * @param {unknown} title - タスクリスト名
 * @returns {Object} { success: boolean, id?: string, error?: string }
 */
function addTaskList(title) {
    try {
        getActiveEmail_();
        const trimmed = sanitizeString_(title, 100);
        if (!trimmed) {
            return { success: false, error: "リスト名を入力してください" };
        }
        const created = Tasks === null || Tasks === void 0 ? void 0 : Tasks.Tasklists.insert({ title: trimmed });
        log_("タスク", "タスクリストを作成しました");
        return { success: true, id: created === null || created === void 0 ? void 0 : created.id };
    }
    catch (error) {
        log_("タスク", "タスクリストの作成に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/**
 * Google Tasksのタスクリスト名を変更する
 * @param {unknown} taskListId - 対象のタスクリストID
 * @param {unknown} title - 新しいタスクリスト名
 * @returns {Object} { success: boolean, id?: string, error?: string }
 */
function updateTaskList(taskListId, title) {
    try {
        getActiveEmail_();
        assertId_(taskListId, "タスクリストID");
        const trimmed = sanitizeString_(title, 100);
        if (!trimmed) {
            return { success: false, error: "リスト名を入力してください" };
        }
        const updated = Tasks === null || Tasks === void 0 ? void 0 : Tasks.Tasklists.patch({ title: trimmed }, taskListId);
        log_("タスク", "タスクリストの名前を変更しました");
        return { success: true, id: updated === null || updated === void 0 ? void 0 : updated.id };
    }
    catch (error) {
        log_("タスク", "タスクリストの名前変更に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/**
 * Google Tasksのタスクリストを削除する（デフォルトリストは削除不可）
 * @param {unknown} taskListId - 削除するタスクリストID
 * @returns {Object} { success: boolean, error?: string }
 */
function deleteTaskList(taskListId) {
    try {
        getActiveEmail_();
        assertId_(taskListId, "タスクリストID");
        const defaultList = Tasks === null || Tasks === void 0 ? void 0 : Tasks.Tasklists.get('@default');
        if ((defaultList === null || defaultList === void 0 ? void 0 : defaultList.id) && defaultList.id === taskListId) {
            return { success: false, error: "デフォルトのタスクリストは削除できません" };
        }
        Tasks === null || Tasks === void 0 ? void 0 : Tasks.Tasklists.remove(taskListId);
        log_("タスク", "タスクリストを削除しました");
        return { success: true };
    }
    catch (error) {
        log_("タスク", "タスクリストの削除に失敗しました");
        return { success: false, error: toClientError_(error) };
    }
}
/* ==========================================================================
 * 7. QRコード画像 Google Drive 保存機能
 * ========================================================================== */
/**
 * クライアント側で生成されたQRコード画像を本人の Google Drive に保存する
 * - マイドライブ直下の本人所有フォルダ「マイポータル - QRコード」に格納する
 * - ファイル名はサーバー側で安全に生成する
 *
 * @param {unknown} _clientEmail - 互換用（無視）
 * @param {unknown} base64Data - Base64エンコードされた画像データ文字列
 * @param {unknown} _fileName - 互換用（無視。サーバー側で生成）
 * @param {unknown} mimeType - MIMEタイプ ('image/png', 'image/jpeg', 'image/svg+xml')
 * @returns {Object} { success: boolean, url?: string, fileName?: string, error?: string }
 */
function saveQRCodeToDrive(_clientEmail, base64Data, _fileName, mimeType) {
    try {
        const email = getActiveEmail_();
        if (typeof mimeType !== 'string' || !Object.prototype.hasOwnProperty.call(QR_MIME_EXT, mimeType)) {
            throw userError_("許可されていないファイル形式です");
        }
        const ext = QR_MIME_EXT[mimeType];
        if (typeof base64Data !== 'string' ||
            base64Data.length === 0 ||
            base64Data.length > QR_MAX_BASE64_LEN ||
            !/^[A-Za-z0-9+/]+={0,2}$/.test(base64Data)) {
            throw userError_("画像データが不正です");
        }
        const decoded = Utilities.base64Decode(base64Data);
        if (mimeType === 'image/svg+xml') {
            const svgText = Utilities.newBlob(decoded).getDataAsString();
            if (/<script|\son[a-z]+\s*=|javascript:/i.test(svgText)) {
                throw userError_("不正なSVGデータです");
            }
        }
        const safeFileName = 'qr_' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss') + ext;
        return withUserLock_(() => {
            const folder = getOrCreateQrFolder_(email);
            const blob = Utilities.newBlob(decoded, mimeType, safeFileName);
            const file = folder.createFile(blob);
            file.setDescription("マイポータルから生成されたQRコード");
            log_("QRコード", "QRコードをGoogle Driveに保存しました");
            return {
                success: true,
                url: file.getUrl(),
                fileName: safeFileName
            };
        });
    }
    catch (error) {
        log_("QRコード", "QRコードの保存に失敗しました");
        return {
            success: false,
            error: toClientError_(error)
        };
    }
}
/* ==========================================================================
 * 8. 一時メモ機能
 * ========================================================================== */
/**
 * ユーザーの一時メモを取得する
 * @returns {Object} { success: boolean, text?: string, updatedAt?: string, error?: string }
 */
function getMemo() {
    try {
        getActiveEmail_();
        const memo = readMemo_();
        return {
            success: true,
            text: memo.text,
            updatedAt: memo.updatedAt
        };
    }
    catch (error) {
        log_("メモ", "メモの取得に失敗しました");
        return {
            success: false,
            error: toClientError_(error)
        };
    }
}
/**
 * ユーザーの一時メモを保存する
 * @param {unknown} text - 保存するメモ本文（最大10,000文字）
 * @returns {Object} { success: boolean, updatedAt?: string, error?: string }
 */
function saveMemo(text) {
    try {
        getActiveEmail_();
        if (typeof text !== 'string') {
            throw userError_("メモの形式が不正です");
        }
        const normalized = text.replace(/\r\n?/g, '\n');
        if (normalized.length > MAX_MEMO_CHARS) {
            throw userError_(`メモは最大${MAX_MEMO_CHARS}文字まで保存できます`);
        }
        const cleaned = sanitizeMultilineString_(normalized, MAX_MEMO_CHARS);
        return withUserLock_(() => {
            const updatedAt = writeMemo_(cleaned);
            log_("メモ", "メモを保存しました");
            return {
                success: true,
                updatedAt: updatedAt
            };
        });
    }
    catch (error) {
        log_("メモ", "メモの保存に失敗しました");
        return {
            success: false,
            error: toClientError_(error)
        };
    }
}
