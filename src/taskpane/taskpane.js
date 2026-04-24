/**
 * Disney Markup Scheduler - Taskpane Script
 *
 * このスクリプトは、Disneyの Aulani リゾートの Markup Change 通知メールから
 * 自動的にOutlookカレンダーイベントを作成します。
 *
 * 主な機能：
 * - メール件名からAulani ID、日付、時刻を抽出
 * - メール本文からセール名を抽出
 * - 抽出した情報を使って定型のカレンダーイベントを作成
 */

/* global Office */

// 定数定義
const MESSAGE_DISPLAY_DURATION = 5000; // メッセージ表示時間（ミリ秒）
const DEFAULT_START_TIME = '09:00';
const DEFAULT_END_TIME = '10:00';

// 必須出席者リスト
const REQUIRED_ATTENDEES = [
    'uko.a.naito@rakuten.com',
    'risako.homma@rakuten.com',
    'hikari.wakaki@rakuten.com'
];

// Office.js の初期化
Office.onReady(function(info) {
    if (info.host === Office.HostType.Outlook) {
        document.getElementById('create-event-button').onclick = createEventFromEmail;
    }
});

/**
 * メールから情報を抽出してOutlookカレンダーイベントを作成する
 *
 * 処理の流れ：
 * 1. 選択されたメールアイテムを取得
 * 2. 件名から Aulani ID、日付、時刻を抽出
 * 3. 本文からセール名を抽出
 * 4. 抽出した情報を使ってイベント作成フォームを表示
 */
async function createEventFromEmail() {
    const messageDiv = document.getElementById('message');
    messageDiv.textContent = '処理中...';
    messageDiv.style.color = 'black';

    try {
        // 1. 現在選択されているメールアイテムを取得
        const item = Office.context.mailbox.item;

        if (!item || item.itemType !== Office.MailboxEnums.ItemType.Message) {
            setMessage('エラー: メールが選択されていません。', 'red');
            return;
        }

        // 2. 件名から情報を抽出
        const subject = item.subject;

        // Aulani ID を抽出（例: "Aulani (123, 456)"）
        const aulaniIdsMatch = subject.match(/Aulani \((\d+), (\d+)\)/);
        const aulaniIds = aulaniIdsMatch
            ? `${aulaniIdsMatch[1]}, ${aulaniIdsMatch[2]}`
            : '不明';

        // 日付を抽出（例: "for 2025-06-25"）
        const dateMatch = subject.match(/for (\d{4}-\d{2}-\d{2})/);
        let eventDate = new Date();
        if (dateMatch) {
            const [year, month, day] = dateMatch[1].split('-').map(Number);
            eventDate = new Date(year, month - 1, day);
        }

        // 時刻を抽出（例: "09:00 - 10:00"）
        const timeMatch = subject.match(/(\d{2}:\d{2}) - (\d{2}:\d{2})/);
        const startTime = timeMatch ? timeMatch[1] : DEFAULT_START_TIME;
        const endTime = timeMatch ? timeMatch[2] : DEFAULT_END_TIME;

        // イベントの開始・終了日時を作成
        const startDateTime = createDateTime(eventDate, startTime);
        const endDateTime = createDateTime(eventDate, endTime);

        // 3. メール本文からセール名・変更期限日を抽出
        const saleName = await extractSaleName(item);
        const changeUntilDate = await extractChangeUntilDate(item);

        // 4. イベント本文を作成（HTML形式）
        const bodyContent = createEventBody(startDateTime, startTime, endTime, aulaniIds, saleName, changeUntilDate);

        // 5. Outlookカレンダーイベント作成フォームを表示
        Office.context.mailbox.displayNewAppointmentForm({
            requiredAttendees: REQUIRED_ATTENDEES,
            subject: `【Dinsey】Markup Change ${startTime} - ${endTime}`,
            start: startDateTime,
            end: endDateTime,
            body: bodyContent,
            location: '',
        });

        messageDiv.textContent = 'イベント作成フォームを開きました。';
        messageDiv.style.color = 'green';

    } catch (error) {
        messageDiv.textContent = `エラーが発生しました: ${error.message}`;
        messageDiv.style.color = 'red';
        console.error(error);
    }
}

/**
 * 日付と時刻文字列からDateオブジェクトを作成する
 * @param {Date} date - 基準日
 * @param {string} time - 時刻文字列（例: "09:00"）
 * @returns {Date} 日時オブジェクト
 */
function createDateTime(date, time) {
    const [hours, minutes] = time.split(':').map(Number);
    return new Date(date.getFullYear(), date.getMonth(), date.getDate(), hours, minutes);
}

/**
 * メール本文からセール名を抽出する
 * @param {Office.Item} item - メールアイテム
 * @returns {Promise<string>} セール名
 */
async function extractSaleName(item) {
    return new Promise((resolve, reject) => {
        item.body.getAsync(Office.CoercionType.Html, (asyncResult) => {
            if (asyncResult.status === Office.AsyncResultStatus.Succeeded) {
                const bodyHtml = asyncResult.value;

                // HTMLエンコードされた形式を試す（&lt;と&gt;）
                const encodedMatch = bodyHtml.match(/&lt;(.+?)&gt;/);
                if (encodedMatch && encodedMatch[1]) {
                    resolve(encodedMatch[1].trim());
                    return;
                }

                // 通常のHTML形式を試す（<と>）
                const rawMatch = bodyHtml.match(/<(.+?)>/);
                if (rawMatch && rawMatch[1]) {
                    resolve(rawMatch[1].trim());
                    return;
                }

                // 見つからない場合は空文字列
                resolve('');
            } else {
                console.error("Failed to get item body: " + asyncResult.error.message);
                setMessage('エラー: メール本文の取得に失敗しました。', 'red');
                reject(asyncResult.error);
            }
        });
    });
}

/**
 * メール本文から "please change until MM/DD/YYYY" の日付を抽出する
 * @param {Office.Item} item - メールアイテム
 * @returns {Promise<string>} 日付文字列（例: "2027/4/30"）、見つからない場合は空文字列
 */
async function extractChangeUntilDate(item) {
    return new Promise((resolve) => {
        item.body.getAsync(Office.CoercionType.Html, (asyncResult) => {
            if (asyncResult.status === Office.AsyncResultStatus.Succeeded) {
                const bodyHtml = asyncResult.value;
                const plainText = bodyHtml
                    .replace(/<[^>]*>/g, ' ')
                    .replace(/&nbsp;/g, ' ')
                    .replace(/&amp;/g, '&')
                    .replace(/\s+/g, ' ');
                // スペースが混入した日付にも対応（例: "04 /3 0 /202 7"）
                const match = plainText.match(/please\s+change\s+until\s+([\d\s]{1,4})\/([\d\s]{1,4})\/([\d\s]{4,6})/i);
                if (match) {
                    const month = parseInt(match[1].replace(/\s/g, ''), 10);
                    const day = parseInt(match[2].replace(/\s/g, ''), 10);
                    const year = match[3].replace(/\s/g, '');
                    resolve(`${year}/${month}/${day}`);
                } else {
                    resolve('');
                }
            } else {
                resolve('DEBUG:BODY_ERROR');
            }
        });
    });
}

/**
 * カレンダーイベントの本文（HTML形式）を作成する
 * @param {Date} startDateTime - 開始日時
 * @param {string} startTime - 開始時刻文字列
 * @param {string} endTime - 終了時刻文字列
 * @param {string} aulaniIds - Aulani ID
 * @param {string} saleName - セール名
 * @param {string} changeUntilDate - 変更期限日（例: "2027/4/30"）
 * @returns {string} イベント本文（HTML）
 */
function createEventBody(startDateTime, startTime, endTime, aulaniIds, saleName, changeUntilDate) {
    return `
            <html>
                <body style="font-family: 'Rakuten Sans JP', sans-serif;">
                    各位<br>
                    お疲れさまです。髙橋です。<br>

                    <br>
                    Disney Markup Changeのスケジュールを送付いたします。<br>
                    <hr style="border: none; border-top: 1px solid #ccc; margin: 10px 0;"><!-- 区切り線 -->

                    日時：${startDateTime.getFullYear()}年${(startDateTime.getMonth() + 1).toString().padStart(2, '0')}月${startDateTime.getDate().toString().padStart(2, '0')}日 ${startTime} - ${endTime}<br>

                    対象施設：${aulaniIds}<br>

                    セール名：${saleName}<br>

                    変更内容：11%から14%へ、14%から11%へ<br>

                    今回担当者：<br>

                    <br>
                    <p style="font-size: 1.1em; font-weight: bold; margin-bottom: 5px;">📍簡易フロー：</p>
                    <ul>
                        <li><a href="https://rakuten-rtx.slack.com/archives/CRLFHH4PR" target="_blank">Slack</a>でMarkup Change通知が届く</li>
                        <li><a href="https://go-console.derbysoftsec.com/#/operation/refreshARI" target="_blank">Derbysoft Console</a>でARIリフレッシュを実施${changeUntilDate ? `<br>　※${changeUntilDate}まで` : ''}</li>
                        <li>管理画面で反映を確認（<a href="https://rak.app.box.com/folder/374500242419" target="_blank">MUScraper</a>）</li>
                        <li>Viber(Aulani(DS-RTX) Connectivity)で松本さんに引き渡し</li>
                    </ul>

                    <br>
                    <p style="font-size: 1.1em; font-weight: bold; color: #FF9800; margin-bottom: 5px;">⚠️不具合が発生した場合</p>
                    <ul>
                        <li>変更が反映されないなどの不具合が発生した際は、<a href="https://rakuten-rtx.slack.com/archives/CRLFHH4PR" target="_blank">Slack</a>で下記3名をメンションして確認を依頼してください<br>
                            　@Danial Roslan さん、@Hadi さん、@Alman さん</li>
                        <li>また、Viberで松本さんにも状況を逐一共有してください</li>
                    </ul>
                    <br>

                    マニュアル：<a href="https://confluence.rakuten-it.com/confluence/pages/viewpage.action?pageId=6064744149" target="_blank">https://confluence.rakuten-it.com/confluence/pages/viewpage.action?pageId=6064744149</a><br>
                    ※「②STEP2：Markup Change当日の流れ」以降の対応をお願いいたします。
                    <br>
                    よろしくお願いいたします。<br>
                    髙橋
                </body>
            </html>
        `;
}

/**
 * ユーザーにメッセージを表示する
 * @param {string} text - 表示するメッセージ
 * @param {string} [color=''] - メッセージのテキストカラー（オプション）
 */
function setMessage(text, color = '') {
    const messageElement = document.getElementById('message');
    if (messageElement) {
        messageElement.textContent = text;
        messageElement.style.color = color || '';
        messageElement.classList.add('visible');

        // 一定時間後に自動的にメッセージを非表示にする
        setTimeout(() => {
            messageElement.classList.remove('visible');
        }, MESSAGE_DISPLAY_DURATION);
    }
}
