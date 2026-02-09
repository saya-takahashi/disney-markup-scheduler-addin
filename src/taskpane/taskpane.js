/* global Office */

Office.onReady(function(info) {
    if (info.host === Office.HostType.Outlook) {
        document.getElementById('create-event-button').onclick = createEventFromEmail;
    }
});

async function createEventFromEmail() {
    const messageDiv = document.getElementById('message');
    messageDiv.textContent = '処理中...';
    messageDiv.style.color = 'black';

    try {
        // 現在選択されているメールアイテムを取得
        const item = Office.context.mailbox.item;

        if (!item || item.itemType !== Office.MailboxEnums.ItemType.Message) {
            setMessage('エラー: メールが選択されていません。', 'red');
            return;
        }

        const subject = item.subject;
        const aulaniIdsMatch = subject.match(/Aulani \((\d+), (\d+)\)/);
        const dateMatch = subject.match(/for (\d{4}-\d{2}-\d{2})/);
        const timeMatch = subject.match(/(\d{2}:\d{2}) - (\d{2}:\d{2})/);

        let aulaniIds = '不明';
        if (aulaniIdsMatch) {
            aulaniIds = `${aulaniIdsMatch[1]}, ${aulaniIdsMatch[2]}`;
        }

        let eventDate = new Date();
        if (dateMatch) {
            const [year, month, day] = dateMatch[1].split('-').map(Number);
            eventDate = new Date(year, month - 1, day);
        }

        let startTime = '09:00';
        let endTime = '10:00';
        if (timeMatch) {
            startTime = timeMatch[1];
            endTime = timeMatch[2];
        }

        const startDateTime = new Date(eventDate.getFullYear(), eventDate.getMonth(), eventDate.getDate(),
            parseInt(startTime.split(':')[0]), parseInt(startTime.split(':')[1]));
        const endDateTime = new Date(eventDate.getFullYear(), eventDate.getMonth(), eventDate.getDate(),
            parseInt(endTime.split(':')[0]), parseInt(endTime.split(':')[1]));

        let saleName = '';
        await new Promise((resolve, reject) => {
            item.body.getAsync(Office.CoercionType.Html, (asyncResult) => {
                if (asyncResult.status === Office.AsyncResultStatus.Succeeded) {
                    const bodyHtml = asyncResult.value;
                    const saleNameRegex = /&lt;(.+?)&gt;/;
                    const match = bodyHtml.match(saleNameRegex);
                    if (match && match[1]) {
                        saleName = match[1].trim();
                    } else {
                        const rawSaleNameRegex = /<(.+?)>/;
                        const rawMatch = bodyHtml.match(rawSaleNameRegex);
                        if (rawMatch && rawMatch[1]) {
                            saleName = rawMatch[1].trim();
                        }
                    }
                    resolve();
                } else {
                    console.error("Failed to get item body: " + asyncResult.error.message);
                    setMessage('エラー: メール本文の取得に失敗しました。', 'red');
                    reject(asyncResult.error);
                }
            });
        });

        // --- ここに必須出席者のメールアドレスリストを定義 ---
        const requiredAttendeesList = [
            'uko.a.naito@rakuten.com',
            'risako.homma@rakuten.com',
            'hikari.wakaki@rakuten.com'
        ];

        // イベント本文の作成 (HTML形式)
        const bodyContent = `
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
                        <li><a href="https://go-console.derbysoftsec.com/#/operation/refreshARI" target="_blank">Derbysoft Console</a>でARIリフレッシュを実施</li>
                        <li>管理画面で反映を確認</li>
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

        // 新しいイベントを作成
        Office.context.mailbox.displayNewAppointmentForm({
            requiredAttendees: requiredAttendeesList, // ここに必須出席者リストを設定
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
 * メッセージを表示する
 * @param {string} text - 表示するメッセージ
 * @param {string} [color=''] - メッセージのテキストカラー (オプション)
 */
function setMessage(text, color = '') {
    const messageElement = document.getElementById('message');
    if (messageElement) {
        messageElement.textContent = text;
        if (color) {
            messageElement.style.color = color; // テキストカラーを直接設定
        } else {
            messageElement.style.color = ''; // 色をリセット
        }
        messageElement.classList.add('visible'); // visible クラスを追加
        setTimeout(() => {
            messageElement.classList.remove('visible'); // 5秒後に非表示
        }, 5000);
    }
}
