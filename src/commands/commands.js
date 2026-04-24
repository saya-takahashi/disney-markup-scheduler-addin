/**
 * Disney Markup Scheduler - Commands Script
 *
 * このファイルは、Officeアドインのコマンド機能を管理します。
 * 現在、このプロジェクトでは主にタスクペインを使用しているため、
 * ここで定義されているaction関数は使用されていません。
 *
 * 将来的にリボンボタンから直接実行するコマンドを追加する場合は、
 * このファイルに機能を実装してください。
 */

/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global Office */

Office.onReady(() => {
  // Office.js の初期化完了
});

/**
 * アドインコマンドが実行されたときに通知を表示する（サンプルコード）
 * 注意: 現在このプロジェクトでは使用されていません
 * @param {Office.AddinCommands.Event} event - イベントオブジェクト
 */
function action(event) {
  const message = {
    type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
    message: "Performed action.",
    icon: "Icon.80x80",
    persistent: true,
  };

  // 通知メッセージを表示
  Office.context.mailbox.item.notificationMessages.replaceAsync(
    "ActionPerformanceNotification",
    message
  );

  // コマンド実行完了を通知
  event.completed();
}

// 関数をOfficeに登録
Office.actions.associate("action", action);
