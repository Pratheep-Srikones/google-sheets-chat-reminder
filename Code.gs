const WEB_HOOK_URL = "<add your webhook url here>"

function sendWebhookNotification(url, taskName, alertType) {
  // Define colors based on alert type
  const color = alertType.includes("30") ? "#34a853" : "#ea4335"; // Green for 30m, Red for On-Time

  const cardPayload = {
    "cardsV2": [{
      "cardId": "uniqueId",
      "card": {
        "header": {
          "title": "Task Reminder",
          "subtitle": alertType,
          "imageUrl": "https://fonts.gstatic.com/s/i/short-term/release/googlesymbols/notifications_active/default/48px.svg",
          "imageType": "CIRCLE"
        },
        "sections": [{
          "widgets": [
            {
              "decoratedText": {
                "topLabel": "Task Name",
                "text": `<b>${taskName}</b>`,
                "startIcon": { "knownIcon": "DESCRIPTION" }
              }
            },
            {
              "buttonList": {
                "buttons": [{
                  "text": "Open Sheet",
                  "onClick": {
                    "openLink": { "url": SpreadsheetApp.getActiveSpreadsheet().getUrl() }
                  }
                }]
              }
            }
          ]
        }]
      }
    }]
  };

  const options = {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(cardPayload)
  };

  UrlFetchApp.fetch(url, options);
}

function checkReminders() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const now = new Date();
  const data = sheet.getDataRange().getValues();

  for (let i=1; i<data.length; i++) {
    const [timestamp, task, date, time] = data[i];

    if (!task || !date || !time) continue;

    const reminderDate = new Date(date);
    const timeValue = new Date(time);
    reminderDate.setHours(timeValue.getHours());
    reminderDate.setMinutes(timeValue.getMinutes());
    reminderDate.setSeconds(0);

    let diffInMinutes = Math.floor((reminderDate - now) / (1000 * 60));

    let message = "";
    if (diffInMinutes == 30) {
      message = `🔔 *30 Minute Warning*`;
    } else if (diffInMinutes === 5) {
      message = `⚠️ *5 Minute Warning*`;
    } else if (diffInMinutes === 0) {
      message = `🚀 *On Time*: task is starting now!`;
    }
   if (message !== "") {
  sendWebhookNotification(WEB_HOOK_URL, task, message); 
}
  }
}

function deleteExpiredTasks() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const data = sheet.getDataRange().getValues();
  const now = new Date();

  // Iterate backwards to avoid index shifting
  for (let i = data.length - 1; i >= 1; i--) {
    const [timestamp, task, date, time] = data[i];
    const reminderDate = new Date(date);
    const timeValue = new Date(time);
    reminderDate.setHours(timeValue.getHours(), timeValue.getMinutes(), 0, 0);

    // Delete if older than 24 hours
    if (reminderDate < now) {
      sheet.deleteRow(i + 1);
    }
  }
}
