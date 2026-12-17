const TOKEN = "<TOKEN>";
const URL = "https://api.telegram.org/bot" + TOKEN;

function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  
  if (!data.message) return;

  const chatId = data.message.chat.id;
  const text = data.message.text;

  if (text === "/start") {
    sendMessage(chatId, "Бот працює ✅\n\nОберіть дію:", {
      keyboard: [
        ["Знайти дитину"],
        ["Допомога"]
      ],
      resize_keyboard: true
    });
    return;
  }

  if (text === "Знайти дитину") {
    sendMessage(chatId, "Введіть ім’я або прізвище дитини:");
    return;
  }

  if (text === "Допомога") {
    sendMessage(chatId, "Це тестовий бот.\nНаступний крок — підключимо таблицю.");
    return;
  }

  // Все інше — це введений текст (поки просто відповідаємо)
  sendMessage(chatId, "Ти ввела: " + text);
}

function sendMessage(chatId, text, keyboard = null) {
  const payload = {
    method: "sendMessage",
    chat_id: chatId,
    text: text,
    reply_markup: keyboard ? JSON.stringify(keyboard) : null
  };

  UrlFetchApp.fetch(URL + "/sendMessage", {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload)
  });
}