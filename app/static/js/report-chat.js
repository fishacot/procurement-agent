(function () {
  const csrfToken = document.querySelector('meta[name="csrf-token"]')?.content;
  const jsonHeaders = { "Content-Type": "application/json" };
  if (csrfToken) jsonHeaders["X-CSRF-Token"] = csrfToken;
  const log = document.getElementById("report-chat-log");
  const form = document.getElementById("report-chat-form");
  const input = document.getElementById("report-chat-input");
  const send = document.getElementById("report-chat-send");
  const dialog = document.getElementById("report-chat-dialog");
  const open = document.getElementById("open-report-chat");
  const close = document.getElementById("close-report-chat");
  if (!log || !form || !input || !send) return;

  if (dialog) {
    open?.addEventListener("click", () => {
      if (!dialog.open) dialog.showModal();
      input.focus();
    });
    close?.addEventListener("click", () => dialog.close());
    dialog.addEventListener("click", (event) => {
      if (event.target === dialog) dialog.close();
    });
  }

  function appendMessage(role, content) {
    const wrap = document.createElement("div");
    wrap.className = "chat-msg " + role;
    const bubble = document.createElement("div");
    bubble.className = "chat-bubble";
    bubble.textContent = content;
    wrap.appendChild(bubble);
    log.appendChild(wrap);
    log.scrollTop = log.scrollHeight;
  }

  window.initializeReportChat = function (chatId, procedure, endpoint) {
    window.REPORT_CHAT_ID = chatId;
    window.REPORT_CHAT_PROCEDURE = procedure;
    window.REPORT_CHAT_ENDPOINT = endpoint;
    log.replaceChildren();
    appendMessage("assistant", "Задайте вопрос по готовому своду. Если подтверждения в источниках нет, я сообщу об этом.");
  };

  form.addEventListener("submit", async (event) => {
    event.preventDefault();
    const message = input.value.trim();
    if (!message || send.disabled) return;
    appendMessage("user", message);
    input.value = "";
    input.disabled = true;
    send.disabled = true;
    try {
      const endpoint = window.REPORT_CHAT_ENDPOINT || (
        "/api/report/" + encodeURIComponent(window.REPORT_CHAT_PROCEDURE) + "/chat"
      );
      const response = await fetch(endpoint, {
        method: "POST",
        headers: jsonHeaders,
        body: JSON.stringify({ chat_id: window.REPORT_CHAT_ID, message }),
      });
      const data = await response.json();
      if (data.reply) {
        appendMessage("assistant", data.reply);
        if (data.usage_persisted === false) appendMessage("assistant", "[не удалось сохранить накопительный счётчик токенов]");
        const usage = data.usage || {};
        const details = [];
        if (data.model) details.push("модель " + data.model);
        if (Number.isFinite(usage.total_tokens)) details.push("токенов за ответ " + usage.total_tokens);
        const sessionUsage = data.session_usage || {};
        if (Number.isFinite(sessionUsage.total_tokens)) details.push("всего в этом чате " + sessionUsage.total_tokens);
        if (details.length) appendMessage("assistant", "[" + details.join(" · ") + "]");
        const sourceNames = [...new Set((data.sources || []).map((source) => {
          const path = source.path || "";
          return path.split(/[\\/]/).filter(Boolean).pop() || source.tool;
        }))];
        if (sourceNames.length) appendMessage("assistant", "[прочитаны источники: " + sourceNames.join(", ") + "]");
      }
      else appendMessage("assistant", "Не удалось получить ответ." + (data.error ? " Код: " + data.error : ""));
      window.refreshAgentUsageSummary?.();
    } catch (_error) {
      appendMessage("assistant", "Не удалось связаться с сервером. Повторите запрос.");
    } finally {
      input.disabled = false;
      send.disabled = false;
      input.focus();
    }
  });
})();
