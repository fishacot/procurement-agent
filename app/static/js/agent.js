(function () {
  const sessionId = window.AGENT_SESSION;
  const csrfToken = document.querySelector('meta[name="csrf-token"]')?.content;
  const jsonHeaders = { "Content-Type": "application/json" };
  if (csrfToken) jsonHeaders["X-CSRF-Token"] = csrfToken;
  const log = document.getElementById("chat-log");
  const form = document.getElementById("chat-form");
  const input = document.getElementById("chat-input");
  const sendBtn = document.getElementById("chat-send");
  const missionBtn = document.getElementById("agent-mission-btn");
  const procedureInput = document.getElementById("procedure");
  const docsInput = document.getElementById("docs");
  const bidsInput = document.getElementById("bids");
  const templateInput = document.getElementById("template");

  function escapeHtml(text) {
    return text
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;");
  }

  function appendMessage(role, content) {
    const wrap = document.createElement("div");
    wrap.className = "chat-msg " + role;
    const bubble = document.createElement("div");
    bubble.className = "chat-bubble";
    bubble.innerHTML = escapeHtml(content).replace(/\n/g, "<br>");
    wrap.appendChild(bubble);
    log.appendChild(wrap);
    log.scrollTop = log.scrollHeight;
  }

  function setBusy(busy) {
    if (sendBtn) sendBtn.disabled = busy;
    if (missionBtn) missionBtn.disabled = busy;
    if (input) input.disabled = busy;
  }

  function formPayload() {
    if (!window.AGENT_EMBEDDED) return {};
    return {
      procedure: procedureInput ? procedureInput.value : "",
      docs: docsInput ? docsInput.value : "",
      bids: bidsInput ? bidsInput.value : "",
      template: templateInput ? templateInput.value : "auto",
    };
  }

  function showDecisionQuestions(data) {
    log.querySelector("[data-decision-panel]")?.remove();
    if (!data.decision_questions?.length) return;
    const savedForm = JSON.stringify(formPayload());
    const panel = document.createElement("section");
    panel.dataset.decisionPanel = "true";
    panel.className = "chat-msg assistant";
    const bubble = document.createElement("div");
    bubble.className = "chat-bubble";
    if (data.draft_url) {
      const link = document.createElement("a");
      link.href = data.draft_url;
      link.textContent = "Скачать черновик Excel";
      bubble.appendChild(link);
    }
    const fields = data.decision_questions.map((item) => {
      const label = document.createElement("label");
      label.style.display = "block";
      label.textContent = [item.participant, item.lot, item.question, "Источник: " + item.source].join(" · ");
      const field = document.createElement("textarea");
      field.rows = 2;
      field.maxLength = 500;
      label.appendChild(field);
      bubble.appendChild(label);
      return [item.id, field];
    });
    const button = document.createElement("button");
    button.type = "button";
    button.textContent = "Отправить решения и обновить свод";
    button.addEventListener("click", async () => {
      if (JSON.stringify(formPayload()) !== savedForm) {
        appendMessage("assistant", "Восстановите параметры закупки, которой принадлежит черновик.");
        return;
      }
      if (fields.some(([, field]) => !field.value.trim())) {
        fields.find(([, field]) => !field.value.trim())[1].focus();
        return;
      }
      button.disabled = true;
      try {
        await sendChat("Примени ответы закупщика к текущему черновику.", Object.fromEntries(
          fields.map(([id, field]) => [id, field.value.trim()])
        ));
      } finally {
        button.disabled = false;
      }
    });
    bubble.appendChild(button);
    panel.appendChild(bubble);
    log.appendChild(panel);
    log.scrollTop = log.scrollHeight;
  }

  async function sendChat(text, decisionAnswers) {
    const trimmed = (text || "").trim();
    if (!trimmed) return;
    appendMessage("user", trimmed);
    if (input) input.value = "";
    setBusy(true);
    try {
      const res = await fetch("/api/agent/chat", {
        method: "POST",
        headers: jsonHeaders,
        body: JSON.stringify({
          session_id: sessionId,
          message: trimmed,
          form: formPayload(),
          decision_answers: decisionAnswers,
        }),
      });
      const data = await res.json();
      if (data.reply) {
        appendMessage("assistant", data.reply);
      } else if (data.error) {
        appendMessage("assistant", data.error + (data.reply ? "\n" + data.reply : ""));
      }
      if (data.review && data.review.url) {
        const wrap = document.createElement("div");
        wrap.className = "chat-msg assistant";
        const bubble = document.createElement("div");
        bubble.className = "chat-bubble";
        const link = document.createElement("a");
        link.href = data.review.url;
        link.textContent = data.review.ready ? "Открыть ревью свода" : "Свод требует проверки — открыть замечания";
        link.target = "_blank";
        link.rel = "noopener noreferrer";
        bubble.appendChild(link);
        wrap.appendChild(bubble);
        log.appendChild(wrap);
        log.scrollTop = log.scrollHeight;
      } else if (data.review && data.review.error) {
        appendMessage("assistant", data.review.error);
      }
      if (data.decision_questions?.length && !data.error) {
        showDecisionQuestions(data);
      } else if (!data.error || data.resume_available) {
        log.querySelector("[data-decision-panel]")?.remove();
      }
      if (data.resume_available && !data.decision_questions?.length) {
        const savedForm = JSON.stringify(formPayload());
        const wrap = document.createElement("div");
        wrap.className = "chat-msg assistant";
        const bubble = document.createElement("div");
        bubble.className = "chat-bubble";
        const button = document.createElement("button");
        button.type = "button";
        button.className = "secondary";
        button.textContent = "Продолжить проверку свода";
        button.addEventListener("click", () => {
          if (JSON.stringify(formPayload()) !== savedForm) {
            appendMessage("assistant", "Параметры закупки изменились. Восстановите их, чтобы продолжить проверку.");
            return;
          }
          wrap.remove();
          sendChat("Продолжи текущий разбор.");
        });
        bubble.appendChild(button);
        wrap.appendChild(bubble);
        log.appendChild(wrap);
      }
      if (data.report_chat_id && data.report_chat_procedure) {
        const chatProcedure = data.report_chat_procedure;
        const chatEndpoint = "/api/report/" + encodeURIComponent(chatProcedure) + "/chat";
        window.initializeReportChat?.(data.report_chat_id, chatProcedure, chatEndpoint);
        const wrap = document.createElement("div");
        wrap.className = "chat-msg assistant";
        const bubble = document.createElement("div");
        bubble.className = "chat-bubble";
        const button = document.createElement("button");
        button.type = "button";
        button.className = "secondary";
        button.textContent = "Задать вопрос агенту по готовому своду";
        button.addEventListener("click", () => {
          const dialog = document.getElementById("report-chat-dialog");
          if (dialog && !dialog.open) dialog.showModal();
          document.getElementById("report-chat-input")?.focus();
        });
        bubble.appendChild(button);
        if (data.workbook_url) {
          const workbook = document.createElement("a");
          workbook.href = data.workbook_url;
          workbook.textContent = "Скачать проверенный свод";
          bubble.appendChild(document.createElement("br"));
          bubble.appendChild(workbook);
        }
        if (data.presentation_url) {
          const presentation = document.createElement("a");
          presentation.href = data.presentation_url;
          presentation.textContent = "Скачать презентацию по своду";
          bubble.appendChild(document.createElement("br"));
          bubble.appendChild(presentation);
        }
        wrap.appendChild(bubble);
        log.appendChild(wrap);
        log.scrollTop = log.scrollHeight;
      } else if (data.report_chat_unavailable) {
        appendMessage("assistant", data.report_chat_unavailable);
      }
      if (data.engine) {
        appendMessage("assistant", "[режим: " + data.engine + "]");
      }
      if (data.model_used) {
        appendMessage("assistant", "[модель: " + data.model_used + "]");
      }
      if (data.usage && Object.keys(data.usage).length) {
        const usage = data.usage;
        const parts = [];
        if (Number.isFinite(usage.prompt_tokens)) parts.push("вход: " + usage.prompt_tokens);
        if (Number.isFinite(usage.completion_tokens)) parts.push("выход: " + usage.completion_tokens);
        if (Number.isFinite(usage.total_tokens)) parts.push("всего: " + usage.total_tokens);
        if (parts.length) appendMessage("assistant", "[токены за этот ход — " + parts.join(", ") + "]");
      }
      if (data.session_usage && Number.isFinite(data.session_usage.total_tokens)) {
        appendMessage("assistant", "[токенов в текущей сессии закупки — " + data.session_usage.total_tokens + "]");
      }
      if (Number.isFinite(data.llm_calls)) {
        appendMessage("assistant", "[вызовов модели: " + data.llm_calls + "]");
      }
      if (data.usage_persisted === false) {
        appendMessage("assistant", "[не удалось сохранить накопительный счётчик токенов]");
      }
      window.refreshAgentUsageSummary?.();
      if (data.timings) {
        const timing = data.timings;
        const parts = [];
        if (Number.isFinite(timing.total_ms)) parts.push("ход: " + (timing.total_ms / 1000).toFixed(1) + " с");
        if (Number.isFinite(timing.tool_calls)) parts.push("инструментов: " + timing.tool_calls);
        if (Number.isFinite(timing.read_cache_hits)) parts.push("повторных чтений из кэша: " + timing.read_cache_hits);
        if (parts.length) appendMessage("assistant", "[статистика — " + parts.join(", ") + "]");
      }
      if (data.tool_trace && data.tool_trace.length) {
        appendMessage(
          "assistant",
          "[инструменты: " + data.tool_trace.join(" → ") + "]"
        );
      }
    } catch (err) {
      appendMessage("assistant", "Ошибка сети: " + err);
    } finally {
      setBusy(false);
    }
  }

  if (!form) return;

  form.addEventListener("submit", async function (e) {
    e.preventDefault();
    await sendChat(input ? input.value : "");
  });

  if (missionBtn) {
    missionBtn.addEventListener("click", async function () {
      for (const field of [procedureInput, docsInput, bidsInput]) {
        if (field && !field.reportValidity()) return;
      }
      setBusy(true);
      try {
        const res = await fetch("/api/agent/mission-text", {
          method: "POST",
          headers: jsonHeaders,
          body: JSON.stringify({ form: formPayload() }),
        });
        const data = await res.json();
        if (data.message) {
          await sendChat(data.message);
        } else {
          appendMessage("assistant", "Не удалось сформировать поручение.");
          setBusy(false);
        }
      } catch (err) {
        appendMessage("assistant", "Ошибка сети: " + err);
        setBusy(false);
      }
    });
  }
})();
