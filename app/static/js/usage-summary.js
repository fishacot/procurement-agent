(function () {
  const summary = document.getElementById("agent-usage-summary");
  if (!summary) return;

  const format = (value) => Number(value || 0).toLocaleString("ru-RU");
  window.refreshAgentUsageSummary = async function () {
    try {
      const response = await fetch("/api/agent/usage", { cache: "no-store" });
      const data = await response.json();
      if (!response.ok) throw new Error("usage_unavailable");
      let text = "Всего в этом браузере: " + format(data.total_tokens) + " токенов"
        + " (вход " + format(data.prompt_tokens) + ", выход " + format(data.completion_tokens) + ")"
        + "; вызовов модели: " + format(data.llm_calls) + ".";
      if (Number(data.events_without_usage) > 0) {
        text += " В " + format(data.events_without_usage) + " ходах провайдер не сообщил token usage.";
      }
      summary.textContent = text;
    } catch (_error) {
      summary.textContent = "Накопительный счётчик токенов временно недоступен.";
    }
  };

  window.refreshAgentUsageSummary();
})();
