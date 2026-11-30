document.querySelectorAll("[data-copy-target]").forEach((button) => {
  button.addEventListener("click", async () => {
    const area = document.getElementById(button.getAttribute("data-copy-target"));
    if (!area) {
      return;
    }
    const text = area.value;
    try {
      await navigator.clipboard.writeText(text);
    } catch (error) {
      area.focus();
      area.select();
      document.execCommand("copy");
    }
    const previous = button.textContent;
    button.textContent = "Скопировано";
    setTimeout(() => {
      button.textContent = previous;
    }, 1600);
  });
});
