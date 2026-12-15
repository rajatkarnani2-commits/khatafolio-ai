"use strict";

document.addEventListener("DOMContentLoaded", () => {
  const tabs = document.querySelectorAll(".tab-btn");
  const panels = {
    web: document.getElementById("panel-web"),
    windows: document.getElementById("panel-windows"),
    mac: document.getElementById("panel-mac"),
  };

  tabs.forEach((btn) => {
    btn.addEventListener("click", () => {
      const target = btn.getAttribute("data-tab");
      tabs.forEach((t) => {
        const isActive = t === btn;
        t.classList.toggle("active", isActive);
        t.setAttribute("aria-selected", String(isActive));
      });
      Object.entries(panels).forEach(([key, panel]) => {
        panel?.classList.toggle("hidden", key !== target);
      });
    });
  });

  const copyBtn = document.getElementById("btn-copy-ps");
  const snippetEl = document.getElementById("ps-snippet");
  copyBtn?.addEventListener("click", async () => {
    if (!snippetEl?.textContent) return;
    try {
      await navigator.clipboard.writeText(snippetEl.textContent);
      copyBtn.textContent = "Copied";
      setTimeout(() => {
        copyBtn.textContent = "Copy";
      }, 1600);
    } catch {
      // ignore clipboard denial
    }
  });
});
