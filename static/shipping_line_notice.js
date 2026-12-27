(() => {
  const dialog = document.getElementById("shipping-line-dialog");
  const status = document.getElementById("shipping-line-status");
  const entriesList = document.getElementById("shipping-line-entries");
  const sendButton = document.getElementById("shipping-line-send");
  const closeButton = document.getElementById("shipping-line-close");
  let working = false;
  let shouldRefresh = false;
  let filters = new URLSearchParams();
  let sendable = [];

  const filterFields = ["mode", "customer", "hide_delayed", "hide_notified"];

  function setWorking(value) {
    working = value;
    closeButton.disabled = value;
    sendButton.disabled = value || !sendable.length;
    dialog.setAttribute("aria-busy", String(value));
  }

  async function post(path, data) {
    const response = await fetch(path, {
      method: "POST",
      body: data,
      signal: AbortSignal.timeout(45000),
    });
    const result = await response.json();
    if (!response.ok) {
      const message = typeof result.detail === "string" ? result.detail : "操作未完成，請稍後再試";
      throw new Error(message);
    }
    return result;
  }

  window.openShippingLinePreview = async () => {
    if (working || dialog.open) return;
    const form = document.getElementById("ship-customer-export");
    if (!form) return;
    const data = new FormData(form);
    const names = data.getAll("selected_customers");
    filters = new URLSearchParams();
    for (const field of filterFields) {
      if (data.has(field)) filters.set(field, data.get(field));
    }
    sendable = [];
    shouldRefresh = false;
    entriesList.replaceChildren();
    sendButton.textContent = "確認發送";
    sendButton.disabled = true;
    dialog.showModal();
    if (!names.length || names.length > 100) {
      status.textContent = "請先勾選 1～100 位客戶。";
      return;
    }

    status.textContent = "正在核對綁定和可運回包裹…";
    setWorking(true);
    try {
      const payload = new URLSearchParams(filters);
      names.forEach(name => payload.append("selected_customers", name));
      const result = await post("/shipping/line-notices/preview", payload);
      for (const entry of result.entries) {
        const row = document.createElement("li");
        const name = document.createElement("strong");
        const summary = document.createElement("span");
        name.textContent = entry.name;
        summary.textContent = entry.status || `${entry.title}・${entry.count} 件／${entry.weight} kg`;
        row.append(name, summary);
        entriesList.append(row);
        if (!entry.status) sendable.push({entry, summary});
      }
      const skipped = result.entries.length - sendable.length;
      status.textContent = `${result.test_mode ? "測試模式・" : ""}可發送 ${sendable.length} 位，略過 ${skipped} 位。`;
      sendButton.textContent = sendable.length ? `確認發送給 ${sendable.length} 位客戶` : "確認發送";
    } catch (error) {
      status.textContent = error.message || "讀取預覽失敗，請稍後再試。";
    } finally {
      setWorking(false);
    }
  };

  sendButton.addEventListener("click", async () => {
    if (working || !sendable.length) return;
    setWorking(true);
    const targets = sendable;
    sendable = [];
    let sent = 0;
    let failed = 0;
    const totals = () => `已發送 ${sent} 位，未完成 ${failed} 位。`;
    for (const [index, {entry, summary}] of targets.entries()) {
      status.textContent = `發送中 ${index + 1}／${targets.length}・${totals()}`;
      const payload = new URLSearchParams(filters);
      payload.set("name", entry.name);
      payload.set("revision", entry.revision);
      try {
        const result = await post("/shipping/line-notices/send", payload);
        if (result?.status === "accepted") {
          summary.textContent = "LINE 已受理";
        } else if (result?.status === "already_sent") {
          summary.textContent = "這批包裹已發送";
        } else {
          throw new Error("發送結果未確認");
        }
        ++sent;
        shouldRefresh = true;
      } catch (error) {
        ++failed;
        summary.textContent = error.message || "發送結果未確認";
      }
    }
    status.textContent = totals();
    setWorking(false);
  });

  closeButton.addEventListener("click", () => {
    if (!working) dialog.close();
  });
  dialog.addEventListener("cancel", event => {
    if (working) event.preventDefault();
  });
  dialog.addEventListener("close", () => {
    if (!shouldRefresh) return;
    if (window.htmx) {
      window.htmx.ajax("GET", `/shipping/list?${filters}`, {target: "#shipping-body", swap: "innerHTML"});
    } else {
      window.location.reload();
    }
  });
})();
