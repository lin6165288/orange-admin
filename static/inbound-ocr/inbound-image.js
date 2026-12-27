(function () {
    "use strict";

    const engine = window.OrangeCatInboundOCR;
    const panels = new WeakMap();
    const maxImageBytes = 16 * 1024 * 1024;
    const assets = new URL("/static/inbound-ocr/", window.location.href);
    const panelSelector = "[data-inbound-image]";

    function initialize(root) {
        if (panels.has(root)) return panels.get(root);

        const field = name => root.querySelector(`[data-ocr-${name}]`);
        const status = field("status");
        const file = field("file");
        const paste = field("paste");
        const preview = field("image");
        const button = field("recognize");
        const editor = field("editor");
        const body = field("rows");
        const match = field("match");
        const form = field("form");
        const message = field("message");
        let busy = false;
        let pendingMatch = null;

        function invalidateMatch() {
            const request = pendingMatch;
            pendingMatch = null;
            if (request) request.abort();
            match.replaceChildren();
            message.value = "";
        }

        function setBusy(value) {
            busy = value;
            file.disabled = value;
            button.disabled = value || preview.hidden;
        }

        function appendRow({position, tracking = "", weight = ""}) {
            const row = body.insertRow();
            const label = position ? `第 ${position} 框` : "手動";
            row.insertCell().textContent = label;
            for (const [key, value, accessibleName] of [
                ["tracking", tracking, "物流單號"],
                ["weight", weight, "原始重量"],
            ]) {
                const input = document.createElement("input");
                input.type = "text";
                input.autocomplete = "off";
                input.value = value;
                input.placeholder = "請核對";
                input.setAttribute("aria-label", `${label} ${accessibleName}`);
                input.dataset[key] = "";
                input.maxLength = key === "tracking" ? 50 : 16;
                if (key === "weight") input.inputMode = "decimal";
                input.addEventListener("input", invalidateMatch);
                row.insertCell().append(input);
            }
            const remove = document.createElement("button");
            remove.type = "button";
            remove.className = "inbound-button-danger";
            remove.textContent = "移除";
            remove.addEventListener("click", () => {
                row.remove();
                invalidateMatch();
            });
            row.insertCell().append(remove);
        }

        async function loadImage(image) {
            if (busy || !image) return;
            if (!["image/png", "image/jpeg", "image/webp"].includes(image.type) ||
                image.size > maxImageBytes) {
                status.textContent = "請貼上 PNG、JPG 或 WebP 圖片，檔案須小於 16 MB。";
                return;
            }
            invalidateMatch();
            body.replaceChildren();
            editor.hidden = true;
            preview.hidden = true;
            setBusy(true);
            status.textContent = "正在載入圖片…";
            const url = URL.createObjectURL(image);
            try {
                preview.src = url;
                await preview.decode();
                const {naturalWidth: width, naturalHeight: height} = preview;
                if (!width || !height || width * height > 24_000_000) {
                    status.textContent = "圖片尺寸過大，請截取較短的訂單區域。";
                    return;
                }
                preview.hidden = false;
                status.textContent = "已加入圖片，可以開始辨識。";
            } catch {
                status.textContent = "圖片無法開啟，請重新貼上。";
            } finally {
                URL.revokeObjectURL(url);
                setBusy(false);
            }
        }

        function cropFrom(image, rect) {
            const scale = Math.max(1, Math.min(4, 4200 / image.naturalWidth));
            const canvas = document.createElement("canvas");
            const pad = 6 * scale;
            canvas.width = Math.round(rect.width * scale + pad * 2);
            canvas.height = Math.round(rect.height * scale + pad * 2);
            const context = canvas.getContext("2d", {alpha: false});
            context.fillStyle = "#fff";
            context.fillRect(0, 0, canvas.width, canvas.height);
            context.drawImage(image, rect.x, rect.y, rect.width, rect.height,
                pad, pad, rect.width * scale, rect.height * scale);
            return canvas;
        }

        async function recognize() {
            if (busy || preview.hidden) return;
            invalidateMatch();
            editor.hidden = true;
            body.replaceChildren();
            setBusy(true);
            let worker;
            try {
                const canvas = document.createElement("canvas");
                canvas.width = preview.naturalWidth;
                canvas.height = preview.naturalHeight;
                const context = canvas.getContext("2d", {alpha: false, willReadFrequently: true});
                context.fillStyle = "#fff";
                context.fillRect(0, 0, canvas.width, canvas.height);
                context.drawImage(preview, 0, 0);
                const boxes = engine.findOrderBoxes(context.getImageData(0, 0, canvas.width, canvas.height));
                // Free the full-resolution canvas while the OCR worker reads the smaller crops.
                canvas.width = canvas.height = 1;
                if (boxes.length === 0) {
                    status.textContent = "找不到完整的訂單框，請重新截圖或手動新增。";
                    editor.hidden = false;
                    appendRow({});
                    return;
                }
                if (boxes.length > engine.MAX_ROWS) {
                    status.textContent = "請將截圖分批，每次最多辨識 100 個框。";
                    return;
                }

                status.textContent = "正在啟動畫面辨識…";
                worker = await window.Tesseract.createWorker("eng", 1, {
                    workerPath: new URL("worker.min.js", assets).href,
                    corePath: new URL("tesseract-core-lstm.js", assets).href,
                    langPath: assets.href.replace(/\/$/, ""),
                    workerBlobURL: false,
                });
                const rows = await engine.recognizeBoxes(
                    worker, boxes, preview.naturalWidth,
                    rect => cropFrom(preview, rect),
                    (done, total) => { status.textContent = `辨識第 ${done}／${total} 框…`; },
                );
                if (!root.isConnected) return;
                rows.forEach(appendRow);
                editor.hidden = false;
                const missing = rows.filter(item => !item.tracking || !item.weight).length;
                status.textContent = missing
                    ? `找到 ${rows.length} 個框，${missing} 筆需補填。比對前請核對單號和重量。`
                    : `辨識 ${rows.length} 筆，請核對單號和重量。`;
            } catch {
                status.textContent = "圖片辨識未完成，可以重試或手動新增。";
                editor.hidden = false;
                appendRow({});
            } finally {
                if (worker) {
                    try { await worker.terminate(); } catch { /* Worker already closed. */ }
                }
                setBusy(false);
            }
        }

        paste.addEventListener("click", event => {
            if (!event.target.closest(".inbound-image-picker")) paste.focus();
        });
        paste.addEventListener("dragover", event => {
            if (event.dataTransfer.types.includes("Files")) {
                event.preventDefault();
                paste.classList.add("is-dragging");
            }
        });
        paste.addEventListener("dragleave", () => paste.classList.remove("is-dragging"));
        paste.addEventListener("drop", event => {
            event.preventDefault();
            paste.classList.remove("is-dragging");
            void loadImage(event.dataTransfer.files[0]);
        });
        file.addEventListener("change", () => {
            const chosen = file.files[0];
            file.value = "";
            void loadImage(chosen);
        });
        button.addEventListener("click", recognize);
        field("add").addEventListener("click", () => {
            if (body.rows.length >= engine.MAX_ROWS) {
                status.textContent = "每批最多 100 筆。";
                return;
            }
            appendRow({});
            invalidateMatch();
        });

        form.addEventListener("submit", event => {
            invalidateMatch();
            const lines = Array.from(body.rows, row => engine.toInboundLine(
                row.querySelector("[data-tracking]").value,
                row.querySelector("[data-weight]").value,
            ));
            if (!lines.length || lines.some(line => line === null)) {
                event.preventDefault();
                event.stopImmediatePropagation();
                status.textContent = "請填好每筆物流單號和重量，或移除不入庫的列。";
                return;
            }
            message.value = lines.join("\n");
        }, true);
        form.addEventListener("htmx:beforeRequest", event => { pendingMatch = event.detail.xhr; });
        form.addEventListener("htmx:afterRequest", event => {
            if (pendingMatch === event.detail.xhr) pendingMatch = null;
        });

        const panel = {loadImage};
        panels.set(root, panel);
        return panel;
    }

    document.addEventListener("paste", event => {
        const root = event.target.closest?.(panelSelector);
        if (!root || event.target.matches?.("input, textarea")) return;
        const photo = Array.from(event.clipboardData?.items || []).find(item => item.type.startsWith("image/"));
        if (!photo) return;
        event.preventDefault();
        void initialize(root).loadImage(photo.getAsFile());
    });
    function mountPanels() { document.querySelectorAll(panelSelector).forEach(initialize); }
    document.addEventListener("htmx:afterSwap", mountPanels);
    mountPanels();
})();
