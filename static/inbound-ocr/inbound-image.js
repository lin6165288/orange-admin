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
        const imageList = field("images");
        const button = field("recognize");
        const editor = field("editor");
        const body = field("rows");
        const matchStatus = field("match-status");
        const form = field("form");
        const message = field("message");
        const write = field("write");
        const retry = field("retry");
        const add = field("add");
        const dialog = field("dialog");
        const editTracking = field("edit-tracking");
        const editWeight = field("edit-weight");
        const editStatus = field("edit-status");
        const images = [];
        const details = new WeakMap();
        let nextImageNumber = 1;
        let busy = false;
        let writing = false;
        let pendingMatch = null;
        let editingRow = null;

        function invalidateMatch() {
            const request = pendingMatch;
            pendingMatch = null;
            if (request) request.abort();
            message.value = "";
            write.disabled = true;
        }

        function syncControls() {
            file.disabled = busy || writing;
            button.disabled = busy || writing || !images.some(image => image.pending);
            imageList.hidden = images.length === 0;
            add.disabled = busy || writing;
            retry.disabled = busy || writing;
            write.disabled = busy || writing || !message.value;
            for (const el of root.querySelectorAll("[data-ocr-remove], [data-ocr-edit-row]")) {
                el.disabled = busy || writing;
            }
        }

        function writeReviewCells(item) {
            item.trackingCell.textContent = item.tracking || "待補填";
            item.weightCell.textContent = item.weight ? `${item.weight} kg` : "待補填";
        }

        function openEditor(row) {
            if (busy || writing) return;
            const item = details.get(row);
            editingRow = row;
            editTracking.value = item.tracking;
            editWeight.value = item.weight;
            editStatus.hidden = true;
            dialog.showModal();
            editTracking.focus();
        }

        function appendRow({position, tracking = "", weight = ""}, imageNumber) {
            const row = body.insertRow();
            const label = imageNumber
                ? `第 ${imageNumber} 張圖${position ? `・第 ${position} 框` : "・待補填"}`
                : "手動";
            if (imageNumber) row.dataset.imageNumber = String(imageNumber);
            row.insertCell().textContent = label;
            const item = {
                tracking, weight,
                trackingCell: row.insertCell(), weightCell: row.insertCell(),
                billedCell: row.insertCell(), matchCell: row.insertCell(),
            };
            details.set(row, item);
            writeReviewCells(item);
            const edit = document.createElement("button");
            edit.type = "button";
            edit.dataset.ocrEditRow = "";
            edit.className = "inbound-image-edit-icon";
            edit.title = "編輯";
            edit.setAttribute("aria-label", `編輯 ${label}`);
            edit.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m16 4 4 4M4 20l4.5-1 12-12a1.5 1.5 0 0 0-4-4l-12 12L4 20Z"/></svg>';
            edit.addEventListener("click", () => openEditor(row));
            row.insertCell().append(edit);
            return row;
        }

        function trackingKey(item) {
            return item.tracking.normalize("NFKC").trim().toUpperCase();
        }

        async function compare() {
            invalidateMatch();
            if (busy || writing) return;
            retry.hidden = true;
            const review = Array.from(body.rows, row => details.get(row));
            const valid = review.map(item => ({
                item,
                line: engine.toInboundLine(item.tracking, item.weight),
            }));
            for (const {item, line} of valid) {
                item.billedCell.textContent = "—";
                item.matchCell.textContent = line ? "比對中…" : "需補填";
            }
            const usable = valid.filter(row => row.line !== null);
            if (!usable.length) {
                matchStatus.textContent = review.length ? "請用鉛筆圖示補齊單號和重量。" : "";
                return;
            }
            matchStatus.textContent = "正在比對訂單…";
            const raw = usable.map(row => row.line).join("\n");
            const request = new AbortController();
            pendingMatch = request;
            try {
                const response = await fetch("/inbound/preview", {
                    method: "POST",
                    headers: {"X-Inbound-Image-Preview": "1"},
                    body: new URLSearchParams({raw_message: raw}),
                    signal: request.signal,
                });
                if (!response.ok) throw new Error("Matching failed");
                const doc = new DOMParser().parseFromString(await response.text(), "text/html");
                if (pendingMatch !== request || !root.isConnected) return;
                const result = doc.querySelector("[data-image-match-result]");
                if (!result) throw new Error("Invalid matching response");
                const matches = new Map(Array.from(result.querySelectorAll("[data-match-tracking]"),
                    item => [item.dataset.matchTracking, item]));
                const occurrences = new Map();
                for (const {item} of usable) {
                    const key = trackingKey(item);
                    occurrences.set(key, (occurrences.get(key) || 0) + 1);
                }
                for (const {item} of usable) {
                    const key = trackingKey(item);
                    const matched = matches.get(key);
                    const needsReview = result.dataset.hasConflicts === "yes" && occurrences.get(key) > 1;
                    if (matched && !needsReview) {
                        item.billedCell.textContent = `${matched.dataset.weight} kg`;
                        item.matchCell.textContent = matched.textContent.trim();
                    } else {
                        item.matchCell.textContent = "請核對";
                    }
                }
                const issues = Array.from(result.querySelectorAll("[data-match-issue]"), el => el.textContent.trim());
                const eligible = !images.some(image => image.pending) &&
                    usable.length === review.length && result.dataset.canApply === "yes" &&
                    usable.every(({item}) => matches.has(trackingKey(item)));
                if (eligible) message.value = raw;
                matchStatus.textContent = issues.length ? issues.join("／")
                    : usable.length !== review.length ? "有資料待補，請用鉛筆圖示修改。"
                    : images.some(image => image.pending) ? "請先完成其餘圖片辨識。"
                    : Number(result.dataset.duplicates) > 0 ? "相同單號、相同重量只會處理一次。"
                    : eligible ? "已比對，請確認後寫入。" : "部分結果無法比對，請核對後再試。";
            } catch {
                if (pendingMatch !== request || !root.isConnected) return;
                for (const {item} of usable) item.matchCell.textContent = "—";
                matchStatus.textContent = "暫時無法比對，請重新比對。";
                retry.hidden = false;
            } finally {
                if (pendingMatch === request) pendingMatch = null;
                syncControls();
            }
        }

        function removeImage(image) {
            images.splice(images.indexOf(image), 1);
            URL.revokeObjectURL(image.url);
            image.card.remove();
            for (const row of Array.from(body.rows)) {
                if (row.dataset.imageNumber === String(image.number)) row.remove();
            }
            invalidateMatch();
            syncControls();
            status.textContent = images.length ? `目前有 ${images.length} 張圖片。` : "已清空圖片。";
            void compare();
        }

        function addImages(files) {
            if (busy || writing) return;
            let rejected = 0;
            let accepted = 0;
            for (const item of files) {
                if (!item || !["image/png", "image/jpeg", "image/webp"].includes(item.type) ||
                    item.size > maxImageBytes || images.length >= engine.MAX_ROWS) {
                    rejected++;
                    continue;
                }
                const number = nextImageNumber++;
                const url = URL.createObjectURL(item);
                const card = document.createElement("li");
                card.className = "inbound-image-item";
                const img = document.createElement("img");
                img.src = url;
                img.alt = `第 ${number} 張入庫圖片`;
                img.loading = "lazy";
                const footer = document.createElement("div");
                footer.className = "inbound-image-item-footer";
                const caption = document.createElement("span");
                caption.textContent = `第 ${number} 張・待辨識`;
                const remove = document.createElement("button");
                remove.type = "button";
                remove.dataset.ocrRemove = "";
                remove.className = "inbound-button-danger";
                remove.textContent = "移除";
                remove.setAttribute("aria-label", `移除第 ${number} 張圖片`);
                footer.append(caption, remove);
                card.append(img, footer);
                imageList.append(card);
                const image = {number, url, card, caption, pending: true};
                remove.addEventListener("click", () => removeImage(image));
                images.push(image);
                accepted++;
            }
            if (accepted) {
                invalidateMatch();
                if (body.rows.length) matchStatus.textContent = "請先完成新增圖片的辨識。";
            }
            if (accepted || rejected) {
                status.textContent = `目前有 ${images.length} 張圖片。` + (rejected
                    ? ` 略過 ${rejected} 張。每批最多 ${engine.MAX_ROWS} 張，每張須為 16 MB 以下的 PNG、JPG 或 WebP。`
                    : "");
            }
            syncControls();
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

        function readBoxes(source) {
            const {naturalWidth: width, naturalHeight: height} = source;
            if (!width || !height || width * height > 24_000_000) return null;
            const canvas = document.createElement("canvas");
            canvas.width = width;
            canvas.height = height;
            const context = canvas.getContext("2d", {alpha: false, willReadFrequently: true});
            context.fillStyle = "#fff";
            context.fillRect(0, 0, canvas.width, canvas.height);
            context.drawImage(source, 0, 0);
            const boxes = engine.findOrderBoxes(context.getImageData(0, 0, width, height));
            canvas.width = canvas.height = 1;
            return boxes;
        }

        async function readImage(image) {
            const source = new Image();
            source.src = image.url;
            await source.decode();
            return source;
        }

        function requireManual(image, reason) {
            appendRow({}, image.number);
            image.caption.textContent = `第 ${image.number} 張・${reason}`;
            image.pending = false;
        }

        async function recognize() {
            if (busy || writing || !images.some(image => image.pending)) return;
            invalidateMatch();
            busy = true;
            syncControls();
            let worker;
            let reachedLimit = false;
            let failed = false;
            try {
                for (const image of images.filter(item => item.pending)) {
                    if (!root.isConnected) return;
                    if (body.rows.length >= engine.MAX_ROWS) {
                        reachedLimit = true;
                        break;
                    }
                    status.textContent = `處理第 ${image.number} 張圖片…`;
                    let source;
                    let boxes;
                    try {
                        source = await readImage(image);
                        boxes = readBoxes(source);
                    } catch {
                        requireManual(image, "無法讀取");
                        continue;
                    }
                    if (!boxes?.length) {
                        requireManual(image, boxes ? "找不到完整框" : "尺寸過大");
                        continue;
                    }
                    if (body.rows.length + boxes.length > engine.MAX_ROWS) {
                        reachedLimit = true;
                        break;
                    }
                    if (!worker) {
                        status.textContent = "正在啟動畫面辨識…";
                        worker = await window.Tesseract.createWorker("eng", 1, {
                            workerPath: new URL("worker.min.js", assets).href,
                            corePath: new URL("tesseract-core-lstm.js", assets).href,
                            langPath: assets.href.replace(/\/$/, ""),
                            workerBlobURL: false,
                        });
                    }
                    const rows = await engine.recognizeBoxes(
                        worker, boxes, source.naturalWidth,
                        rect => cropFrom(source, rect),
                        (done, total) => {
                            status.textContent = `第 ${image.number} 張・辨識第 ${done}／${total} 框…`;
                        },
                    );
                    if (!root.isConnected) return;
                    rows.forEach(row => appendRow(row, image.number));
                    image.pending = false;
                    image.caption.textContent = `第 ${image.number} 張・${rows.length} 筆`;
                }
            } catch {
                failed = true;
            } finally {
                if (worker) {
                    try { await worker.terminate(); } catch { /* Worker already closed. */ }
                }
                busy = false;
                syncControls();
                if (root.isConnected) {
                    editor.hidden = body.rows.length === 0 && !failed;
                    status.textContent = reachedLimit
                        ? `一批最多 ${engine.MAX_ROWS} 筆。請移除部分圖片或訂單後繼續辨識。`
                        : failed
                            ? "尚有圖片未辨識完成，可再按辨識，已辨識的結果會保留。"
                            : `目前有 ${body.rows.length} 筆辨識結果。`;
                    void compare();
                }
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
            addImages(Array.from(event.dataTransfer.files));
        });
        file.addEventListener("change", () => {
            const chosen = Array.from(file.files);
            file.value = "";
            addImages(chosen);
        });
        button.addEventListener("click", recognize);
        add.addEventListener("click", () => {
            if (body.rows.length >= engine.MAX_ROWS) {
                status.textContent = "每批最多 100 筆。";
                return;
            }
            const row = appendRow({});
            invalidateMatch();
            openEditor(row);
        });
        retry.addEventListener("click", compare);
        field("edit-close").addEventListener("click", () => dialog.close());
        field("edit-remove").addEventListener("click", () => {
            if (!editingRow) return;
            editingRow.remove();
            dialog.close();
        });
        dialog.addEventListener("close", () => {
            if (editingRow) {
                const item = details.get(editingRow);
                // A new manual row that was cancelled has no data to keep.
                if (!item.tracking && !item.weight && !editingRow.dataset.imageNumber) editingRow.remove();
                editingRow = null;
            }
            void compare();
        });
        field("edit-form").addEventListener("submit", event => {
            event.preventDefault();
            if (!editingRow) return;
            if (engine.toInboundLine(editTracking.value, editWeight.value) === null) {
                editStatus.textContent = "請填寫正確的物流單號和公斤數。";
                editStatus.hidden = false;
                return;
            }
            const item = details.get(editingRow);
            item.tracking = editTracking.value.normalize("NFKC").trim().toUpperCase();
            item.weight = editWeight.value.normalize("NFKC").trim().replace(",", ".");
            writeReviewCells(item);
            dialog.close();
        });
        form.addEventListener("submit", event => {
            if (!message.value || busy || writing) {
                event.preventDefault();
                event.stopImmediatePropagation();
            }
        }, true);
        form.addEventListener("htmx:beforeRequest", () => {
            writing = true;
            syncControls();
        });
        form.addEventListener("htmx:afterRequest", () => {
            writing = false;
            syncControls();
        });

        const panel = {
            addImages,
            dispose() {
                invalidateMatch();
                for (const image of images) URL.revokeObjectURL(image.url);
            },
        };
        panels.set(root, panel);
        return panel;
    }

    document.addEventListener("paste", event => {
        const root = event.target.closest?.(panelSelector);
        if (!root || event.target.matches?.("input, textarea")) return;
        const items = Array.from(event.clipboardData?.items || []);
        const fromItems = items.filter(item => item.type.startsWith("image/"))
            .map(item => item.getAsFile()).filter(Boolean);
        const images = fromItems.length ? fromItems
            : Array.from(event.clipboardData?.files || []).filter(item => item.type.startsWith("image/"));
        if (!images.length) return;
        event.preventDefault();
        initialize(root).addImages(images);
    });
    function mountPanels() { document.querySelectorAll(panelSelector).forEach(initialize); }
    document.addEventListener("htmx:beforeCleanupElement", event => {
        panels.get(event.detail.elt)?.dispose();
    });
    document.addEventListener("htmx:afterSwap", mountPanels);
    mountPanels();
})();
