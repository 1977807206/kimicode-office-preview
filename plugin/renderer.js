const SERVICE_PORTS = [17891, 17892, 17893, 17894, 17895];
const EXT_MAP = {
  ".doc": "word", ".docx": "word", ".docm": "word", ".rtf": "word",
  ".xls": "excel", ".xlsx": "excel", ".xlsm": "excel",
  ".ppt": "ppt", ".pptx": "ppt",
};
const FILE_ICON_PATH = "M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z M14 2v6h6";

const CSS = `
.okp-root { display:flex; flex-direction:column; width:100%; height:100%; min-height:0; max-height:calc(100vh - 96px); overflow:hidden; font-size:13px; line-height:1.45; color:inherit; box-sizing:border-box; }
.okp-root *, .okp-root *::before, .okp-root *::after { box-sizing:border-box; }
.okp-toolbar { display:flex; align-items:center; flex-wrap:wrap; gap:6px; padding:8px 10px; border-bottom:1px solid rgba(128,128,128,0.2); flex-shrink:0; }
.okp-name { font-weight:600; flex:1 1 120px; min-width:0; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
.okp-btn { background:rgba(128,128,128,0.12); color:inherit; border:1px solid rgba(128,128,128,0.2); border-radius:6px; padding:4px 10px; font-size:12px; cursor:pointer; white-space:nowrap; transition:background .15s; }
.okp-btn:hover { background:rgba(128,128,128,0.22); }
.okp-btn:disabled { opacity:0.5; cursor:not-allowed; }
.okp-btn-primary { background:#2563eb; color:#fff; border-color:#2563eb; font-weight:500; }
.okp-btn-primary:hover { background:#1d4ed8; }
.okp-input { background:transparent; color:inherit; border:1px solid rgba(128,128,128,0.3); border-radius:6px; padding:5px 8px; font-size:12px; outline:none; min-width:0; }
.okp-input:focus { border-color:#2563eb; }
.okp-status { padding:5px 10px; font-size:12px; opacity:0.82; flex-shrink:0; border-bottom:1px solid rgba(128,128,128,0.1); display:flex; align-items:center; gap:6px; }
.okp-dot { width:7px; height:7px; border-radius:50%; display:inline-block; flex-shrink:0; }
.okp-dot-green { background:#22c55e; }
.okp-dot-amber { background:#eab308; }
.okp-dot-red { background:#ef4444; }
.okp-content { flex:1; min-height:0; overflow:auto; position:relative; }
.okp-pad { padding:14px 14px 24px; }
.okp-card { border:1px solid rgba(128,128,128,0.2); border-radius:8px; padding:12px; margin-bottom:12px; background:rgba(128,128,128,0.04); }
.okp-title { font-weight:600; font-size:13px; margin-bottom:6px; }
.okp-muted { font-size:12px; opacity:0.7; margin-bottom:10px; }
.okp-row { display:flex; gap:8px; align-items:center; flex-wrap:wrap; }
.okp-page { margin:12px auto; background:#fff; box-shadow:0 1px 6px rgba(0,0,0,0.18); position:relative; overflow:hidden; border-radius:2px; }
.okp-page img { display:block; width:100%; height:auto; }
.okp-page-tag { position:absolute; right:6px; bottom:6px; background:rgba(0,0,0,0.5); color:#fff; font-size:11px; padding:1px 6px; border-radius:4px; pointer-events:none; }
.okp-sheet-bar { display:flex; align-items:center; gap:4px; overflow-x:auto; padding:6px 8px; border-top:1px solid rgba(128,128,128,0.2); flex-shrink:0; background:rgba(128,128,128,0.04); }
.okp-sheet-tab { padding:3px 10px; font-size:12px; border-radius:5px; cursor:pointer; white-space:nowrap; background:transparent; color:inherit; border:1px solid transparent; }
.okp-sheet-tab.active { background:rgba(37,99,235,0.14); border-color:rgba(37,99,235,0.4); font-weight:600; }
.okp-visual-card { margin:10px 12px; padding:8px; border:1px solid rgba(128,128,128,0.2); border-radius:8px; background:#fff; }
.okp-visual-card img { max-width:100%; height:auto; display:block; margin:0 auto; }
.okp-visual-title { font-size:12px; color:#374151; font-weight:600; margin-bottom:4px; }
.okp-recent-item { display:flex; align-items:center; gap:6px; padding:7px 8px; border-radius:6px; cursor:pointer; }
.okp-recent-item:hover { background:rgba(128,128,128,0.12); }
.okp-drop-active { outline:2px dashed #2563eb; outline-offset:-4px; background:rgba(37,99,235,0.06); }
.okp-msg-office-link { cursor:pointer !important; text-decoration:underline !important; text-decoration-style:dotted !important; text-underline-offset:3px !important; }
`;

function h(tag, attrs = {}, ...children) {
  const node = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (v == null || v === false) continue;
    if (k === "class") node.className = v;
    else if (k === "style" && typeof v === "object") Object.assign(node.style, v);
    else if (k.startsWith("on") && typeof v === "function") node.addEventListener(k.slice(2).toLowerCase(), v);
    else node.setAttribute(k, v === true ? "" : String(v));
  }
  for (const c of children.flat()) {
    if (c == null || c === false) continue;
    node.appendChild(typeof c === "string" || typeof c === "number" ? document.createTextNode(String(c)) : c);
  }
  return node;
}

function fileExt(p) {
  const m = /\.[^.\\/]+$/.exec(p || "");
  return m ? m[0].toLowerCase() : "";
}

function fileNameOf(p) {
  return (p || "").split(/[\\/]/).pop() || p;
}

export async function activate(ctx) {
  let disposed = false;
  let serviceBase = null;
  let pendingHomeNotice = null;
  let probingPromise = null;
  let homeHandle = null;
  const fileTabs = new Map();
  const cleanups = [];

  const styleEl = h("style", { "data-ekdp-owned": "1" });
  styleEl.textContent = CSS;
  document.head.appendChild(styleEl);
  cleanups.push(() => styleEl.remove());

  const storedPort = await Promise.resolve(ctx.storage?.get?.("servicePort")).catch(() => undefined);

  function rawFetch(url, options = {}, timeoutMs = 20000) {
    return new Promise((resolve, reject) => {
      const controller = new AbortController();
      const timer = setTimeout(() => {
        controller.abort();
        reject(new Error("请求超时"));
      }, timeoutMs);
      Promise.resolve(ctx.net.fetch(url, options, { signal: controller.signal }))
        .then((res) => {
          clearTimeout(timer);
          resolve(res);
        }, (err) => {
          clearTimeout(timer);
          reject(err);
        });
    });
  }

  async function probePort(port) {
    try {
      const res = await rawFetch(`http://127.0.0.1:${port}/api/status`, {
        method: "GET",
        headers: { "X-Office-Preview": "1" },
      }, 2200);
      const data = JSON.parse(res.body || "{}");
      if (res.status === 200 && data && data.app === "office-preview-service") {
        return { port, base: `http://127.0.0.1:${port}`, status: data };
      }
    } catch {
      return null;
    }
    return null;
  }

  async function findService(force = false) {
    if (disposed) throw new Error("插件已停用");
    if (serviceBase && !force) return serviceBase;
    if (probingPromise) return probingPromise;
    probingPromise = (async () => {
      const candidates = [];
      if (storedPort) candidates.push(Number(storedPort));
      for (const p of SERVICE_PORTS) if (!candidates.includes(p)) candidates.push(p);
      const results = await Promise.all(candidates.map(probePort));
      const hit = results.find(Boolean);
      if (!hit) throw new Error("未连接到本地预览服务（端口 17891）。请确认 OfficePreviewService 服务已在后台运行。");
      serviceBase = hit.base;
      ctx.storage?.set?.("servicePort", hit.port);
      return serviceBase;
    })().finally(() => { probingPromise = null; });
    return probingPromise;
  }

  async function api(path, body = null, timeoutMs = 90000) {
    const base = await findService(false);
    const init = {
      method: body == null ? "GET" : "POST",
      headers: { "X-Office-Preview": "1" },
    };
    if (body != null) {
      init.headers["Content-Type"] = "application/json";
      init.body = JSON.stringify(body);
    }
    let res;
    try {
      res = await rawFetch(base + path, init, timeoutMs);
    } catch (err) {
      serviceBase = null;
      throw new Error(err?.message || "本地服务连接中断");
    }
    let data = null;
    try { data = JSON.parse(res.body || "{}"); } catch { data = null; }
    if (res.status < 200 || res.status >= 300 || !data || data.ok === false) {
      throw new Error(data?.error || `HTTP ${res.status}`);
    }
    return data;
  }

  async function getRecent() {
    try {
      const list = await ctx.storage?.get?.("recentFiles");
      return Array.isArray(list) ? list : [];
    } catch { return []; }
  }

  async function pushRecent(p) {
    try {
      const list = await getRecent();
      const norm = p.toLowerCase();
      const next = [{ path: p, name: fileNameOf(p), at: Date.now() }, ...list.filter((x) => (x.path || "").toLowerCase() !== norm)].slice(0, 20);
      await ctx.storage?.set?.("recentFiles", next);
    } catch { /* storage optional */ }
  }

  let workspaceApi = null;
  const pendingOpenPaths = [];

  function openFile(p) {
    if (!p) return;
    const ext = fileExt(p);
    if (!EXT_MAP[ext]) {
      throw new Error("仅支持 Word / Excel / PowerPoint 文件（当前为 " + (ext || "未知") + "）");
    }
    void pushRecent(p);
    if (!workspaceApi) openHome();
    if (workspaceApi) workspaceApi.openFile(p);
    else pendingOpenPaths.push(p);
  }

  async function stageDrop(event) {
    event.preventDefault();
    const files = event.dataTransfer?.files;
    if (!files || !files.length || !ctx.attachments?.stage) return;
    try {
      const staged = await ctx.attachments.stage(files);
      try {
        const paths = (staged?.files || []).map((f) => f.path).filter(Boolean);
        const officePaths = paths.filter((p) => EXT_MAP[fileExt(p)]);
        if (officePaths.length) openFile(officePaths[0]);
      } finally {
        if (staged?.batch) ctx.attachments.release(staged.batch).catch(() => {});
      }
    } catch (e) {
      ctx.log?.("warn", "拖入文件解析失败：" + (e?.message || e));
    }
  }

  function attachDropHandlers(el, onError) {
    const over = (ev) => { ev.preventDefault(); el.classList.add("okp-drop-active"); };
    const leave = (ev) => { if (!el.contains(ev.relatedTarget)) el.classList.remove("okp-drop-active"); };
    const drop = (ev) => { el.classList.remove("okp-drop-active"); stageDrop(ev).catch(onError); };
    el.addEventListener("dragover", over);
    el.addEventListener("dragleave", leave);
    el.addEventListener("drop", drop);
    return () => {
      el.removeEventListener("dragover", over);
      el.removeEventListener("dragleave", leave);
      el.removeEventListener("drop", drop);
    };
  }

  function createHomeView(el) {
    el.replaceChildren();
    let closed = false;
    const root = h("div", { class: "okp-root", "data-ekdp-owned": "1" });

    const statusDot = h("span", { class: "okp-dot okp-dot-amber" });
    const statusText = h("span", {}, "正在连接本地预览服务…");
    const statusBar = h("div", { class: "okp-status" }, statusDot, statusText);

    const pickBtn = h("button", {
      class: "okp-btn okp-btn-primary",
      onclick: async () => {
        pickBtn.disabled = true;
        const old = pickBtn.textContent;
        try {
          if (typeof window.kimiDesktop?.showOpenDialog === "function") {
            const res = await window.kimiDesktop.showOpenDialog({
              title: "选择要预览的 Office 文件",
              properties: ["openFile"],
              filters: [
                { name: "Office 文档", extensions: ["docx", "doc", "docm", "xlsx", "xls", "xlsm", "pptx", "ppt"] },
                { name: "Word 文档", extensions: ["docx", "doc", "docm"] },
                { name: "Excel 工作簿", extensions: ["xlsx", "xls", "xlsm"] },
                { name: "PowerPoint 演示文稿", extensions: ["pptx", "ppt"] },
              ],
            });
            if (res && !res.canceled && Array.isArray(res.filePaths) && res.filePaths[0]) {
              openFile(res.filePaths[0]);
            } else {
              setHomeMsg("未选择文件。");
            }
            return;
          }
          pickBtn.textContent = "请在弹出窗口中选择…";
          setHomeMsg("已打开系统文件选择框，选好文件后自动在此预览。");
          const res = await api("/api/pick-file", {}, 90000);
          if (res.path) openFile(res.path);
          else setHomeMsg("未选择文件。");
        } catch (e) {
          setHomeMsg("打开选择框失败：" + (e?.message || e), true);
        } finally {
          pickBtn.disabled = false;
          pickBtn.textContent = old;
        }
      },
    }, "选择 Office 文件…");

    const pathInput = h("input", { class: "okp-input", placeholder: "粘贴文件路径后回车打开（.docx / .xlsx / .pptx）…", style: { flex: "1 1 160px" } });
    const openPathBtn = h("button", {
      class: "okp-btn",
      onclick: () => {
        try {
          openFile(pathInput.value.trim().replace(/^"|"$/g, ""));
          pathInput.value = "";
          setHomeMsg("可直接点击上方按钮选择文件，或把 Office 文件拖进这个面板。");
        } catch (e) { setHomeMsg(e.message, true); }
      },
    }, "打开");
    pathInput.addEventListener("keydown", (ev) => { if (ev.key === "Enter") openPathBtn.click(); });

    const msgLine = h("div", { class: "okp-muted" }, "可直接点击上方按钮选择文件，或把 Office 文件拖进这个面板。");
    function setHomeMsg(text, isErr = false) {
      msgLine.textContent = text;
      msgLine.style.color = isErr ? "#ef4444" : "";
    }
    if (pendingHomeNotice) {
      setHomeMsg(pendingHomeNotice, true);
      pendingHomeNotice = null;
    }

    const recentList = h("div");
    async function renderRecent() {
      const items = await getRecent();
      recentList.replaceChildren();
      if (!items.length) {
        recentList.appendChild(h("div", { class: "okp-muted" }, "最近打开的文件会显示在这里。"));
        return;
      }
      for (const item of items) {
        const row = h("div", { class: "okp-recent-item", title: item.path },
          h("span", { style: { flex: "1", minWidth: "0", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" } }, item.name || fileNameOf(item.path)),
          h("button", {
            class: "okp-btn",
            style: { padding: "1px 6px" },
            onclick: async (ev) => {
              ev.stopPropagation();
              const rest = (await getRecent()).filter((x) => x.path !== item.path);
              await ctx.storage?.set?.("recentFiles", rest);
              renderRecent();
            },
          }, "×"),
        );
        row.addEventListener("click", () => {
          try { openFile(item.path); } catch (e) { setHomeMsg(e.message, true); }
        });
        recentList.appendChild(row);
      }
    }
    void renderRecent();

    root.appendChild(h("div", { class: "okp-toolbar" }, h("span", { class: "okp-name" }, "Office 文件预览")));
    root.appendChild(statusBar);
    const content = h("div", { class: "okp-content" });
    content.appendChild(h("div", { class: "okp-pad" },
      h("div", { class: "okp-card" },
        h("div", { class: "okp-title" }, "打开文件"),
        pickBtn,
        h("div", { style: { height: "10px" } }),
        h("div", { class: "okp-row" }, pathInput, openPathBtn),
        h("div", { style: { height: "8px" } }),
        msgLine,
      ),
      h("div", { class: "okp-card" },
        h("div", { class: "okp-title" }, "最近打开"),
        recentList,
      ),
      h("div", { class: "okp-card" },
        h("div", { class: "okp-title" }, "预览方式说明"),
        h("div", { class: "okp-muted", style: { marginBottom: "4px" } }, "· Word（doc/docx）：后台 Word 内核转 PDF 高保真渲染，二次打开走缓存秒开。"),
        h("div", { class: "okp-muted", style: { marginBottom: "4px" } }, "· Excel（xlsx/xls）：直接读取表格样式与公式结果，含原生图表渲染图与嵌入图片，不分页切割。"),
        h("div", { class: "okp-muted", style: { marginBottom: "4px" } }, "· PPT（ppt/pptx）：按需调用 PowerPoint 转 PDF，转完自动关闭 PPT 进程。"),
        h("div", { class: "okp-muted" }, "· 全程只读不改原文件。文件在本地修改保存后，预览会在几秒内自动刷新。"),
      ),
    ));
    root.appendChild(content);
    el.appendChild(root);
    const detachDrop = attachDropHandlers(root, (e) => setHomeMsg("拖入打开失败：" + e.message, true));

    async function refreshWordStatus() {
      if (closed) return;
      try {
        const base = await findService(false);
        const res = await rawFetch(base + "/api/status", { method: "GET", headers: { "X-Office-Preview": "1" } }, 3000);
        const s = JSON.parse(res.body || "{}");
        if (closed) return;
        if (s.wordReady) {
          statusDot.className = "okp-dot okp-dot-green";
          statusText.textContent = `Word 内核已就绪（已静默预热${s.wordPrewarmMs != null ? "，预热耗时 " + (s.wordPrewarmMs / 1000).toFixed(1) + "s" : ""}）`;
        } else if (s.wordPhase === "prewarming") {
          statusDot.className = "okp-dot okp-dot-amber";
          statusText.textContent = "Word 内核正在后台预热…";
        } else if (s.wordPhase === "waiting-core") {
          statusDot.className = "okp-dot okp-dot-amber";
          statusText.textContent = "等待 KimiCode+ 核心启动后开始预热 Word…";
        } else {
          statusDot.className = "okp-dot okp-dot-amber";
          statusText.textContent = "Word 内核尚未预热，首次打开 Word 时会自动启动";
        }
      } catch (e) {
        if (closed) return;
        serviceBase = null;
        statusDot.className = "okp-dot okp-dot-red";
        statusText.textContent = e.message || "预览服务未连接";
      }
    }
    void refreshWordStatus();
    const timer = setInterval(refreshWordStatus, 4000);
    return {
      dispose: () => { closed = true; clearInterval(timer); detachDrop(); },
      refreshRecent: () => { void renderRecent(); },
    };
  }

  function createFileView(el, path) {
    let disposed = false;
    let loadSeq = 0;
    let mtimeNs = 0;
    let loading = false;
    let pdfScale = 1;
    const isExcel = EXT_MAP[fileExt(path)] === "excel";
    let sheetIndex = -1;
    let maxRowsLoaded = 120;
    let xlsxMeta = null;
    let lastPdfInfo = null;
    let pageBlocks = [];

    const nameEl = h("span", { class: "okp-name", title: path }, fileNameOf(path));
    const statusDot = h("span", { class: "okp-dot okp-dot-amber" });
    const statusText = h("span", {}, "准备加载…");
    const statusBar = h("div", { class: "okp-status" }, statusDot, statusText);
    const content = h("div", { class: "okp-content" });
    const bottomBar = h("div", { class: "okp-sheet-bar" });

    const toolbar = h("div", { class: "okp-toolbar" }, nameEl);
    if (!isExcel) {
      toolbar.appendChild(h("button", { class: "okp-btn", onclick: () => zoomBy(-0.2) }, "缩小"));
      toolbar.appendChild(h("button", { class: "okp-btn", onclick: () => zoomBy(0.2) }, "放大"));
    }
    const refreshBtn = h("button", { class: "okp-btn", onclick: () => load({ force: true, keepScroll: true }) }, "刷新");
    const extBtn = h("button", {
      class: "okp-btn",
      onclick: async () => {
        try { await api("/api/open-external", { path }); } catch (e) { setStatus(e.message, true); }
      },
    }, isExcel ? "用 Excel 打开" : "用 Office 打开");
    toolbar.appendChild(refreshBtn);
    toolbar.appendChild(extBtn);

    const root = h("div", { class: "okp-root", "data-ekdp-owned": "1" }, toolbar, statusBar, content);
    if (isExcel) root.appendChild(bottomBar);
    el.replaceChildren(root);

    function setStatus(text, isErr = false, ok = false) {
      statusText.textContent = text;
      statusDot.className = "okp-dot " + (isErr ? "okp-dot-red" : ok ? "okp-dot-green" : "okp-dot-amber");
    }

    function zoomBy(delta) {
      pdfScale = Math.max(0.6, Math.min(2.6, Math.round((pdfScale + delta) * 10) / 10));
      if (lastPdfInfo) renderPdf(lastPdfInfo, content.scrollTop);
    }

    async function renderPdf(info, keepScroll = 0) {
      lastPdfInfo = info;
      const seq = ++pageRenderSeq;
      for (const ob of cleanupsPdfObservers) if (ob) ob.disconnect();
      cleanupsPdfObservers.clear();
      content.replaceChildren();
      pageBlocks = [];

      const availCssW = Math.max(280, Math.min(900, (content.clientWidth || 640) - 28));
      const cssW = Math.round(availCssW * pdfScale);
      const dpr = window.devicePixelRatio || 1;
      const approxZoom = Math.max(1.6, Math.min(3.5, (cssW * dpr * 1.2) / 595));

      const firstData = await api(`/api/pdf/page?key=${info.key}&page=1&zoom=${approxZoom.toFixed(2)}`, null, 60000).catch((e) => {
        setStatus("页面渲染失败：" + (e?.message || e), true);
        return null;
      });
      if (seq !== pageRenderSeq || disposed || !firstData) return;

      const ratio = firstData.width / firstData.height;
      const estH = Math.round(cssW / ratio);
      const renderZoom = Math.round(Math.max(1.6, Math.min(3.5, (cssW * dpr * 1.2) / (firstData.width / firstData.zoom))) * 100) / 100;

      const fillImage = (block, data) => {
        block.wrap.style.height = "auto";
        block.wrap.replaceChildren(
          h("img", { src: `data:image/png;base64,${data.pngBase64}`, alt: `第 ${data.page} 页` }),
          h("span", { class: "okp-page-tag" }, `${data.page} / ${info.pageCount}`),
        );
        block.loaded = true;
        block.loading = false;
      };

      const loadOne = async (idx) => {
        const block = pageBlocks[idx];
        if (!block || block.loaded || block.loading || seq !== pageRenderSeq || disposed) return;
        block.loading = true;
        try {
          const data = await api(`/api/pdf/page?key=${info.key}&page=${idx + 1}&zoom=${renderZoom}`, null, 60000);
          if (seq !== pageRenderSeq || disposed) return;
          fillImage(block, data);
        } catch (e) {
          if (seq !== pageRenderSeq || disposed) return;
          block.wrap.querySelector(".okp-loading").textContent = `第 ${idx + 1} 页加载失败：${e.message}`;
          block.loading = false;
        }
      };

      for (let i = 0; i < info.pageCount; i++) {
        const wrap = h("div", { class: "okp-page", style: { width: `${cssW}px`, maxWidth: "none", height: `${estH}px` } },
          h("div", { class: "okp-loading", style: { display: "flex", alignItems: "center", justifyContent: "center", height: "100%", color: "#6b7280" } }, `第 ${i + 1} 页加载中…`),
          h("span", { class: "okp-page-tag" }, `${i + 1} / ${info.pageCount}`),
        );
        const block = { holder: wrap, wrap, loading: false, loaded: false };
        pageBlocks.push(block);
        content.appendChild(wrap);
      }

      fillImage(pageBlocks[0], firstData);
      content.scrollTop = keepScroll || 0;

      if ("IntersectionObserver" in window) {
        const observer = new IntersectionObserver((entries) => {
          for (const ent of entries) {
            if (ent.isIntersecting) {
              const idx = pageBlocks.findIndex((b) => b.holder === ent.target);
              if (idx >= 0) loadOne(idx);
            }
          }
        }, { root: content, rootMargin: "600px" });
        for (const b of pageBlocks) if (!b.loaded) observer.observe(b.holder);
        cleanupsPdfObservers.add(observer);
      } else {
        for (let i = 1; i < pageBlocks.length; i++) loadOne(i);
      }
    }

    let pageRenderSeq = 0;
    const cleanupsPdfObservers = new Set();

    async function renderExcel(meta, keepScroll = 0) {
      xlsxMeta = meta;
      if (sheetIndex < 0 || sheetIndex >= meta.sheets.length) {
        const firstVisible = meta.sheets.find((s) => !s.hidden);
        sheetIndex = firstVisible ? firstVisible.index : 0;
      }
      bottomBar.replaceChildren();
      for (const sh of meta.sheets) {
        if (sh.hidden) continue;
        const label = sh.name + (sh.hasCharts || sh.hasImages ? " *" : "");
        bottomBar.appendChild(h("button", {
          class: "okp-sheet-tab" + (sh.index === sheetIndex ? " active" : ""),
          title: sh.hasCharts ? "包含图表（带 * 标记）" : "",
          onclick: () => {
            if (sheetIndex === sh.index) return;
            sheetIndex = sh.index;
            maxRowsLoaded = 120;
            load({ useMeta: meta });
          },
        }, label));
      }

      const data = await api("/api/xlsx/rows", { path, sheetIndex, startRow: 1, maxRows: maxRowsLoaded }, 60000);
      if (disposed) return;
      const shMeta = meta.sheets.find((s) => s.index === sheetIndex) || meta.sheets[0];
      const frag = document.createElement("div");

      if (shMeta.hasCharts || shMeta.hasImages) {
        const visBox = h("div", {},
          h("div", { class: "okp-muted", style: { margin: "8px 12px 0" } }, shMeta.hasCharts ? "工作表图表（实时按表内数据绘制，图表下方为明细表格）：" : "工作表嵌入图片："),
        );
        frag.appendChild(visBox);
        api("/api/xlsx/visuals", { path, sheetIndex }, 60000).then((vres) => {
          if (disposed || !visBox.isConnected) return;
          for (const v of vres.visuals || []) {
            visBox.appendChild(h("div", { class: "okp-visual-card" },
              h("div", { class: "okp-visual-title" }, v.title || (v.kind === "chart" ? "图表" : "图片")),
              h("img", { src: `data:image/png;base64,${v.pngBase64}`, alt: v.title || "预览图" }),
            ));
          }
          if (!(vres.visuals || []).length) visBox.remove();
        }).catch(() => { if (visBox.isConnected) visBox.remove(); });
      }

      const tableWrap = h("div", { style: { overflow: "visible", background: "#fff", color: "#111827" } });
      const table = h("table", { style: { borderCollapse: "collapse", tableLayout: "fixed", background: "#fff", color: "#111827", fontFamily: '"Microsoft YaHei", "Segoe UI", sans-serif' } });
      const maxCol = Math.max(1, data.maxCol || shMeta.maxCol || 1);
      const colgroup = h("colgroup");
      for (let c = 1; c <= maxCol; c++) {
        const w = shMeta.colWidths?.[String(c)] || 96;
        colgroup.appendChild(h("col", { style: { width: `${w}px` } }));
      }
      table.appendChild(colgroup);
      const tbody = h("tbody");

      const mergeOrigin = new Map();
      const covered = new Set();
      for (const m of data.merges || []) {
        mergeOrigin.set(`${m.r},${m.c}`, m);
        for (let rr = m.r; rr < m.r + m.rs; rr++) {
          for (let cc = m.c; cc < m.c + m.cs; cc++) {
            if (rr !== m.r || cc !== m.c) covered.add(`${rr},${cc}`);
          }
        }
      }
      const cellMaps = new Map();
      for (const row of data.rows) cellMaps.set(row.r, new Map(row.cells.map((c) => [c.c, c])));

      const stickyCount = Math.min(Math.max(shMeta.freezeRow || 0, 1), 2);
      for (const row of data.rows) {
        if (row.hidden) continue;
        const tr = h("tr", row.h ? { style: { height: `${Math.round(row.h * 1.33)}px` } } : {});
        const cellMap = cellMaps.get(row.r);
        for (let c = 1; c <= maxCol; c++) {
          const k = `${row.r},${c}`;
          if (covered.has(k)) continue;
          const cd = cellMap.get(c);
          const st = data.styles[cd ? cd.s : 0] || {};
          const m = mergeOrigin.get(k);
          const css = {
            border: st.bd ? `1px solid ${st.bdc || "#9ca3af"}` : "1px solid #e5e7eb",
            padding: "3px 6px",
            overflow: "hidden",
            textOverflow: "ellipsis",
            whiteSpace: st.wrap ? "pre-wrap" : "pre",
            verticalAlign: st.va === "top" ? "top" : st.va === "bottom" ? "bottom" : "middle",
            fontSize: st.fs ? `${st.fs}px` : "13px",
            wordBreak: st.wrap ? "break-word" : "normal",
          };
          if (st.b) css.fontWeight = "700";
          if (st.i) css.fontStyle = "italic";
          if (st.fc) css.color = st.fc;
          if (st.bg) css.backgroundColor = st.bg;
          if (st.ha) css.textAlign = st.ha === "justify" ? "justify" : st.ha;
          if (m) {
            if (m.rs > 1) css.overflow = "visible";
          }
          const td = h("td", { style: css }, cd ? cd.v : "");
          if (m) {
            if (m.rs > 1) td.rowSpan = m.rs;
            if (m.cs > 1) td.colSpan = m.cs;
          }
          if (cd?.f) td.title = `公式：${cd.f}${cd.v && cd.v !== cd.f ? "\n结果：" + cd.v : ""}`;
          else if (cd?.v) td.title = cd.v;
          tr.appendChild(td);
        }
        tbody.appendChild(tr);
      }
      table.appendChild(tbody);
      tableWrap.appendChild(table);
      frag.appendChild(tableWrap);
      frag.appendChild(h("div", { style: { padding: "10px 12px 18px", background: "transparent" } },
        h("span", { class: "okp-muted", style: { marginRight: "10px" } }, `已加载至第 ${Math.min(data.nextRow - 1, shMeta.maxRow)} 行（共 ${shMeta.maxRow} 行）`),
        data.hasMore ? h("button", { class: "okp-btn", onclick: () => { maxRowsLoaded += 200; load({ useMeta: xlsxMeta, keepScroll: content.scrollTop }); } }, "继续加载更多") : null,
      ));
      content.replaceChildren(frag);

      // sticky header rows
      const trs = Array.from(tbody.querySelectorAll("tr"));
      let topAcc = 0;
      const limit = shMeta.freezeRow > 0 ? shMeta.freezeRow : stickyCount;
      for (let i = 0; i < Math.min(limit, trs.length); i++) {
        for (const td of trs[i].children) {
          td.style.position = "sticky";
          td.style.top = `${topAcc}px`;
          td.style.zIndex = "2";
          if (!td.style.backgroundColor || td.style.backgroundColor === "transparent") td.style.backgroundColor = "#f3f4f6";
        }
        topAcc += trs[i].offsetHeight;
      }

      content.scrollTop = keepScroll || 0;
    }

    async function load(opts = {}) {
      if (disposed || loading) return;
      loading = true;
      const seq = ++loadSeq;
      const prevScroll = opts.keepScroll ? content.scrollTop : 0;
      setStatus(opts.force ? "正在重新转换…" : "正在加载预览…");
      try {
        let info;
        if (opts.useMeta) {
          info = opts.useMeta;
          info.mtimeNs = info.mtimeNs || mtimeNs;
        } else {
          info = await api("/api/open", { path, force: !!opts.force }, isExcel ? 60000 : 120000);
        }
        if (disposed || seq !== loadSeq) return;
        mtimeNs = info.mtimeNs || mtimeNs;
        if (info.mode === "xlsx") {
          xlsxMeta = info;
          setStatus("正在解析表格…");
          await renderExcel(info, prevScroll);
        } else {
          setStatus("正在渲染页面…");
          await renderPdf(info, prevScroll);
        }
        if (!disposed && seq === loadSeq) {
          setStatus(info.fromCache ? "已就绪（命中缓存）· 每 3 秒自动检测原文件更新" : "已就绪 · 每 3 秒自动检测原文件更新", false, true);
        }
      } catch (e) {
        if (!disposed && seq === loadSeq) {
          setStatus(e.message || String(e), true);
          if (!content.children.length) {
            content.appendChild(h("div", { class: "okp-pad" },
              h("div", { class: "okp-card" },
                h("div", { class: "okp-title" }, "预览加载失败"),
                h("div", { class: "okp-muted" }, e.message || String(e)),
                h("button", { class: "okp-btn okp-btn-primary", onclick: () => load({ force: true }) }, "重试"),
              ),
            ));
          }
        }
      } finally {
        loading = false;
      }
    }

    void load({ force: false });

    const pollTimer = setInterval(async () => {
      if (disposed || loading || el.closest("[hidden]")) return;
      try {
        const st = await api(`/api/stat?path=${encodeURIComponent(path)}`, null, 5000);
        if (disposed || loading || !st.exists) return;
        if (mtimeNs && st.mtimeNs !== mtimeNs) {
          await load({ force: true, keepScroll: true });
        }
      } catch { /* transient */ }
    }, 3500);

    return {
      reload: (o = {}) => load({ force: false, keepScroll: true, ...o }),
      dispose() {
        disposed = true;
        pageRenderSeq++;
        clearInterval(pollTimer);
        for (const ob of cleanupsPdfObservers) if (ob) ob.disconnect();
        cleanupsPdfObservers.clear();
      },
    };
  }

  function createWorkspaceView(el) {
    let activeKey = "__home__";
    const views = new Map();
    const root = h("div", { class: "okp-root", "data-ekdp-owned": "1", style: { maxHeight: "calc(100vh - 86px)" } });
    const tabsBar = h("div", { class: "okp-sheet-bar", style: { borderTop: "none", borderBottom: "1px solid rgba(128,128,128,0.2)" } });
    const bodyBox = h("div", { style: { flex: "1", minHeight: "0", display: "flex", flexDirection: "column", position: "relative" } });
    root.append(tabsBar, bodyBox);
    el.replaceChildren(root);

    const homeWrap = h("div", { style: { flex: "1", minHeight: "0" } });
    const homeView = createHomeView(homeWrap);
    views.set("__home__", { wrap: homeWrap, dispose: homeView?.dispose || (() => {}), refreshRecent: homeView?.refreshRecent });
    bodyBox.appendChild(homeWrap);

    function renderTabs() {
      tabsBar.replaceChildren();
      const mk = (key, label, closable) => {
        const btn = h("button", {
          class: "okp-sheet-tab" + (activeKey === key ? " active" : ""),
          style: { maxWidth: "170px", overflow: "hidden", textOverflow: "ellipsis", display: "inline-flex", alignItems: "center", gap: "6px" },
          title: key === "__home__" ? "返回首页" : key,
          onclick: () => { activeKey = key; sync(); },
        }, h("span", { style: { overflow: "hidden", textOverflow: "ellipsis" } }, label));
        if (closable) {
          btn.appendChild(h("span", {
            style: { opacity: "0.65", fontWeight: "700", padding: "0 2px" },
            onclick: (ev) => {
              ev.stopPropagation();
              closeTab(key);
            },
          }, "×"));
        }
        tabsBar.appendChild(btn);
      };
      mk("__home__", "首页", false);
      for (const [key, v] of views) {
        if (key === "__home__") continue;
        mk(key, fileNameOf(v.path), true);
      }
    }

    function sync() {
      for (const [key, v] of views) v.wrap.style.display = key === activeKey ? "flex" : "none";
      if (activeKey === "__home__") views.get("__home__")?.refreshRecent?.();
      renderTabs();
    }

    function openTabFile(path) {
      const key = path.replace(/\\/g, "/").toLowerCase();
      if (!views.has(key)) {
        const wrap = h("div", { style: { flex: "1", minHeight: "0" } });
        bodyBox.appendChild(wrap);
        const ctrl = createFileView(wrap, path);
        views.set(key, { wrap, ctrl, path, dispose: () => ctrl.dispose() });
      }
      activeKey = key;
      sync();
      homeHandle?.open?.();
    }

    function closeTab(key) {
      const v = views.get(key);
      if (!v || key === "__home__") return;
      try { v.dispose(); } catch { /* ignore */ }
      v.wrap.remove();
      views.delete(key);
      if (activeKey === key) activeKey = "__home__";
      sync();
    }

    homeWrap.style.flex = "1";
    workspaceApi = {
      openFile: openTabFile,
      openHome() { activeKey = "__home__"; sync(); homeHandle?.open?.(); },
    };
    sync();
    for (const p of pendingOpenPaths.splice(0)) openTabFile(p);
    return () => {
      if (workspaceApi?.openFile === openTabFile) workspaceApi = null;
      for (const [, v] of views) {
        try { v.dispose(); } catch { /* ignore */ }
      }
      views.clear();
    };
  }

  let outerTabObserver = null;
  let outerTabWasConnected = false;

  function watchOuterPanelClose() {
    if (outerTabObserver || typeof MutationObserver !== "function") return;
    const selector = '.ptb-tab[data-ekdp-plugin-panel="local.office-preview"]';
    const check = () => {
      if (disposed || !homeHandle) return;
      const el = document.querySelector(selector);
      const connected = !!(el && el.isConnected);
      if (connected) {
        outerTabWasConnected = true;
        return;
      }
      if (outerTabWasConnected) {
        outerTabWasConnected = false;
        const handle = homeHandle;
        homeHandle = null;
        try { handle.dispose?.(); } catch { /* ignore */ }
      }
    };
    outerTabObserver = new MutationObserver(check);
    outerTabObserver.observe(document.body, { childList: true, subtree: true });
    cleanups.push(() => { outerTabObserver?.disconnect(); outerTabObserver = null; });
  }

  function openHome() {
    if (disposed || !ctx.rightPanel?.mount) return;
    if (!homeHandle) {
      homeHandle = ctx.rightPanel.mount({
        title: "Office 预览",
        render(el) { return createWorkspaceView(el); },
      });
      watchOuterPanelClose();
    }
    homeHandle.open?.();
  }

  if (ctx.entry?.add) {
    const entryDisp = ctx.entry.add({
      id: "office-preview-entry",
      title: "Office 预览",
      icon: FILE_ICON_PATH,
      open: openHome,
    });
    cleanups.push(() => {
      try { entryDisp?.dispose?.(); } catch { /* ignore */ }
    });
  } else {
    openHome();
  }

  const OFFICE_LINK_RE = /\.(docx?|docm|rtf|xlsx?|xlsm|pptx?)(:\d+(?:-\d+)?)?$/i;

  function cleanOfficeRaw(raw) {
    let s = String(raw || "").trim().replace(/^file:\/\//i, "");
    try { if (/%[0-9a-fA-F]{2}/.test(s)) s = decodeURIComponent(s); } catch { /* keep */ }
    return s.replace(/^<|>$/g, "").trim();
  }

  function officeRawFromTarget(target) {
    if (!target || !target.closest) return "";
    if (target.closest(".okp-root") || target.closest(".ProseMirror")) return "";
    if (!target.closest(".chat, .chat-main, main, .u-turn, .a-msg, .turn")) return "";

    const fp = target.closest("[data-file-path]");
    if (fp && fp.getAttribute("data-file-kind") !== "folder" && !fp.hasAttribute("data-file-deleted")) {
      const raw = cleanOfficeRaw(fp.getAttribute("data-file-path"));
      if (OFFICE_LINK_RE.test(raw)) return raw;
    }
    const pill = target.closest(".mention-pill");
    if (pill) {
      const mp = cleanOfficeRaw(pill.getAttribute("data-mention-action-path") || pill.getAttribute("data-mention-path") || "");
      if (OFFICE_LINK_RE.test(mp)) return mp;
    }
    const a = target.closest("a[href]");
    if (a) {
      const href = cleanOfficeRaw(a.getAttribute("href") || "");
      if (OFFICE_LINK_RE.test(href)) return href;
      const txt = cleanOfficeRaw(a.textContent || "");
      if (OFFICE_LINK_RE.test(txt)) return txt;
    }
    const code = target.closest("code");
    if (code && !code.closest("pre")) {
      const txt = cleanOfficeRaw(code.textContent || "");
      if (txt.length < 500 && OFFICE_LINK_RE.test(txt)) return txt;
    }
    return "";
  }

  const onDocOfficeClick = (ev) => {
    const raw = officeRawFromTarget(ev.target);
    if (!raw) return;
    ev.preventDefault();
    ev.stopPropagation();
    if (ev.stopImmediatePropagation) ev.stopImmediatePropagation();
    try { window.getSelection()?.removeAllRanges(); } catch { /* ignore */ }
    ctx.log?.("info", "点击聊天中的 Office 文件：" + raw);
    api("/api/resolve-file", { path: raw }, 15000)
      .then((res) => {
        if (!res?.path) throw new Error("未在本地找到该文件：" + raw);
        for (const el of document.querySelectorAll(".okp-card .okp-muted")) {
          if (el.style.color === "rgb(239, 68, 68)" || el.textContent.startsWith("打开失败")) {
            el.textContent = "可直接点击上方按钮选择文件，或把 Office 文件拖进这个面板。";
            el.style.color = "";
          }
        }
        openFile(res.path);
        ctx.log?.("info", "已在预览面板打开：" + res.path);
      })
      .catch((e) => {
        const msg = "打开失败：" + (e?.message || e);
        ctx.log?.("warn", "聊天中 Office 预览" + msg);
        if (workspaceApi?.openHome) {
          pendingHomeNotice = msg;
          workspaceApi.openHome();
          const homeBox = document.querySelector('.okp-root .okp-muted');
          void homeBox;
          // update existing home view message if already mounted
          const warnEls = document.querySelectorAll('.okp-card .okp-muted');
          for (const el of warnEls) {
            if (el.textContent.startsWith("可直接点击上方按钮") || el.textContent.startsWith("打开失败") || el.textContent.startsWith("未选择文件")) {
              el.textContent = msg;
              el.style.color = "#ef4444";
            }
          }
        } else {
          pendingHomeNotice = msg;
          openHome();
        }
      });
  };

  document.addEventListener("click", onDocOfficeClick, true);
  cleanups.push(() => document.removeEventListener("click", onDocOfficeClick, true));

  cleanups.push(() => {
    for (const [, entry] of fileTabs) {
      try { entry.handle?.dispose?.(); } catch { /* ignore */ }
    }
    fileTabs.clear();
    try { homeHandle?.dispose?.(); } catch { /* ignore */ }
  });

  return {
    dispose() {
      if (disposed) return;
      disposed = true;
      for (const fn of cleanups.reverse()) {
        try { fn(); } catch { /* ignore */ }
      }
    },
  };
}
