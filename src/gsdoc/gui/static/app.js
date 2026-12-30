/* gsdoc 极简无广告前端交互逻辑 */
(() => {
  const $ = (id) => document.getElementById(id);

  // 防止在 WebView2 / 浏览器窗口空白处拖拽文件触发页面跳转
  window.addEventListener("dragover", (e) => e.preventDefault());
  window.addEventListener("drop", (e) => e.preventDefault());

  let compressLevel = "balanced";
  let stagedWatermarkId = null;
  let detectedTemplateKeys = [];

  const CONVERT_DEFAULT_TARGET = {
    ".pdf": "docx",
    ".docx": "pdf",
    ".xlsx": "csv",
    ".csv": "xlsx",
    ".md": "docx",
    ".pptx": "pdf",
  };

  function formatBytes(bytes) {
    if (!bytes || bytes <= 0) return "0 B";
    const units = ["B", "KB", "MB", "GB"];
    let i = 0;
    let val = bytes;
    while (val >= 1024 && i < units.length - 1) {
      val /= 1024;
      i++;
    }
    return `${val.toFixed(i === 0 ? 0 : 2)} ${units[i]}`;
  }

  function escapeHtml(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  async function parseJsonResponse(resp) {
    const text = await resp.text();
    try {
      return JSON.parse(text);
    } catch {
      const snippet = text.trim().slice(0, 160);
      return {
        ok: false,
        error: `服务端返回异常（HTTP ${resp.status}）：${snippet || resp.statusText || "非 JSON 响应"}`,
      };
    }
  }

  function renderResult(containerId, data) {
    const el = $(containerId);
    if (!el) return;
    if (!data) {
      el.innerHTML = "";
      return;
    }
    const cls = data.ok ? "ok" : "err";
    let html = `<div class="result-card ${cls}">`;
    html += `<div><strong>${data.ok ? "✅ 处理完成" : "❌ 处理失败"}</strong>：${escapeHtml(
      data.summary || data.error || ""
    )}</div>`;

    if (data.ok && data.input_bytes > 0 && data.output_bytes > 0) {
      if (data.action === "pdf_compress") {
        const pct = Number(data.saved_percent || 0);
        const savedText =
          pct > 0 ? `瘦身 ${pct.toFixed(1)}%（省了 ${formatBytes(data.saved_bytes)}）` : "体积未进一步缩小";
        html += `<div class="size-bar">${formatBytes(data.input_bytes)} → ${formatBytes(
          data.output_bytes
        )} · ${savedText}</div>`;
      } else {
        html += `<div class="size-bar">${formatBytes(data.input_bytes)} → ${formatBytes(
          data.output_bytes
        )}</div>`;
      }
    }

    if (Array.isArray(data.warnings) && data.warnings.length > 0) {
      html += `<div style="margin-top:6px;font-size:12.5px;opacity:0.9;">⚠️ ${data.warnings
        .map(escapeHtml)
        .join("；")}</div>`;
    }

    if (Array.isArray(data.downloads) && data.downloads.length > 0) {
      html += `<div class="download-links">`;
      for (const item of data.downloads) {
        html += `<a class="btn btn-primary" href="${escapeHtml(item.url)}" download="${escapeHtml(
          item.name
        )}">⬇️ 下载 ${escapeHtml(item.name)}</a>`;
      }
      html += `</div>`;
    }
    html += `</div>`;
    el.innerHTML = html;
  }

  function setBusy(btn, busy, text) {
    if (!btn) return;
    if (busy) {
      btn.dataset.origText = btn.textContent;
      btn.disabled = true;
      btn.textContent = text || "正在处理...";
    } else {
      btn.disabled = false;
      btn.textContent = btn.dataset.origText || btn.textContent;
    }
  }

  function formatWatermarkCandidate(c) {
    const kindLabels = {
      text: "文字水印",
      annotation: "注释/图章水印",
      image_xobject: "重复图片水印",
      header_watermark: "Word 页眉水印",
      background: "Word 页面背景",
    };
    const label = kindLabels[c.kind] || c.kind || "水印";

    let desc = "";
    if (c.kind === "image_xobject") {
      const pages = Array.isArray(c.pages) ? c.pages : [];
      const pagePreview = pages.slice(0, 8).join(", ") + (pages.length > 8 ? " 等" : "");
      const pagePart = pages.length > 0 ? `第 ${pagePreview} 页（共 ${pages.length} 页）` : "多页重复图片";
      const dimPart = c.width && c.height ? `，尺寸 ${c.width}×${c.height}` : "";
      desc = `${pagePart}${dimPart}`;
    } else if (c.kind === "background") {
      desc = `${c.member || "word/document.xml"} 页面背景底纹`;
    } else if (c.kind === "header_watermark") {
      const part = c.member || "页眉";
      const wmText = c.watermark_text ? `「${c.watermark_text}」` : `（${c.tag || "水印图形"}）`;
      desc = `${part}：${wmText}`;
    } else {
      const pagePrefix = c.page ? `第 ${c.page} 页 ` : "";
      const body = c.text ? `「${c.text}」` : c.annot_type || c.location || "水印元素";
      desc = `${pagePrefix}${body}`;
    }

    return `<li><strong>[${escapeHtml(label)}]</strong> ${escapeHtml(desc)}</li>`;
  }

  function getFileExt(filename) {
    const name = String(filename || "").toLowerCase();
    const dot = name.lastIndexOf(".");
    return dot >= 0 ? name.slice(dot) : "";
  }

  function filterDroppedFiles(fileList, acceptStr, allowMultiple) {
    const accepted = String(acceptStr || "")
      .split(",")
      .map((s) => s.trim().toLowerCase())
      .filter(Boolean);
    const allFiles = Array.from(fileList || []);
    const matched =
      accepted.length === 0
        ? allFiles
        : allFiles.filter((f) => {
            const ext = getFileExt(f.name);
            return accepted.includes(ext);
          });
    if (matched.length === 0) {
      return { files: [], rejectedCount: allFiles.length, accepted };
    }
    const chosen = allowMultiple ? matched : [matched[0]];
    return {
      files: chosen,
      rejectedCount: allFiles.length - matched.length,
      truncatedMulti: !allowMultiple && matched.length > 1,
      accepted,
    };
  }

  async function postForm(url, formData) {
    const resp = await fetch(url, { method: "POST", body: formData });
    return await parseJsonResponse(resp);
  }

  // Navigation
  document.querySelectorAll(".nav-item").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".nav-item").forEach((b) => b.classList.remove("active"));
      document.querySelectorAll(".panel").forEach((p) => p.classList.remove("active"));
      btn.classList.add("active");
      const target = $(`tab-${btn.dataset.tab}`);
      if (target) target.classList.add("active");
    });
  });

  // Segmented control for compress level
  document.querySelectorAll("#compressLevelGroup .seg-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll("#compressLevelGroup .seg-btn").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      compressLevel = btn.dataset.value;
    });
  });

  // Word template auto-inspect helper
  async function inspectWordTemplate(file) {
    const metaEl = $("tplInspectMeta");
    const fieldsEl = $("tplFieldsContainer");
    const btnFill = $("btnTplFill");
    detectedTemplateKeys = [];
    metaEl.textContent = "正在扫描 Word 模板字段...";
    fieldsEl.innerHTML = "";
    btnFill.disabled = true;
    renderResult("tplResult", null);

    const fd = new FormData();
    fd.append("file", file);
    try {
      const data = await postForm("/api/office/docx-inspect", fd);
      if (!data.ok) {
        metaEl.textContent = "";
        renderResult("tplResult", data);
        return;
      }
      const details = data.details || {};
      const placeholders = Array.isArray(details.placeholders) ? details.placeholders : [];
      const counts = details.placeholder_counts || {};
      detectedTemplateKeys = placeholders;

      const outlineSummary = `文档概览：${details.non_empty_paragraph_count ?? 0} 个非空段落 · ${
        details.heading_count ?? 0
      } 个标题 · ${details.table_count ?? 0} 个表格`;

      if (placeholders.length === 0) {
        metaEl.innerHTML = `${escapeHtml(outlineSummary)}。未检测到 <code>{{变量}}</code> 占位符，请确认模板中已使用双大括号标记。`;
        btnFill.disabled = true;
        return;
      }

      metaEl.innerHTML = `${escapeHtml(outlineSummary)} · 共识别到 <strong>${placeholders.length}</strong> 个模板变量，请填写下方内容：`;
      fieldsEl.innerHTML = placeholders
        .map((key, idx) => {
          const countHint = counts[key] ? `（出现 ${counts[key]} 次）` : "";
          const inputId = `tplField_${idx}`;
          return `<div>
            <label class="field-label" for="${inputId}">{{${escapeHtml(key)}}} <small style="font-weight:400;color:#64748b;">${escapeHtml(
              countHint
            )}</small></label>
            <input id="${inputId}" class="input tpl-var-input" data-key="${escapeHtml(
              key
            )}" placeholder="输入 ${escapeHtml(key)} 的替换内容" />
          </div>`;
        })
        .join("");
      btnFill.disabled = false;
    } catch (err) {
      metaEl.textContent = "";
      renderResult("tplResult", { ok: false, error: String(err) });
    }
  }

  // Dropzones
  document.querySelectorAll(".dropzone").forEach((zone) => {
    const input = $(zone.dataset.input);
    const hint = $(`${zone.dataset.input}Name`);
    const resultBoxId = zone.dataset.result || "";
    const allowMultiple = zone.dataset.multiple === "true";

    const updateLabel = () => {
      if (!input.files || input.files.length === 0) return;
      if (input.files.length === 1) {
        hint.textContent = `已选择：${input.files[0].name}（${formatBytes(input.files[0].size)}）`;
      } else {
        hint.textContent = `已选择 ${input.files.length} 个文件：${Array.from(input.files)
          .map((f) => f.name)
          .join("、")}`;
      }

      if (zone.dataset.input === "wmFile") {
        stagedWatermarkId = null;
        $("btnWmApply").disabled = true;
        $("wmPreviewResult").innerHTML = "";
        $("wmApplyResult").innerHTML = "";
      } else if (zone.dataset.input === "convertFile") {
        const ext = getFileExt(input.files[0].name);
        const suggested = CONVERT_DEFAULT_TARGET[ext];
        if (suggested) {
          $("convertTarget").value = suggested;
        }
      } else if (zone.dataset.input === "tplFile") {
        inspectWordTemplate(input.files[0]);
      }
    };

    zone.addEventListener("click", () => {
      // 清空 value，确保重复选择同名修改后的文件也能触发 change 事件
      input.value = "";
      input.click();
    });
    input.addEventListener("change", updateLabel);
    zone.addEventListener("dragover", (e) => {
      e.preventDefault();
      e.stopPropagation();
      zone.classList.add("dragover");
    });
    zone.addEventListener("dragleave", () => zone.classList.remove("dragover"));
    zone.addEventListener("drop", (e) => {
      e.preventDefault();
      e.stopPropagation();
      zone.classList.remove("dragover");
      const rawFiles = e.dataTransfer && e.dataTransfer.files;
      if (!rawFiles || rawFiles.length === 0) return;

      const filtered = filterDroppedFiles(rawFiles, zone.dataset.accept, allowMultiple);
      if (filtered.files.length === 0) {
        if (resultBoxId) {
          renderResult(resultBoxId, {
            ok: false,
            error: `不支持的文件类型，请拖入 ${filtered.accepted.join(" / ")} 格式的文件`,
          });
        }
        return;
      }

      try {
        const dt = new DataTransfer();
        for (const f of filtered.files) dt.items.add(f);
        input.files = dt.files;
      } catch {
        input.files = rawFiles;
      }

      if (resultBoxId && (filtered.rejectedCount > 0 || filtered.truncatedMulti)) {
        const tips = [];
        if (filtered.rejectedCount > 0) {
          tips.push(`已忽略 ${filtered.rejectedCount} 个格式不匹配的文件`);
        }
        if (filtered.truncatedMulti) {
          tips.push("此功能仅支持单个文件，已自动选中第一个");
        }
        $(resultBoxId).innerHTML = `<div class="result-card warn">ℹ️ ${escapeHtml(tips.join("；"))}</div>`;
      } else if (resultBoxId && zone.dataset.input !== "tplFile") {
        renderResult(resultBoxId, null);
      }

      updateLabel();
    });
  });

  // 1. Compress
  $("btnCompress").addEventListener("click", async () => {
    const file = $("compressFile").files[0];
    if (!file) {
      renderResult("compressResult", { ok: false, error: "请先拖入或选择一个 PDF 文件" });
      return;
    }
    const fd = new FormData();
    fd.append("file", file);
    fd.append("level", compressLevel);
    setBusy($("btnCompress"), true, "正在压缩...");
    try {
      renderResult("compressResult", await postForm("/api/pdf/compress", fd));
    } catch (err) {
      renderResult("compressResult", { ok: false, error: String(err) });
    } finally {
      setBusy($("btnCompress"), false);
    }
  });

  // 2. Merge
  $("btnMerge").addEventListener("click", async () => {
    const files = $("mergeFiles").files;
    if (!files || files.length < 2) {
      renderResult("mergeResult", { ok: false, error: "请至少选择 2 个 PDF 文件" });
      return;
    }
    const fd = new FormData();
    for (const f of files) fd.append("files", f);
    setBusy($("btnMerge"), true, "正在合并...");
    try {
      renderResult("mergeResult", await postForm("/api/pdf/merge", fd));
    } catch (err) {
      renderResult("mergeResult", { ok: false, error: String(err) });
    } finally {
      setBusy($("btnMerge"), false);
    }
  });

  // 3. Split
  $("btnSplit").addEventListener("click", async () => {
    const file = $("splitFile").files[0];
    if (!file) {
      renderResult("splitResult", { ok: false, error: "请先选择一个 PDF 文件" });
      return;
    }
    const fd = new FormData();
    fd.append("file", file);
    fd.append("ranges", $("splitRanges").value.trim());
    setBusy($("btnSplit"), true, "正在拆分...");
    try {
      renderResult("splitResult", await postForm("/api/pdf/split", fd));
    } catch (err) {
      renderResult("splitResult", { ok: false, error: String(err) });
    } finally {
      setBusy($("btnSplit"), false);
    }
  });

  // 4. To Images
  $("btnToImages").addEventListener("click", async () => {
    const file = $("splitFile").files[0];
    if (!file) {
      renderResult("splitResult", { ok: false, error: "请先选择一个 PDF 文件" });
      return;
    }
    const fd = new FormData();
    fd.append("file", file);
    fd.append("dpi", $("imageDpi").value);
    fd.append("pages", $("splitRanges").value.trim());
    setBusy($("btnToImages"), true, "正在渲染图片...");
    try {
      renderResult("splitResult", await postForm("/api/pdf/to-images", fd));
    } catch (err) {
      renderResult("splitResult", { ok: false, error: String(err) });
    } finally {
      setBusy($("btnToImages"), false);
    }
  });

  // 4b. PDF Rotate
  $("btnRotate").addEventListener("click", async () => {
    const file = $("rotateFile").files[0];
    if (!file) {
      renderResult("rotateResult", { ok: false, error: "请先选择一个 PDF 文件" });
      return;
    }
    const fd = new FormData();
    fd.append("file", file);
    fd.append("angle", $("rotateAngle").value);
    fd.append("pages", $("rotatePages").value.trim());
    setBusy($("btnRotate"), true, "正在旋转...");
    try {
      renderResult("rotateResult", await postForm("/api/pdf/rotate", fd));
    } catch (err) {
      renderResult("rotateResult", { ok: false, error: String(err) });
    } finally {
      setBusy($("btnRotate"), false);
    }
  });

  // 4c. PDF Protect
  $("btnProtect").addEventListener("click", async () => {
    const file = $("protectFile").files[0];
    if (!file) {
      renderResult("protectResult", { ok: false, error: "请先选择一个 PDF 文件" });
      return;
    }
    const mode = $("protectMode").value;
    const password = $("protectPassword").value;
    if (mode === "encrypt" && !password) {
      renderResult("protectResult", { ok: false, error: "加密模式下请输入要设置的打开密码" });
      return;
    }
    const fd = new FormData();
    fd.append("file", file);
    fd.append("mode", mode);
    fd.append("password", password);
    setBusy($("btnProtect"), true, mode === "encrypt" ? "正在加密..." : "正在解密...");
    try {
      renderResult("protectResult", await postForm("/api/pdf/protect", fd));
    } catch (err) {
      renderResult("protectResult", { ok: false, error: String(err) });
    } finally {
      setBusy($("btnProtect"), false);
    }
  });

  // 5. Watermark Preview + Apply
  $("wmKeywords").addEventListener("input", () => {
    stagedWatermarkId = null;
    $("btnWmApply").disabled = true;
    $("wmApplyResult").innerHTML = "";
  });

  $("btnWmPreview").addEventListener("click", async () => {
    const file = $("wmFile").files[0];
    if (!file) {
      renderResult("wmPreviewResult", { ok: false, error: "请先选择 PDF 或 Word (.docx) 文件" });
      return;
    }
    $("wmApplyResult").innerHTML = "";
    stagedWatermarkId = null;
    $("btnWmApply").disabled = true;

    const fd = new FormData();
    fd.append("file", file);
    fd.append("keywords", $("wmKeywords").value.trim());
    setBusy($("btnWmPreview"), true, "正在扫描水印...");
    try {
      const data = await postForm("/api/watermark/preview", fd);
      const candidates = (data.details && data.details.candidates) || [];
      stagedWatermarkId = data.staged_id || null;
      $("btnWmApply").disabled = !data.ok || !stagedWatermarkId || candidates.length === 0;

      if (!data.ok) {
        renderResult("wmPreviewResult", data);
      } else if (candidates.length === 0) {
        $("wmPreviewResult").innerHTML = `<div class="result-card warn">🔍 未自动发现明显水印。如果你知道水印里的文字，可以在上方输入框填入关键词再扫描。</div>`;
      } else {
        const items = candidates.slice(0, 15).map(formatWatermarkCandidate).join("");
        const moreRow =
          candidates.length > 15 ? `<li>... 等共 ${candidates.length} 处</li>` : "";
        $("wmPreviewResult").innerHTML = `<div class="result-card warn">
          <div><strong>🔍 扫描完成，共发现 ${candidates.length} 处疑似水印（尚未修改原文件）：</strong></div>
          <ul class="candidate-list">${items}${moreRow}</ul>
          <div style="margin-top:8px;">请确认以上条目无误后，点击右侧「第二步：确认清理并生成新文件」。</div>
        </div>`;
      }
    } catch (err) {
      renderResult("wmPreviewResult", { ok: false, error: String(err) });
    } finally {
      setBusy($("btnWmPreview"), false);
    }
  });

  $("btnWmApply").addEventListener("click", async () => {
    if (!stagedWatermarkId) {
      renderResult("wmApplyResult", { ok: false, error: "请先执行第一步扫描预览" });
      return;
    }
    setBusy($("btnWmApply"), true, "正在清理水印...");
    try {
      const resp = await fetch("/api/watermark/apply", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          staged_id: stagedWatermarkId,
          keywords: $("wmKeywords").value.trim(),
        }),
      });
      renderResult("wmApplyResult", await parseJsonResponse(resp));
    } catch (err) {
      renderResult("wmApplyResult", { ok: false, error: String(err) });
    } finally {
      setBusy($("btnWmApply"), false);
    }
  });

  // 6. Convert
  $("btnConvert").addEventListener("click", async () => {
    const file = $("convertFile").files[0];
    if (!file) {
      renderResult("convertResult", { ok: false, error: "请先选择需要转换的文件" });
      return;
    }
    const fd = new FormData();
    fd.append("file", file);
    fd.append("to", $("convertTarget").value);
    fd.append("mode", $("convertMode").value);
    setBusy($("btnConvert"), true, "正在转换格式...");
    try {
      renderResult("convertResult", await postForm("/api/convert", fd));
    } catch (err) {
      renderResult("convertResult", { ok: false, error: String(err) });
    } finally {
      setBusy($("btnConvert"), false);
    }
  });

  // 7. DOCX normalize
  $("btnNormalize").addEventListener("click", async () => {
    const file = $("normFile").files[0];
    if (!file) {
      renderResult("normResult", { ok: false, error: "请先选择 Word (.docx) 文件" });
      return;
    }
    const fd = new FormData();
    fd.append("file", file);
    fd.append("preset", $("normPreset").value);
    setBusy($("btnNormalize"), true, "正在统一排版...");
    try {
      renderResult("normResult", await postForm("/api/office/docx-normalize", fd));
    } catch (err) {
      renderResult("normResult", { ok: false, error: String(err) });
    } finally {
      setBusy($("btnNormalize"), false);
    }
  });

  // 7b. DOCX template fill
  $("btnTplFill").addEventListener("click", async () => {
    const file = $("tplFile").files[0];
    if (!file) {
      renderResult("tplResult", { ok: false, error: "请先拖入或选择一个 Word (.docx) 模板文件" });
      return;
    }
    if (detectedTemplateKeys.length === 0) {
      renderResult("tplResult", { ok: false, error: "当前文档中未识别到可替换的 {{变量}} 占位符" });
      return;
    }
    const replacements = {};
    document.querySelectorAll("#tplFieldsContainer .tpl-var-input").forEach((inputEl) => {
      const key = inputEl.dataset.key;
      if (key) {
        replacements[key] = inputEl.value;
      }
    });

    const fd = new FormData();
    fd.append("file", file);
    fd.append("replacements_json", JSON.stringify(replacements));
    setBusy($("btnTplFill"), true, "正在生成新 Word...");
    try {
      renderResult("tplResult", await postForm("/api/office/docx-fill", fd));
    } catch (err) {
      renderResult("tplResult", { ok: false, error: String(err) });
    } finally {
      setBusy($("btnTplFill"), false);
    }
  });

  // 8. XLSX merge
  $("btnXlsxMerge").addEventListener("click", async () => {
    const files = $("xlsxMergeFiles").files;
    if (!files || files.length < 2) {
      renderResult("xlsxMergeResult", { ok: false, error: "请至少选择 2 个 Excel (.xlsx) 文件" });
      return;
    }
    const fd = new FormData();
    for (const f of files) fd.append("files", f);
    fd.append("mode", $("xlsxMergeMode").value);
    setBusy($("btnXlsxMerge"), true, "正在合并表格...");
    try {
      renderResult("xlsxMergeResult", await postForm("/api/office/xlsx-merge", fd));
    } catch (err) {
      renderResult("xlsxMergeResult", { ok: false, error: String(err) });
    } finally {
      setBusy($("btnXlsxMerge"), false);
    }
  });

  // 9. Status & Settings
  async function loadStatus() {
    try {
      const resp = await fetch("/api/status");
      const data = await parseJsonResponse(resp);
      if (!resp.ok || !data || data.ok === false) {
        $("engineBadge").textContent = "🔴 状态加载异常";
        return;
      }
      $("versionText").textContent = `v${data.version || "0.1.0"}`;
      $("engineBadge").textContent = "🟢 本地引擎就绪";

      const cfg = data.config || {};
      $("cfgWorkspace").value = cfg.default_workspace || "";
      $("cfgRoots").value = (cfg.allowed_roots || []).join("\n");
      $("cfgEnforce").checked = cfg.enforce_mcp_roots !== false;
      if (cfg.vlm) {
        $("cfgVlmUrl").value = cfg.vlm.base_url || "";
        $("cfgVlmModel").value = cfg.vlm.model || "";
        $("cfgVlmKey").placeholder = cfg.vlm.has_api_key
          ? `已保存 (${cfg.vlm.api_key_masked})，留空不变`
          : "sk-...";
      }

      const engines = data.engines || {};
      const rows = Object.entries(engines)
        .map(([name, info]) => {
          const badge = info.available
            ? `<span class="badge badge-ok">${info.bundled ? "内置就绪" : "已检测到"}</span>`
            : `<span class="badge badge-opt">可选未装</span>`;
          return `<div class="engine-row">
            <div>
              <div class="engine-name">${escapeHtml(name)}</div>
              <div class="engine-role">${escapeHtml(info.role || "")}</div>
            </div>
            ${badge}
          </div>`;
        })
        .join("");
      $("engineList").innerHTML = rows;
    } catch (err) {
      $("engineBadge").textContent = "🔴 连接异常";
    }
  }

  $("btnSaveConfig").addEventListener("click", async () => {
    const roots = $("cfgRoots")
      .value.split(/\r?\n/)
      .map((s) => s.trim())
      .filter(Boolean);
    const payload = {
      default_workspace: $("cfgWorkspace").value.trim(),
      allowed_roots: roots,
      enforce_mcp_roots: $("cfgEnforce").checked,
      vlm_base_url: $("cfgVlmUrl").value.trim(),
      vlm_model: $("cfgVlmModel").value.trim(),
      vlm_api_key: $("cfgVlmKey").value.trim(),
      clear_vlm_api_key: $("cfgClearVlmKey").checked,
    };
    setBusy($("btnSaveConfig"), true, "正在保存...");
    try {
      const resp = await fetch("/api/config", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      const data = await parseJsonResponse(resp);
      renderResult("configResult", {
        ok: data.ok,
        summary: data.ok ? "本机设置已保存，下次调用立即生效。" : data.error,
      });
      if (data.ok) {
        $("cfgVlmKey").value = "";
        $("cfgClearVlmKey").checked = false;
        await loadStatus();
      }
    } catch (err) {
      renderResult("configResult", { ok: false, error: String(err) });
    } finally {
      setBusy($("btnSaveConfig"), false);
    }
  });

  loadStatus();
})();

