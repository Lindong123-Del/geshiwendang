/* gsdoc 极简无广告前端交互逻辑 */
(() => {
  const $ = (id) => document.getElementById(id);

  let compressLevel = "balanced";
  let stagedWatermarkId = null;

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

  function renderResult(containerId, data) {
    const el = $(containerId);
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
      const pct = Number(data.saved_percent || 0);
      const savedText =
        pct > 0 ? `瘦身 ${pct.toFixed(1)}%（省了 ${formatBytes(data.saved_bytes)}）` : "体积未进一步缩小";
      html += `<div class="size-bar">${formatBytes(data.input_bytes)} → ${formatBytes(
        data.output_bytes
      )} · ${savedText}</div>`;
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

  // Dropzones
  document.querySelectorAll(".dropzone").forEach((zone) => {
    const input = $(zone.dataset.input);
    const hint = $(`${zone.dataset.input}Name`);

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
      }
    };

    zone.addEventListener("click", () => input.click());
    input.addEventListener("change", updateLabel);
    zone.addEventListener("dragover", (e) => {
      e.preventDefault();
      zone.classList.add("dragover");
    });
    zone.addEventListener("dragleave", () => zone.classList.remove("dragover"));
    zone.addEventListener("drop", (e) => {
      e.preventDefault();
      zone.classList.remove("dragover");
      if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
        input.files = e.dataTransfer.files;
        updateLabel();
      }
    });
  });

  async function postForm(url, formData) {
    const resp = await fetch(url, { method: "POST", body: formData });
    return await resp.json();
  }

  // 1. Compress
  $("btnCompress").addEventListener("click", async () => {
    const file = $("compressFile").files[0];
    if (!file) return alert("请先拖入或选择一个 PDF 文件");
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
    if (!files || files.length < 2) return alert("请至少选择 2 个 PDF 文件");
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
    if (!file) return alert("请先选择一个 PDF 文件");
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
    if (!file) return alert("请先选择一个 PDF 文件");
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

  // 5. Watermark Preview + Apply
  $("btnWmPreview").addEventListener("click", async () => {
    const file = $("wmFile").files[0];
    if (!file) return alert("请先选择 PDF 或 Word (.docx) 文件");
    const fd = new FormData();
    fd.append("file", file);
    fd.append("keywords", $("wmKeywords").value.trim());
    setBusy($("btnWmPreview"), true, "正在扫描水印...");
    try {
      const data = await postForm("/api/watermark/preview", fd);
      const candidates = (data.details && data.details.candidates) || [];
      stagedWatermarkId = data.staged_id || null;
      $("btnWmApply").disabled = !data.ok || !stagedWatermarkId;

      if (!data.ok) {
        renderResult("wmPreviewResult", data);
      } else if (candidates.length === 0) {
        $("wmPreviewResult").innerHTML = `<div class="result-card warn">🔍 未自动发现明显水印。如果你知道水印里的文字，可以在上方输入框填入关键词再扫描。</div>`;
      } else {
        const items = candidates
          .slice(0, 15)
          .map(
            (c) =>
              `<li><strong>[${escapeHtml(c.kind || "水印")}]</strong> ${escapeHtml(
                c.text || c.label || c.location || JSON.stringify(c)
              )}</li>`
          )
          .join("");
        $("wmPreviewResult").innerHTML = `<div class="result-card warn">
          <div><strong>🔍 扫描完成，共发现 ${candidates.length} 处疑似水印（尚未修改原文件）：</strong></div>
          <ul class="candidate-list">${items}</ul>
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
    if (!stagedWatermarkId) return alert("请先执行第一步扫描预览");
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
      renderResult("wmApplyResult", await resp.json());
    } catch (err) {
      renderResult("wmApplyResult", { ok: false, error: String(err) });
    } finally {
      setBusy($("btnWmApply"), false);
    }
  });

  // 6. Convert
  $("btnConvert").addEventListener("click", async () => {
    const file = $("convertFile").files[0];
    if (!file) return alert("请先选择需要转换的文件");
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
    if (!file) return alert("请先选择 Word (.docx) 文件");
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

  // 8. XLSX merge
  $("btnXlsxMerge").addEventListener("click", async () => {
    const files = $("xlsxMergeFiles").files;
    if (!files || files.length < 2) return alert("请至少选择 2 个 Excel (.xlsx) 文件");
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
      const data = await resp.json();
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
    };
    setBusy($("btnSaveConfig"), true, "正在保存...");
    try {
      const resp = await fetch("/api/config", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      const data = await resp.json();
      renderResult("configResult", {
        ok: data.ok,
        summary: data.ok ? "本机设置已保存，下次调用立即生效。" : data.error,
      });
      if (data.ok) {
        $("cfgVlmKey").value = "";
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
