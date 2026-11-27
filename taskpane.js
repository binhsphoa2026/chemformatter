/**
 * Taskpane UI controller for ChemFormatter v3.0.0 (Word Office 365 macOS, Windows, Web)
 */
/* global Office, Word, ChemEngine, ChemBalancer */
(function () {
  "use strict";

  const CURRENT_VERSION = "3.0.0";
  const STORAGE_KEY = "chemformatter_prefs";
  let lastBalancedText = "";

  function getOptionsFromUI() {
    return {
      subscripts: document.getElementById("chkSub").checked,
      ions: document.getElementById("chkIon").checked,
      arrows: document.getElementById("chkArrow").checked
    };
  }

  function savePrefs() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(getOptionsFromUI()));
    } catch (_e) {
      // Ignore storage restrictions
    }
  }

  function loadPrefsToUI() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        document.getElementById("chkSub").checked = parsed.subscripts !== false;
        document.getElementById("chkIon").checked = parsed.ions !== false;
        document.getElementById("chkArrow").checked = parsed.arrows !== false;
      }
    } catch (_e) {
      // Ignore
    }
  }

  function updatePreview() {
    const inp = document.getElementById("previewInput").value;
    const outEl = document.getElementById("previewOutput");
    outEl.innerHTML = ChemEngine.previewHtml(inp, getOptionsFromUI());
  }

  function updateBalancePreview() {
    const inp = document.getElementById("balanceInput").value;
    const outEl = document.getElementById("balanceOutput");
    const res = ChemBalancer.balanceEquation(inp);
    if (res.ok) {
      lastBalancedText = res.balancedText;
      outEl.innerHTML = ChemEngine.previewHtml(res.balancedText, ChemEngine.DEFAULT_OPTIONS);
      outEl.style.color = "";
    } else {
      lastBalancedText = "";
      outEl.textContent = res.error;
      outEl.style.color = "#b91c1c";
    }
  }

  async function fetchRemoteVersion() {
    const resp = await fetch("./version.json?t=" + Date.now(), { cache: "no-store" });
    if (!resp.ok) throw new Error("HTTP " + resp.status);
    return resp.json();
  }

  async function checkForUpdateSilently() {
    try {
      const info = await fetchRemoteVersion();
      if (info && info.version && info.version !== CURRENT_VERSION) {
        const btn = document.getElementById("btnUpdate");
        btn.textContent = "⬆️ Có v" + info.version;
        btn.classList.add("has-update");
        btn.title = "Bấm để cập nhật lên v" + info.version + (info.notes ? ": " + info.notes : "");
      }
    } catch (_e) {
      // Offline or local file mode — ignore silently
    }
  }

  async function runForceUpdate() {
    const btn = document.getElementById("btnUpdate");
    btn.disabled = true;
    btn.textContent = "⏳ Đang tải...";

    let targetVer = CURRENT_VERSION;
    try {
      if (typeof caches !== "undefined" && caches.keys) {
        const keys = await caches.keys();
        await Promise.all(keys.map((k) => caches.delete(k)));
      }
      const info = await fetchRemoteVersion();
      if (info && info.version) targetVer = info.version;
    } catch (_e) {
      // Proceed with cache-busted reload anyway
    }

    const baseUrl = window.location.origin + window.location.pathname;
    const sep = baseUrl.includes("?") ? "&" : "?";
    window.location.replace(baseUrl + sep + "v=" + encodeURIComponent(targetVer) + "&t=" + Date.now());
  }

  function showStatus(msg, isWarn) {
    const box = document.getElementById("statusBox");
    box.textContent = msg;
    box.className = "status-box show " + (isWarn ? "warn" : "ok");
  }

  function setBusy(busy) {
    const buttons = document.querySelectorAll("button:not(.btn-update)");
    buttons.forEach((b) => {
      b.disabled = busy;
    });
  }

  function ensureWord() {
    if (typeof Word === "undefined") {
      showStatus("Hãy mở bảng này bên trong Microsoft Word để thực thi trên tài liệu.", true);
      return false;
    }
    return true;
  }

  async function withWordTask(fn) {
    if (!ensureWord()) return;
    setBusy(true);
    try {
      await fn();
    } catch (err) {
      showStatus("Lỗi: " + (err && err.message ? err.message : String(err)), true);
    } finally {
      setBusy(false);
    }
  }

  function initArrowPresets() {
    const grid = document.getElementById("arrowGrid");
    grid.innerHTML = "";
    ChemEngine.REACTION_ARROWS.forEach((preset) => {
      const btn = document.createElement("button");
      btn.className = "btn-arrow";
      btn.textContent = preset.label;
      btn.title = `Chèn mũi tên ${preset.label}`;
      btn.addEventListener("click", () =>
        withWordTask(async () => {
          await ChemEngine.insertReactionArrowInWord(preset.top, preset.bottom, preset.eq);
          showStatus(`Đã chèn mũi tên phản ứng (${preset.label}) tại con trỏ.`, false);
        })
      );
      grid.appendChild(btn);
    });
  }

  function initUI() {
    initArrowPresets();
    loadPrefsToUI();
    updatePreview();
    updateBalancePreview();
    checkForUpdateSilently();

    document.getElementById("btnUpdate").addEventListener("click", runForceUpdate);

    ["chkSub", "chkIon", "chkArrow"].forEach((id) => {
      document.getElementById(id).addEventListener("change", () => {
        savePrefs();
        updatePreview();
      });
    });

    document.getElementById("previewInput").addEventListener("input", updatePreview);
    document.getElementById("balanceInput").addEventListener("input", updateBalancePreview);

    const runFormat = (mode) =>
      withWordTask(async () => {
        const res = await ChemEngine.formatInWord(mode, getOptionsFromUI());
        if (res.scope === "empty-selection") {
          showStatus("Bạn chưa bôi đen văn bản nào. Hãy bôi đen trước hoặc bấm 'Toàn bộ file'.", true);
        } else {
          const scopeLabel =
            res.scope === "selection"
              ? "vùng bôi đen"
              : res.scope === "paragraph"
              ? "đoạn hiện tại"
              : "toàn bộ tài liệu";
          showStatus(`Hoàn tất! Đã áp dụng ${res.applied} thay đổi trong ${scopeLabel}. (Cmd/Ctrl+Z để hoàn tác)`, false);
        }
      });

    document.getElementById("btnAuto").addEventListener("click", () => runFormat("auto"));
    document.getElementById("btnDoc").addEventListener("click", () => runFormat("document"));
    document.getElementById("btnPara").addEventListener("click", () => runFormat("paragraph"));
    document.getElementById("btnSel").addEventListener("click", () => runFormat("selection"));

    document.getElementById("btnBalanceWord").addEventListener("click", () =>
      withWordTask(async () => {
        const res = await ChemBalancer.balanceInWord(ChemEngine);
        if (!res.ok) {
          showStatus("Không cân bằng được: " + res.error, true);
        } else {
          showStatus("⚖️ Đã cân bằng & định dạng chỉ số xong!\n" + res.balancedText + " (Cmd/Ctrl+Z để hoàn tác)", false);
        }
      })
    );

    document.getElementById("btnInsertBalanced").addEventListener("click", () =>
      withWordTask(async () => {
        if (!lastBalancedText) {
          showStatus("Phương trình chưa hợp lệ — hãy kiểm tra lại ô nhập ở trên.", true);
          return;
        }
        await ChemBalancer.insertBalancedInWord(lastBalancedText, ChemEngine);
        showStatus("⚖️ Đã chèn phương trình cân bằng chuẩn chỉ số vào Word!", false);
      })
    );

    document.getElementById("btnClear").addEventListener("click", () =>
      withWordTask(async () => {
        const res = await ChemEngine.clearInWordSelection();
        if (!res.cleared) {
          showStatus("Hãy bôi đen đoạn văn bản cần xóa chỉ số trên/dưới trước.", true);
        } else {
          showStatus("Đã xóa định dạng chỉ số trên/dưới trong vùng chọn.", false);
        }
      })
    );

    document.getElementById("btnInsertCustomArrow").addEventListener("click", () =>
      withWordTask(async () => {
        const top = document.getElementById("customArrowTop").value;
        const bottom = document.getElementById("customArrowBottom").value;
        const eq = document.getElementById("customArrowEq").checked;
        await ChemEngine.insertReactionArrowInWord(top, bottom, eq);
        showStatus("Đã chèn mũi tên phản ứng tùy chỉnh tại con trỏ.", false);
      })
    );

    const runNumNorm = (mode, label) =>
      withWordTask(async () => {
        const res = await ChemEngine.normalizeNumbersInWord(mode);
        showStatus(`Chuẩn hóa (${label}): Đã sửa ${res.applied} vị trí.`, false);
      });

    document.getElementById("btnNumComma0").addEventListener("click", () => runNumNorm("comma0", "1,20 → 1,2"));
    document.getElementById("btnNumDot0").addEventListener("click", () => runNumNorm("dot0", "1.20 → 1.2"));
    document.getElementById("btnNumCommaSp").addEventListener("click", () => runNumNorm("commaSpace", "1, 2 → 1,2"));
  }

  if (typeof Office !== "undefined" && Office.onReady) {
    Office.onReady(() => initUI());
  } else {
    document.addEventListener("DOMContentLoaded", initUI);
  }
})();
