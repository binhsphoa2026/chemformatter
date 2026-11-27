/**
 * Taskpane UI controller for ChemFormatter (Word Office 365 macOS, Windows, Web)
 */
/* global Office, ChemEngine */
(function () {
  "use strict";

  const STORAGE_KEY = "chemformatter_prefs";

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

  function showStatus(msg, isWarn) {
    const box = document.getElementById("statusBox");
    box.textContent = msg;
    box.className = "status-box show " + (isWarn ? "warn" : "ok");
  }

  function setButtonsDisabled(disabled) {
    ["btnAuto", "btnDoc", "btnPara", "btnSel", "btnClear"].forEach((id) => {
      const el = document.getElementById(id);
      if (el) el.disabled = disabled;
    });
  }

  async function runAction(mode) {
    if (typeof Word === "undefined") {
      showStatus("Hãy mở bảng điều khiển này bên trong Microsoft Word để định dạng tài liệu.", true);
      return;
    }

    setButtonsDisabled(true);
    try {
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
        showStatus(`Hoàn tất! Đã áp dụng ${res.applied} thay đổi trong ${scopeLabel}. (Cmd+Z để hoàn tác)`, false);
      }
    } catch (err) {
      showStatus("Lỗi: " + (err && err.message ? err.message : String(err)), true);
    } finally {
      setButtonsDisabled(false);
    }
  }

  async function runClear() {
    if (typeof Word === "undefined") {
      showStatus("Hãy mở bảng điều khiển này bên trong Microsoft Word.", true);
      return;
    }

    setButtonsDisabled(true);
    try {
      const res = await ChemEngine.clearInWordSelection();
      if (!res.cleared) {
        showStatus("Hãy bôi đen đoạn văn bản cần xóa chỉ số trên/dưới trước.", true);
      } else {
        showStatus("Đã xóa định dạng chỉ số trên/dưới trong vùng chọn.", false);
      }
    } catch (err) {
      showStatus("Lỗi: " + (err && err.message ? err.message : String(err)), true);
    } finally {
      setButtonsDisabled(false);
    }
  }

  function initUI() {
    loadPrefsToUI();
    updatePreview();

    ["chkSub", "chkIon", "chkArrow"].forEach((id) => {
      document.getElementById(id).addEventListener("change", () => {
        savePrefs();
        updatePreview();
      });
    });

    document.getElementById("previewInput").addEventListener("input", updatePreview);
    document.getElementById("btnAuto").addEventListener("click", () => runAction("auto"));
    document.getElementById("btnDoc").addEventListener("click", () => runAction("document"));
    document.getElementById("btnPara").addEventListener("click", () => runAction("paragraph"));
    document.getElementById("btnSel").addEventListener("click", () => runAction("selection"));
    document.getElementById("btnClear").addEventListener("click", runClear);
  }

  if (typeof Office !== "undefined" && Office.onReady) {
    Office.onReady(() => initUI());
  } else {
    document.addEventListener("DOMContentLoaded", initUI);
  }
})();
