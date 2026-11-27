/**
 * Taskpane UI controller for ChemFormatter Pro (Word Office 365 macOS, Windows, Web)
 */
/* global Office, Word, ChemEngine, ChemBalancer, ExamTools */
(function () {
  "use strict";

  const CURRENT_VERSION = "2.1.1";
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
      // Clear CacheStorage if supported
      if (typeof caches !== "undefined" && caches.keys) {
        const keys = await caches.keys();
        await Promise.all(keys.map((k) => caches.delete(k)));
      }
      const info = await fetchRemoteVersion();
      if (info && info.version) targetVer = info.version;
    } catch (_e) {
      // Proceed with timestamp cache-busted reload anyway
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
    const buttons = document.querySelectorAll("button:not(.tab-btn):not(.btn-update)");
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

  function initTabs() {
    const tabBtns = document.querySelectorAll(".tab-btn");
    const panels = {
      chem: document.getElementById("panel-chem"),
      exam: document.getElementById("panel-exam"),
      mix: document.getElementById("panel-mix")
    };

    tabBtns.forEach((btn) => {
      btn.addEventListener("click", () => {
        const target = btn.getAttribute("data-tab");
        tabBtns.forEach((b) => b.classList.toggle("active", b === btn));
        Object.keys(panels).forEach((key) => {
          panels[key].classList.toggle("active", key === target);
        });
      });
    });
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
    initTabs();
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

    // ===== TAB 1: CHEMISTRY =====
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
          showStatus(`Hoàn tất! Đã áp dụng ${res.applied} thay đổi trong ${scopeLabel}. (Cmd+Z để hoàn tác)`, false);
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
          showStatus("⚖️ Đã cân bằng & định dạng chỉ số xong!\n" + res.balancedText + " (Cmd+Z để hoàn tác)", false);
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
        const res = await ExamTools.normalizeNumbersInWord(mode);
        showStatus(`Chuẩn hóa (${label}): Đã sửa ${res.applied} vị trí.`, false);
      });

    document.getElementById("btnNumComma0").addEventListener("click", () => runNumNorm("comma0", "1,20 → 1,2"));
    document.getElementById("btnNumDot0").addEventListener("click", () => runNumNorm("dot0", "1.20 → 1.2"));
    document.getElementById("btnNumCommaSp").addEventListener("click", () => runNumNorm("commaSpace", "1, 2 → 1,2"));

    // ===== TAB 2: EXAM EDITOR =====
    document.getElementById("btnSplitOpts").addEventListener("click", () =>
      withWordTask(async () => {
        const res = await ExamTools.splitOptionsInWord();
        showStatus(`Đã tách xuống dòng ${res.applied} phương án A/B/C/D.`, false);
      })
    );

    document.getElementById("btnRemoveBlanks").addEventListener("click", () =>
      withWordTask(async () => {
        const res = await ExamTools.removeBlankParagraphsInWord();
        showStatus(`Đã xóa ${res.removed} dòng trắng thừa (giữ nguyên hình ảnh).`, false);
      })
    );

    document.getElementById("btnRemoveSpaces").addEventListener("click", () =>
      withWordTask(async () => {
        const res = await ExamTools.removeExtraSpacesInWord();
        showStatus(`Đã thu gọn ${res.applied} vị trí khoảng trắng thừa.`, false);
      })
    );

    document.getElementById("btnRenumber").addEventListener("click", () =>
      withWordTask(async () => {
        const prefix = document.getElementById("renumPrefix").value;
        const start = document.getElementById("renumStart").value;
        const res = await ExamTools.renumberQuestionsInWord(prefix, start);
        showStatus(`Tìm thấy ${res.renumbered} câu hỏi — đã đánh lại số ${res.changed} câu.`, false);
      })
    );

    const runDupes = (removeFlag) =>
      withWordTask(async () => {
        const res = await ExamTools.findDuplicatesInWord(removeFlag);
        if (res.duplicateCount === 0) {
          showStatus(`Đã kiểm tra ${res.totalQuestions} câu: Không phát hiện câu trùng lặp!`, false);
        } else {
          const actionText = removeFlag ? "Đã xóa" : "Đã tô vàng";
          const preview = res.details.slice(0, 8).join("\n");
          const more = res.details.length > 8 ? `\n... và ${res.details.length - 8} câu khác` : "";
          showStatus(`${actionText} ${res.duplicateCount} câu trùng lặp:\n${preview}${more}`, !removeFlag);
        }
      });

    document.getElementById("btnFindDupes").addEventListener("click", () => runDupes(false));
    document.getElementById("btnRemoveDupes").addEventListener("click", () => runDupes(true));

    // ===== TAB 3: EXAM SHUFFLER =====
    document.getElementById("btnMixExam").addEventListener("click", () =>
      withWordTask(async () => {
        const cfg = {
          numVersions: document.getElementById("mixCount").value,
          startCode: document.getElementById("mixStartCode").value,
          shuffleQuestions: document.getElementById("mixShuffleQ").checked,
          shuffleOptions: document.getElementById("mixShuffleOpt").checked
        };
        const res = await ExamTools.mixExamInWord(cfg);
        if (!res.ok) {
          showStatus(res.message, true);
        } else {
          showStatus(
            `Trộn đề thành công!\n• ${res.questionCount} câu × ${res.numVersions} mã đề (${res.codes.join(", ")})\n• Nhận diện đáp án: ${res.detectedAnswers}/${res.questionCount} câu.\nĐã chèn các mã đề & Bảng đáp án ở cuối tài liệu.`,
            false
          );
        }
      })
    );
  }

  if (typeof Office !== "undefined" && Office.onReady) {
    Office.onReady(() => initUI());
  } else {
    document.addEventListener("DOMContentLoaded", initUI);
  }
})();
