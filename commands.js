/**
 * Ribbon 1-Click Command Handlers for Word (Office 365 macOS, Windows, Web)
 */
/* global Office, ChemEngine */
(function () {
  "use strict";

  function loadSavedOptions() {
    try {
      const raw = localStorage.getItem("chemformatter_prefs");
      if (raw) {
        const parsed = JSON.parse(raw);
        return {
          subscripts: parsed.subscripts !== false,
          ions: parsed.ions !== false,
          arrows: parsed.arrows !== false
        };
      }
    } catch (_e) {
      // Ignore storage access errors in private contexts
    }
    return { subscripts: true, ions: true, arrows: true };
  }

  async function chemFormatAuto(event) {
    try {
      const opts = loadSavedOptions();
      await ChemEngine.formatInWord("auto", opts);
    } catch (err) {
      console.error("ChemFormatter 1-Click error:", err);
    } finally {
      if (event && typeof event.completed === "function") {
        event.completed();
      }
    }
  }

  async function chemFormatDocument(event) {
    try {
      const opts = loadSavedOptions();
      await ChemEngine.formatInWord("document", opts);
    } catch (err) {
      console.error("ChemFormatter Document error:", err);
    } finally {
      if (event && typeof event.completed === "function") {
        event.completed();
      }
    }
  }

  // Expose globally AND register with Office.actions for universal macOS/Windows/Web support
  window.chemFormatAuto = chemFormatAuto;
  window.chemFormatDocument = chemFormatDocument;

  if (typeof Office !== "undefined") {
    Office.onReady(function () {
      if (Office.actions && typeof Office.actions.associate === "function") {
        Office.actions.associate("chemFormatAuto", chemFormatAuto);
        Office.actions.associate("chemFormatDocument", chemFormatDocument);
      }
    });
  }
})();
