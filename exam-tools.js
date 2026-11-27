/**
 * Exam Editor & Shuffler Tools for Microsoft Word (Office.js — macOS, Windows, Web)
 * Pure client-side implementation inspired by Vietnamese teacher workflows.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) {
    module.exports = factory();
  } else {
    root.ExamTools = factory();
  }
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  const QUESTION_RE = /^\s*(Câu|Bài)\s*(\d+)\s*([.:])/i;
  const OPTION_START_RE = /^\s*([A-D])\s*([.)])\s*/;
  const LOCK_OPTION_PHRASES = [
    "tất cả",
    "cả a",
    "cả b",
    "cả hai",
    "cả ba",
    "phương án trên",
    "đáp án trên",
    "đều đúng",
    "đều sai",
    "không có đáp án"
  ];

  function escapeWordSearch(str) {
    return String(str).replace(/\^/g, "^^");
  }

  function findAllNonOverlapping(haystack, needle) {
    const out = [];
    if (!needle) return out;
    let pos = 0;
    while (pos <= haystack.length - needle.length) {
      const idx = haystack.indexOf(needle, pos);
      if (idx === -1) break;
      out.push(idx);
      pos = idx + needle.length;
    }
    return out;
  }

  // ============================================================================
  // 1. NUMBER NORMALIZATION (1,20 -> 1,2 | 1.20 -> 1.2 | 1, 2 -> 1,2)
  // ============================================================================

  /**
   * Compute replacements for number normalization in a single paragraph string.
   * Returns [{ start, length, oldText, newText }]
   */
  function findNumberNormalizations(text, mode) {
    const edits = [];
    if (!text) return edits;

    if (mode === "comma0") {
      // Match decimal numbers with comma ending in one or more trailing zeros: 1,20 -> 1,2; 2,00 -> 2
      const re = /(^|[^\d,])(\d+),(\d*?)0+(?=[^\d,]|$)/g;
      let m;
      while ((m = re.exec(text)) !== null) {
        const prefixLen = m[1].length;
        const start = m.index + prefixLen;
        const oldText = m[0].slice(prefixLen);
        const intPart = m[2];
        const fracKeep = m[3];
        const newText = fracKeep.length > 0 ? `${intPart},${fracKeep}` : intPart;
        if (newText !== oldText) {
          edits.push({ start, length: oldText.length, oldText, newText });
        }
      }
    } else if (mode === "dot0") {
      // Match decimal numbers with dot ending in trailing zeros: 1.20 -> 1.2; 2.00 -> 2
      const re = /(^|[^\d.])(\d+)\.(\d*?)0+(?=[^\d.]|$)/g;
      let m;
      while ((m = re.exec(text)) !== null) {
        const prefixLen = m[1].length;
        const start = m.index + prefixLen;
        const oldText = m[0].slice(prefixLen);
        const intPart = m[2];
        const fracKeep = m[3];
        const newText = fracKeep.length > 0 ? `${intPart}.${fracKeep}` : intPart;
        if (newText !== oldText) {
          edits.push({ start, length: oldText.length, oldText, newText });
        }
      }
    } else if (mode === "commaSpace") {
      // Match accidental space after decimal comma: "1, 25" -> "1,25"
      // Guard: skip comma-separated lists like "1, 2, 3"
      const re = /(\d+),\s+(\d+)/g;
      let m;
      while ((m = re.exec(text)) !== null) {
        const afterIdx = m.index + m[0].length;
        const rest = text.slice(afterIdx);
        // If immediately followed by another ", <digit>", it's a list (e.g. "1, 2, 3"), skip!
        if (/^,\s*\d/.test(rest)) continue;
        // Also skip if immediately preceded by "<digit>, " (tail of a list "1, 2, 3")
        const before = text.slice(0, m.index);
        if (/\d,\s*$/.test(before)) continue;
        const oldText = m[0];
        const newText = `${m[1]},${m[2]}`;
        edits.push({ start: m.index, length: oldText.length, oldText, newText });
      }
    }

    return edits;
  }

  function applyNumberNormalizationsToString(text, mode) {
    const edits = findNumberNormalizations(text, mode);
    let out = text;
    for (let i = edits.length - 1; i >= 0; i--) {
      const e = edits[i];
      out = out.slice(0, e.start) + e.newText + out.slice(e.start + e.length);
    }
    return out;
  }

  async function normalizeNumbersInWord(mode) {
    return Word.run(async (context) => {
      const sel = context.document.getSelection();
      sel.load("isEmpty, text");
      await context.sync();

      const useSel = sel.isEmpty === false && sel.text && sel.text.replace(/[\r\n\u0007]/g, "").length > 0;
      const paras = useSel ? sel.paragraphs : context.document.body.paragraphs;
      paras.load("items/text");
      await context.sync();

      const searchOpts = { matchCase: true, matchWildcards: false };
      const tasks = [];

      for (const p of paras.items) {
        const txt = p.text || "";
        const edits = findNumberNormalizations(txt, mode);
        if (edits.length === 0) continue;

        const byOld = new Map();
        for (const e of edits) {
          if (!byOld.has(e.oldText)) {
            const col = p.search(escapeWordSearch(e.oldText), searchOpts);
            col.load("items/text");
            byOld.set(e.oldText, {
              col,
              allOcc: findAllNonOverlapping(txt, e.oldText),
              edits: []
            });
          }
          byOld.get(e.oldText).edits.push(e);
        }
        tasks.push(byOld);
      }

      if (tasks.length === 0) return { applied: 0 };
      await context.sync();

      let applied = 0;
      for (const byOld of tasks) {
        for (const [oldText, grp] of byOld.entries()) {
          const exact = grp.col.items.filter((it) => it.text === oldText);
          if (exact.length !== grp.allOcc.length) continue;
          // Apply right-to-left
          const sorted = grp.edits.slice().sort((a, b) => b.start - a.start);
          for (const e of sorted) {
            const occIdx = grp.allOcc.indexOf(e.start);
            if (occIdx !== -1 && occIdx < exact.length) {
              exact[occIdx].insertText(e.newText, Word.InsertLocation.replace);
              applied++;
            }
          }
        }
      }

      if (applied > 0) await context.sync();
      return { applied };
    });
  }

  // ============================================================================
  // 2. EXAM EDITING TOOLS (Split options, Renumber, Blank lines, Spaces, Dupes)
  // ============================================================================

  /**
   * Find inline option boundaries (spaces/tabs before A., B., C., D.) in a paragraph.
   * Returns [{ start, length, oldText, letter }]
   */
  function findInlineOptionSplits(text) {
    const splits = [];
    if (!text) return splits;

    // Match whitespace/tab before B., C., D. (or A. if not at start of paragraph)
    const re = /([ \t]+)([A-D]\.)(?=\s|$)/g;
    let m;
    while ((m = re.exec(text)) !== null) {
      const wsStart = m.index;
      const wsLen = m[1].length;
      const label = m[2];
      // Ignore if whitespace is at very beginning of paragraph (leading indent before A.)
      if (wsStart === 0) continue;
      // Only split before A. if the paragraph starts with Câu/Bài or has text before it
      if (label === "A." && !QUESTION_RE.test(text) && !/[?:.]$/.test(text.slice(0, wsStart).trim())) {
        continue;
      }
      splits.push({
        start: wsStart,
        length: wsLen + label.length,
        oldText: m[0],
        label
      });
    }
    return splits;
  }

  async function splitOptionsInWord() {
    return Word.run(async (context) => {
      const paras = context.document.body.paragraphs;
      paras.load("items/text");
      await context.sync();

      const searchOpts = { matchCase: true, matchWildcards: false };
      const plans = [];

      for (const p of paras.items) {
        const txt = p.text || "";
        const splits = findInlineOptionSplits(txt);
        if (splits.length === 0) continue;

        const byOld = new Map();
        for (const sp of splits) {
          if (!byOld.has(sp.oldText)) {
            const col = p.search(escapeWordSearch(sp.oldText), searchOpts);
            col.load("items/text");
            byOld.set(sp.oldText, {
              col,
              allOcc: findAllNonOverlapping(txt, sp.oldText),
              splits: []
            });
          }
          byOld.get(sp.oldText).splits.push(sp);
        }
        plans.push(byOld);
      }

      if (plans.length === 0) return { applied: 0 };
      await context.sync();

      let applied = 0;
      for (const byOld of plans) {
        for (const [oldText, grp] of byOld.entries()) {
          const exact = grp.col.items.filter((it) => it.text === oldText);
          if (exact.length !== grp.allOcc.length) continue;
          const sorted = grp.splits.slice().sort((a, b) => b.start - a.start);
          for (const sp of sorted) {
            const occIdx = grp.allOcc.indexOf(sp.start);
            if (occIdx !== -1 && occIdx < exact.length) {
              exact[occIdx].insertText("\r" + sp.label, Word.InsertLocation.replace);
              applied++;
            }
          }
        }
      }

      if (applied > 0) await context.sync();
      return { applied };
    });
  }

  /**
   * Renumber all questions starting with "Câu X:" or "Bài X." sequentially from startNum.
   */
  async function renumberQuestionsInWord(prefixLabel, startNum) {
    const label = (prefixLabel || "Câu").trim();
    const start = Math.max(1, parseInt(startNum, 10) || 1);

    return Word.run(async (context) => {
      const paras = context.document.body.paragraphs;
      paras.load("items/text");
      await context.sync();

      const searchOpts = { matchCase: false, matchWildcards: false };
      const targets = [];
      let num = start;

      for (const p of paras.items) {
        const txt = p.text || "";
        const m = txt.match(QUESTION_RE);
        if (!m) continue;
        const matchedFull = m[0].trimStart();
        const punct = m[3];
        const newPrefix = `${label} ${num}${punct}`;
        num++;
        if (matchedFull !== newPrefix) {
          const col = p.search(escapeWordSearch(matchedFull), searchOpts);
          col.load("items/text");
          targets.push({ col, newPrefix });
        }
      }

      if (targets.length === 0) return { renumbered: num - start, changed: 0 };
      await context.sync();

      let changed = 0;
      for (const t of targets) {
        if (t.col.items.length > 0) {
          t.col.items[0].insertText(t.newPrefix, Word.InsertLocation.replace);
          changed++;
        }
      }

      if (changed > 0) await context.sync();
      return { renumbered: num - start, changed };
    });
  }

  /**
   * Remove empty paragraphs safely (skips paragraphs containing inline pictures).
   */
  async function removeBlankParagraphsInWord() {
    return Word.run(async (context) => {
      const paras = context.document.body.paragraphs;
      paras.load("items/text, items/inlinePictures");
      await context.sync();

      const candidates = [];
      for (const p of paras.items) {
        const txt = (p.text || "").replace(/[\u00a0\s\r\n]/g, "");
        if (txt.length === 0) {
          p.inlinePictures.load("items");
          candidates.push(p);
        }
      }

      if (candidates.length === 0) return { removed: 0 };
      await context.sync();

      let removed = 0;
      // Keep at least 1 paragraph in the document
      const maxRemovable = Math.max(0, paras.items.length - 1);
      for (const p of candidates) {
        if (removed >= maxRemovable) break;
        if (!p.inlinePictures || p.inlinePictures.items.length === 0) {
          p.delete();
          removed++;
        }
      }

      if (removed > 0) await context.sync();
      return { removed };
    });
  }

  /**
   * Collapse multiple spaces into a single space while preserving formatting/equations.
   */
  async function removeExtraSpacesInWord() {
    return Word.run(async (context) => {
      const paras = context.document.body.paragraphs;
      paras.load("items/text");
      await context.sync();

      const searchOpts = { matchCase: true, matchWildcards: false };
      const plans = [];

      for (const p of paras.items) {
        const txt = p.text || "";
        const runs = txt.match(/ {2,}/g);
        if (!runs || runs.length === 0) continue;

        // Deduplicate space-run lengths and replace longest runs first
        const uniqueRuns = Array.from(new Set(runs)).sort((a, b) => b.length - a.length);
        for (const spRun of uniqueRuns) {
          const col = p.search(spRun, searchOpts);
          col.load("items/text");
          plans.push({ col, expected: spRun });
        }
      }

      if (plans.length === 0) return { applied: 0 };
      await context.sync();

      let applied = 0;
      for (const pl of plans) {
        for (const item of pl.col.items) {
          if (item.text === pl.expected) {
            item.insertText(" ", Word.InsertLocation.replace);
            applied++;
          }
        }
      }

      if (applied > 0) await context.sync();
      return { applied };
    });
  }

  /**
   * Pure helper: normalize question text (without "Câu X:") for duplicate detection.
   */
  function normalizeForDuplicate(rawText) {
    return String(rawText || "")
      .replace(QUESTION_RE, "")
      .toLowerCase()
      .replace(/\s+/g, " ")
      .replace(/[.,;:!?()[\]"'“”‘’]/g, "")
      .trim();
  }

  /**
   * Group paragraph indices into question blocks: [{ qNumber, startIdx, endIdx, fullText }]
   */
  function groupParagraphsIntoQuestions(paraTexts) {
    const questions = [];
    let current = null;

    for (let i = 0; i < paraTexts.length; i++) {
      const txt = paraTexts[i] || "";
      const m = txt.match(QUESTION_RE);
      if (m) {
        if (current) {
          current.endIdx = i - 1;
          questions.push(current);
        }
        current = {
          qNumber: parseInt(m[2], 10),
          label: m[0].trim(),
          startIdx: i,
          endIdx: i,
          lines: [txt]
        };
      } else if (current) {
        // Stop collecting at explicit end markers like "HẾT" or "BẢNG ĐÁP ÁN"
        const trimmedUpper = txt.trim().toUpperCase();
        if (/^-*\s*(HẾT|BẢNG ĐÁP ÁN|ĐÁP ÁN)\s*-*$/.test(trimmedUpper)) {
          current.endIdx = i - 1;
          questions.push(current);
          current = null;
        } else {
          current.lines.push(txt);
        }
      }
    }

    if (current) {
      current.endIdx = paraTexts.length - 1;
      questions.push(current);
    }

    // Trim trailing blank lines from each question
    for (const q of questions) {
      while (q.endIdx > q.startIdx && (paraTexts[q.endIdx] || "").trim() === "") {
        q.endIdx--;
        q.lines.pop();
      }
      q.normalized = normalizeForDuplicate(q.lines.join(" "));
    }

    return questions;
  }

  function findDuplicateQuestions(questions) {
    const seen = new Map();
    const duplicates = [];
    for (const q of questions) {
      if (!q.normalized || q.normalized.length < 8) continue;
      if (seen.has(q.normalized)) {
        duplicates.push({
          duplicate: q,
          original: seen.get(q.normalized)
        });
      } else {
        seen.set(q.normalized, q);
      }
    }
    return duplicates;
  }

  async function findDuplicatesInWord(removeDupes) {
    return Word.run(async (context) => {
      const paras = context.document.body.paragraphs;
      paras.load("items/text");
      await context.sync();

      const texts = paras.items.map((p) => p.text || "");
      const questions = groupParagraphsIntoQuestions(texts);
      const dupes = findDuplicateQuestions(questions);

      if (dupes.length === 0) {
        return { totalQuestions: questions.length, duplicateCount: 0, details: [] };
      }

      const details = dupes.map((d) => `${d.duplicate.label} trùng ${d.original.label}`);

      if (removeDupes) {
        // Delete from bottom to top
        const sortedDupes = dupes.slice().sort((a, b) => b.duplicate.startIdx - a.duplicate.startIdx);
        for (const d of sortedDupes) {
          for (let i = d.duplicate.endIdx; i >= d.duplicate.startIdx; i--) {
            paras.items[i].delete();
          }
        }
      } else {
        // Highlight duplicate questions in yellow
        for (const d of dupes) {
          for (let i = d.duplicate.startIdx; i <= d.duplicate.endIdx; i++) {
            paras.items[i].font.highlightColor = "Yellow";
          }
        }
      }

      await context.sync();
      return {
        totalQuestions: questions.length,
        duplicateCount: dupes.length,
        details
      };
    });
  }

  // ============================================================================
  // 3. EXAM SHUFFLER (TRỘN ĐỀ TRẮC NGHIỆM — PRESERVES SUBSCRIPTS/EQUATIONS/IMAGES)
  // ============================================================================

  function isOptionLocked(optionTexts) {
    const joined = optionTexts.join(" ").toLowerCase();
    return LOCK_OPTION_PHRASES.some((phrase) => joined.includes(phrase));
  }

  function shuffleArray(arr, rng) {
    const copy = arr.slice();
    const rand = rng || Math.random;
    for (let i = copy.length - 1; i > 0; i--) {
      const j = Math.floor(rand() * (i + 1));
      const tmp = copy[i];
      copy[i] = copy[j];
      copy[j] = tmp;
    }
    return copy;
  }

  /**
   * Pure function: shuffle questions & options for one exam code and compute its Answer Key.
   */
  function generateShuffledVersion(parsedQuestions, config, rng) {
    const letters = ["A", "B", "C", "D"];
    const qIndices = parsedQuestions.map((_, i) => i);
    const orderedQIdx = config.shuffleQuestions ? shuffleArray(qIndices, rng) : qIndices;

    const versionQuestions = [];
    const answerKey = [];

    for (let newPos = 0; newPos < orderedQIdx.length; newPos++) {
      const origQ = parsedQuestions[orderedQIdx[newPos]];
      const optCount = origQ.options.length;
      const canShuffleOpts =
        config.shuffleOptions &&
        optCount >= 2 &&
        !isOptionLocked(origQ.options.map((o) => o.text));

      const optOrder = origQ.options.map((_, idx) => idx);
      const finalOptOrder = canShuffleOpts ? shuffleArray(optOrder, rng) : optOrder;

      let newCorrectLetter = "";
      const mappedOptions = finalOptOrder.map((origOptIdx, newOptPos) => {
        const opt = origQ.options[origOptIdx];
        const newLetter = letters[newOptPos] || String.fromCharCode(65 + newOptPos);
        if (origQ.correctIndex === origOptIdx) {
          newCorrectLetter = newLetter;
        }
        return {
          origOpt: opt,
          newLetter
        };
      });

      versionQuestions.push({
        newNumber: newPos + 1,
        origQuestion: origQ,
        options: mappedOptions
      });
      answerKey.push(newCorrectLetter || "?");
    }

    return { versionQuestions, answerKey };
  }

  /**
   * Safely replace a leading label (e.g. "Câu 12:" -> "Câu 1:" or "C." -> "A.")
   * inside Word OOXML <w:t> elements even if Word split the label across multiple runs!
   */
  function replacePrefixInOoxml(ooxml, prefixRegex, newPrefix, stripAnswerCue) {
    let xml = String(ooxml);

    // Locate <w:body>...</w:body> to only touch document text
    const bodyMatch = xml.match(/<w:body\b[^>]*>[\s\S]*?<\/w:body>/);
    if (!bodyMatch) return xml;

    let body = bodyMatch[0];

    // Collect all <w:t ...>...</w:t> matches inside body
    const wtRe = /(<w:t\b[^>]*>)([\s\S]*?)(<\/w:t>)/g;
    const runs = [];
    let m;
    while ((m = wtRe.exec(body)) !== null) {
      runs.push({
        fullStart: m.index,
        fullEnd: m.index + m[0].length,
        openTag: m[1],
        text: m[2],
        closeTag: m[3]
      });
    }

    if (runs.length > 0) {
      // Decode basic XML entities for matching
      const decode = (s) =>
        s
          .replace(/&amp;/g, "&")
          .replace(/&lt;/g, "<")
          .replace(/&gt;/g, ">")
          .replace(/&quot;/g, '"')
          .replace(/&apos;/g, "'");
      const encode = (s) =>
        s
          .replace(/&/g, "&amp;")
          .replace(/</g, "&lt;")
          .replace(/>/g, "&gt;");

      const decodedTexts = runs.map((r) => decode(r.text));
      const fullPlain = decodedTexts.join("");
      const prefMatch = fullPlain.match(prefixRegex);

      if (prefMatch) {
        const matchStart = prefMatch.index;
        const matchEnd = matchStart + prefMatch[0].length;
        // Preserve leading whitespace if any
        const leadingWs = prefMatch[0].match(/^\s*/)[0];
        const replacementText = leadingWs + newPrefix;

        let charPos = 0;
        let inserted = false;
        const updatedTexts = decodedTexts.map((txt) => {
          const rStart = charPos;
          const rEnd = charPos + txt.length;
          charPos = rEnd;

          if (rEnd <= matchStart || rStart >= matchEnd) {
            return txt;
          }
          const keepBefore = matchStart > rStart ? txt.slice(0, matchStart - rStart) : "";
          const keepAfter = matchEnd < rEnd ? txt.slice(matchEnd - rStart) : "";
          if (!inserted) {
            inserted = true;
            return keepBefore + replacementText + keepAfter;
          }
          return keepBefore + keepAfter;
        });

        // Rebuild body from right to left
        for (let i = runs.length - 1; i >= 0; i--) {
          const r = runs[i];
          const newEncoded = encode(updatedTexts[i]);
          const openTag = r.openTag.includes("xml:space")
            ? r.openTag
            : r.openTag.replace("<w:t", '<w:t xml:space="preserve"');
          body = body.slice(0, r.fullStart) + openTag + newEncoded + r.closeTag + body.slice(r.fullEnd);
        }
      }
    }

    // Optionally strip underline & red text color used to mark the correct answer in source exam
    if (stripAnswerCue) {
      body = body.replace(/<w:u\b[^>]*\/>/g, "");
      body = body.replace(/<w:color\b[^>]*w:val="(?:FF0000|C00000|E00000|D00000|EE0000|CC0000|red)"[^>]*\/>/gi, "");
    }

    return xml.slice(0, bodyMatch.index) + body + xml.slice(bodyMatch.index + bodyMatch[0].length);
  }

  function isRedHex(colorStr) {
    if (!colorStr || typeof colorStr !== "string") return false;
    const hex = colorStr.replace("#", "").trim().toUpperCase();
    if (hex.length !== 6) return false;
    const r = parseInt(hex.slice(0, 2), 16);
    const g = parseInt(hex.slice(2, 4), 16);
    const b = parseInt(hex.slice(4, 6), 16);
    return r >= 160 && g <= 80 && b <= 80;
  }

  /**
   * Main Office.js Exam Shuffler:
   * Reads questions & options via OOXML (preserving H2O, Equations, images),
   * generates N shuffled exam codes at the end of the document + Answer Key Table!
   */
  async function mixExamInWord(config) {
    const numVersions = Math.max(1, Math.min(20, parseInt(config.numVersions, 10) || 4));
    const startCode = parseInt(config.startCode, 10) || 101;
    const shuffleQuestions = config.shuffleQuestions !== false;
    const shuffleOptions = config.shuffleOptions !== false;

    return Word.run(async (context) => {
      const body = context.document.body;
      const paras = body.paragraphs;
      paras.load("items/text");
      await context.sync();

      const texts = paras.items.map((p) => p.text || "");
      const blocks = groupParagraphsIntoQuestions(texts);

      if (blocks.length === 0) {
        return {
          ok: false,
          message: "Không tìm thấy câu hỏi nào bắt đầu bằng 'Câu 1:' hoặc 'Câu 1.' trong tài liệu."
        };
      }

      // Parse each block into stem paragraphs + option paragraphs (A., B., C., D.)
      const parsedQuestions = [];
      let inlineOptionWarning = 0;

      for (const blk of blocks) {
        const stemIndices = [];
        const options = [];

        for (let idx = blk.startIdx; idx <= blk.endIdx; idx++) {
          const line = texts[idx] || "";
          const optMatch = line.match(OPTION_START_RE);
          if (optMatch && idx > blk.startIdx) {
            if (findInlineOptionSplits(line).length > 0) inlineOptionWarning++;
            options.push({
              paraIdx: idx,
              letter: optMatch[1],
              punct: optMatch[2],
              text: line,
              ooxmlRes: null,
              labelSearch: null
            });
          } else if (options.length === 0) {
            if (findInlineOptionSplits(line).length > 0) inlineOptionWarning++;
            stemIndices.push(idx);
          } else {
            // Continuation line belonging to previous option (rare)
            options[options.length - 1].extraIndices = options[options.length - 1].extraIndices || [];
            options[options.length - 1].extraIndices.push(idx);
          }
        }

        parsedQuestions.push({
          qNumber: blk.qNumber,
          stemIndices,
          stemOoxmlRes: [],
          options,
          correctIndex: -1
        });
      }

      if (inlineOptionWarning > 0) {
        return {
          ok: false,
          message:
            `Phát hiện ${inlineOptionWarning} dòng có nhiều phương án A/B/C/D nằm chung 1 dòng. ` +
            "Hãy bấm nút 'Xuống dòng A/B/C/D' ở tab Soạn đề trước khi trộn đề!"
        };
      }

      // Queue OOXML capture + correct-answer cue detection (underline / red color on option label)
      for (const q of parsedQuestions) {
        for (const sIdx of q.stemIndices) {
          q.stemOoxmlRes.push(paras.items[sIdx].getOoxml());
        }
        for (const opt of q.options) {
          const p = paras.items[opt.paraIdx];
          opt.ooxmlRes = p.getOoxml();
          const lbl = `${opt.letter}${opt.punct}`;
          const col = p.search(lbl, { matchCase: true, matchWildcards: false });
          col.load("items/font/underline, items/font/color, items/font/bold");
          opt.labelSearch = col;
        }
      }
      await context.sync();

      // Determine correct answer index for each question
      for (const q of parsedQuestions) {
        const cues = q.options.map((opt) => {
          const first = opt.labelSearch && opt.labelSearch.items && opt.labelSearch.items[0];
          const font = first ? first.font : null;
          const isUnderlined = font && font.underline && font.underline !== "None";
          const isRed = font && isRedHex(font.color);
          const isBold = font && font.bold === true;
          return { isUnderlined, isRed, isBold };
        });

        let found = cues.findIndex((c) => c.isUnderlined || c.isRed);
        if (found === -1) {
          // Fallback: if exactly 1 option label is bold and others are not
          const boldIndices = cues.map((c, i) => (c.isBold ? i : -1)).filter((i) => i !== -1);
          if (boldIndices.length === 1) found = boldIndices[0];
        }
        q.correctIndex = found;
      }

      // Generate N exam versions
      const codes = [];
      const allKeys = [];

      for (let v = 0; v < numVersions; v++) {
        const code = String(startCode + v);
        codes.push(code);

        const { versionQuestions, answerKey } = generateShuffledVersion(parsedQuestions, {
          shuffleQuestions,
          shuffleOptions
        });
        allKeys.push(answerKey);

        // Insert Page Break + Exam Code Header
        body.insertBreak(Word.BreakType.page, Word.InsertLocation.end);
        const hdr = body.insertParagraph(`MÃ ĐỀ: ${code}`, Word.InsertLocation.end);
        hdr.font.bold = true;
        hdr.font.size = 14;
        hdr.alignment = Word.Alignment.centered;

        // Insert each shuffled question & options using preserved OOXML
        for (const vq of versionQuestions) {
          const origQ = vq.origQuestion;
          for (let s = 0; s < origQ.stemOoxmlRes.length; s++) {
            let xml = origQ.stemOoxmlRes[s].value;
            if (s === 0) {
              xml = replacePrefixInOoxml(xml, QUESTION_RE, `Câu ${vq.newNumber}:`, false);
            }
            const pSlot = body.insertParagraph("", Word.InsertLocation.end);
            pSlot.insertOoxml(xml, Word.InsertLocation.replace);
          }

          for (const mappedOpt of vq.options) {
            const origOpt = mappedOpt.origOpt;
            const punct = origOpt.punct || ".";
            const xml = replacePrefixInOoxml(
              origOpt.ooxmlRes.value,
              OPTION_START_RE,
              `${mappedOpt.newLetter}${punct} `,
              true
            );
            const pSlot = body.insertParagraph("", Word.InsertLocation.end);
            pSlot.insertOoxml(xml, Word.InsertLocation.replace);
          }
        }
      }

      // Append Summary Answer Key Table on a new page
      body.insertBreak(Word.BreakType.page, Word.InsertLocation.end);
      const keyTitle = body.insertParagraph("BẢNG ĐÁP ÁN TỔNG HỢP", Word.InsertLocation.end);
      keyTitle.font.bold = true;
      keyTitle.font.size = 14;
      keyTitle.alignment = Word.Alignment.centered;

      const rows = [];
      rows.push(["Câu \\ Mã đề"].concat(codes.map((c) => `Mã ${c}`)));
      for (let qIdx = 0; qIdx < parsedQuestions.length; qIdx++) {
        const row = [`Câu ${qIdx + 1}`];
        for (let v = 0; v < numVersions; v++) {
          row.push(allKeys[v][qIdx] || "?");
        }
        rows.push(row);
      }

      const tbl = body.insertTable(rows.length, codes.length + 1, Word.InsertLocation.end, rows);
      tbl.styleBuiltIn = Word.BuiltInStyleName.gridTable1Light;

      await context.sync();

      const detectedAnswers = parsedQuestions.filter((q) => q.correctIndex !== -1).length;
      return {
        ok: true,
        questionCount: parsedQuestions.length,
        numVersions,
        codes,
        detectedAnswers
      };
    });
  }

  return {
    QUESTION_RE,
    OPTION_START_RE,
    findNumberNormalizations,
    applyNumberNormalizationsToString,
    normalizeNumbersInWord,
    findInlineOptionSplits,
    splitOptionsInWord,
    renumberQuestionsInWord,
    removeBlankParagraphsInWord,
    removeExtraSpacesInWord,
    normalizeForDuplicate,
    groupParagraphsIntoQuestions,
    findDuplicateQuestions,
    findDuplicatesInWord,
    isOptionLocked,
    generateShuffledVersion,
    replacePrefixInOoxml,
    mixExamInWord
  };
});
