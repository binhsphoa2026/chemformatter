/**
 * ChemFormatter Engine for Microsoft Word (Office.js — macOS, Windows, Web)
 * Zero-VBA, 100% client-side chemical formula, ion charge & reaction arrow formatter.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) {
    module.exports = factory();
  } else {
    root.ChemEngine = factory();
  }
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  const ELEMENTS_1 = new Set([
    "H", "B", "C", "N", "O", "F", "P", "S", "K", "V", "Y", "I", "W", "U"
  ]);

  const ELEMENTS_2 = new Set([
    "He", "Li", "Be", "Ne", "Na", "Mg", "Al", "Si", "Cl", "Ar",
    "Ca", "Sc", "Ti", "Cr", "Mn", "Fe", "Co", "Ni", "Cu", "Zn",
    "Ga", "Ge", "As", "Se", "Br", "Kr", "Rb", "Sr", "Zr", "Nb",
    "Mo", "Tc", "Ru", "Rh", "Pd", "Ag", "Cd", "In", "Sn", "Sb",
    "Te", "Xe", "Cs", "Ba", "La", "Ce", "Pr", "Nd", "Pm", "Sm",
    "Eu", "Gd", "Tb", "Dy", "Ho", "Er", "Tm", "Yb", "Lu", "Hf",
    "Ta", "Re", "Os", "Ir", "Pt", "Au", "Hg", "Tl", "Pb", "Bi",
    "Po", "At", "Rn", "Fr", "Ra", "Ac", "Th", "Pa", "Np", "Pu",
    "Am", "Cm", "Bk", "Cf", "Es", "Fm", "Md", "No", "Lr", "Rf",
    "Db", "Sg", "Bh", "Hs", "Mt", "Ds", "Rg", "Cn", "Nh", "Fl",
    "Mc", "Lv", "Ts", "Og"
  ]);

  const HOMONUCLEAR = new Set([
    "H2", "D2", "N2", "O2", "O3", "F2", "Cl2", "Br2", "I2",
    "P4", "S8", "S6", "S4", "S2", "C60", "C70", "As4", "Sb4", "Se8"
  ]);

  const MONOVALENT_IONS = new Set([
    "H+", "H-", "Li+", "Na+", "K+", "Rb+", "Cs+", "Ag+", "Cu+", "Au+", "Tl+",
    "F-", "Cl-", "Br-", "I-"
  ]);

  const POLYATOMIC_MULTI_IONS = new Set([
    "SO42-", "SO32-", "CO32-", "PO43-", "HPO42-", "CrO42-", "Cr2O72-",
    "SiO32-", "C2O42-", "S2O32-", "S2O82-", "S4O62-", "MnO42-", "FeO42-",
    "ZnO22-", "BeO22-", "PbO22-", "SnO22-", "SnO32-", "P2O74-", "HP2O73-",
    "AsO43-", "AsO33-", "BO33-", "O22-", "S22-", "Hg22+", "C22-"
  ]);

  const EXCLUDED_TOKENS = new Set([
    "CSS3", "USB2", "USB3", "USB4", "PS2", "PS3", "PS4", "PS5",
    "IP4", "IP6", "VB6", "OS2", "OS10", "IOS15", "IOS16", "IOS17",
    "IOS18", "ISO9001", "COVID19", "H1N1"
  ]);

  const STATE_LABELS = new Set([
    "r", "l", "k", "h", "g", "s", "aq", "dd", "khan",
    "dac", "loang", "đặc", "loãng", "đ"
  ]);

  const DEFAULT_OPTIONS = {
    subscripts: true,
    ions: true,
    arrows: true
  };

  function normalizeOptions(opts) {
    return Object.assign({}, DEFAULT_OPTIONS, opts || {});
  }

  function isUpper(ch) {
    return ch.length === 1 && ch >= "A" && ch <= "Z";
  }

  function isLower(ch) {
    return ch.length === 1 && ch >= "a" && ch <= "z";
  }

  function isDigit(ch) {
    return ch.length === 1 && ch >= "0" && ch <= "9";
  }

  function isT0BoundaryLeft(ch) {
    if (!ch) return true;
    return " \t\r\n\u00a0([,;:->=/\u2192\u21cc\u2194".indexOf(ch) !== -1;
  }

  function isT0BoundaryRight(ch) {
    if (!ch) return true;
    return " \t\r\n\u00a0)],;:.->=/\u2192\u21cc\u2194".indexOf(ch) !== -1;
  }

  function isTokenDelimiter(ch) {
    return " \t\r\n\v\u00a0,;:?!\"'\u201c\u201d\u2018\u2019<>/\\|{}\u2191\u2192\u2193\u2194\u21cc\u00b0".indexOf(ch) !== -1;
  }

  function isSingleElement(s) {
    if (s.length === 1) return ELEMENTS_1.has(s);
    if (s.length === 2) return ELEMENTS_2.has(s);
    return false;
  }

  function isValidCharge(s) {
    if (s === "+" || s === "-") return true;
    if (s.length === 2) {
      if (isDigit(s[0]) && s[0] !== "0" && (s[1] === "+" || s[1] === "-")) return true;
      if ((s[0] === "+" || s[0] === "-") && isDigit(s[1]) && s[1] !== "0") return true;
      if (s[0] === "n" && (s[1] === "+" || s[1] === "-")) return true;
    }
    return false;
  }

  /**
   * Parse neutral chemical formula `s`.
   * Returns { valid, elemCount, subs: [{ offset, length }] } (0-based offsets).
   */
  function parseFormula(s, allowSingle, allowPlaceholder) {
    const n = s.length;
    if (n === 0) return { valid: false, elemCount: 0, subs: [] };

    const stack = [];
    const subs = [];
    let elemCount = 0;
    let hasGroup = false;
    let p = 0;

    while (p < n) {
      const ch = s[p];
      if (ch === "(" || ch === "[") {
        stack.push({ ch, prevElems: elemCount });
        p++;
      } else if (ch === ")" || ch === "]") {
        if (stack.length === 0) return { valid: false, elemCount: 0, subs: [] };
        const top = stack.pop();
        if ((top.ch === "(" && ch !== ")") || (top.ch === "[" && ch !== "]")) {
          return { valid: false, elemCount: 0, subs: [] };
        }
        if (elemCount === top.prevElems) {
          return { valid: false, elemCount: 0, subs: [] };
        }
        hasGroup = true;
        p++;
        const dStart = p;
        while (p < n && isDigit(s[p])) p++;
        if (p > dStart) {
          const numStr = s.slice(dStart, p);
          if (numStr.length > 6 || parseInt(numStr, 10) < 2) {
            return { valid: false, elemCount: 0, subs: [] };
          }
          subs.push({ offset: dStart, length: p - dStart });
        }
      } else if (isUpper(ch)) {
        if (p + 1 < n && isLower(s[p + 1])) {
          const sym2 = s.slice(p, p + 2);
          if (ELEMENTS_2.has(sym2)) {
            elemCount++;
            p += 2;
          } else {
            return { valid: false, elemCount: 0, subs: [] };
          }
        } else {
          if (ELEMENTS_1.has(ch) || ch === "D" || (allowPlaceholder && (ch === "R" || ch === "M"))) {
            elemCount++;
            p++;
          } else {
            return { valid: false, elemCount: 0, subs: [] };
          }
        }
        const dStart = p;
        while (p < n && isDigit(s[p])) p++;
        if (p > dStart) {
          const numStr = s.slice(dStart, p);
          if (numStr.length > 6 || parseInt(numStr, 10) < 2) {
            return { valid: false, elemCount: 0, subs: [] };
          }
          subs.push({ offset: dStart, length: p - dStart });
        }
      } else {
        return { valid: false, elemCount: 0, subs: [] };
      }
    }

    if (stack.length > 0 || elemCount === 0 || s === "D") {
      return { valid: false, elemCount: 0, subs: [] };
    }

    if (elemCount === 1 && !allowSingle && !hasGroup) {
      if (!HOMONUCLEAR.has(s)) {
        return { valid: false, elemCount: 0, subs: [] };
      }
    }

    return { valid: true, elemCount, subs };
  }

  function stripOuterBrackets(unit, basePos) {
    let changed = true;
    while (changed && unit.length > 0) {
      changed = false;

      if (unit.endsWith(".")) {
        unit = unit.slice(0, -1);
        changed = true;
        continue;
      }

      if (unit.endsWith(")")) {
        const lastOpen = unit.lastIndexOf("(");
        if (lastOpen > 0) {
          const inner = unit.slice(lastOpen + 1, -1).toLowerCase();
          if (STATE_LABELS.has(inner)) {
            unit = unit.slice(0, lastOpen);
            changed = true;
            continue;
          }
        }
      }

      let depth = 0;
      for (let i = 0; i < unit.length; i++) {
        if (unit[i] === "(") depth++;
        else if (unit[i] === ")") depth--;
      }
      if (unit.endsWith(")") && depth < 0) {
        unit = unit.slice(0, -1);
        changed = true;
        continue;
      }
      if (unit.startsWith("(") && depth > 0) {
        unit = unit.slice(1);
        basePos++;
        changed = true;
        continue;
      }

      if (unit.startsWith("(") && unit.endsWith(")")) {
        let d = 0;
        let matchesEnd = true;
        for (let i = 0; i < unit.length; i++) {
          if (unit[i] === "(") d++;
          else if (unit[i] === ")") {
            d--;
            if (d === 0 && i < unit.length - 1) {
              matchesEnd = false;
              break;
            }
          }
        }
        if (matchesEnd && d === 0) {
          unit = unit.slice(1, -1);
          basePos++;
          changed = true;
          continue;
        }
      }

      let bdepth = 0;
      for (let i = 0; i < unit.length; i++) {
        if (unit[i] === "[") bdepth++;
        else if (unit[i] === "]") bdepth--;
      }
      if (unit.endsWith("]") && bdepth < 0) {
        unit = unit.slice(0, -1);
        changed = true;
        continue;
      }
      if (unit.startsWith("[") && bdepth > 0) {
        unit = unit.slice(1);
        basePos++;
        changed = true;
        continue;
      }
    }

    return { unit, basePos };
  }

  function parseGeneralCnH2n(body) {
    if (!body.startsWith("CnH2n")) return null;
    const ops = [{ relStart: 1, length: 1, kind: "SUB", expected: "n" }];
    let p = 5;
    if (p < body.length && (body[p] === "+" || body[p] === "-")) {
      let q = p + 1;
      while (q < body.length && isDigit(body[q])) q++;
      if (q > p + 1) p = q;
    }
    ops.push({ relStart: 3, length: p - 3, kind: "SUB", expected: body.slice(3, p) });

    const rest = body.slice(p);
    if (rest === "") return ops;

    const res = parseFormula(rest, true, false);
    if (!res.valid) return null;
    for (const sub of res.subs) {
      ops.push({
        relStart: p + sub.offset,
        length: sub.length,
        kind: "SUB",
        expected: rest.slice(sub.offset, sub.offset + sub.length)
      });
    }
    return ops;
  }

  function parseGeneralCxHy(body) {
    if (!body.startsWith("CxHy")) return null;
    const ops = [
      { relStart: 1, length: 1, kind: "SUB", expected: "x" },
      { relStart: 3, length: 1, kind: "SUB", expected: "y" }
    ];
    let p = 4;
    const n = body.length;
    while (p < n) {
      const ch = body[p];
      if (!isUpper(ch)) return null;
      if (p + 1 < n && isLower(body[p + 1]) && ELEMENTS_2.has(body.slice(p, p + 2))) {
        p += 2;
      } else if (ELEMENTS_1.has(ch)) {
        p += 1;
      } else {
        return null;
      }

      if (p < n && "ztmnab".indexOf(body[p]) !== -1) {
        if (p + 1 < n && isLower(body[p + 1])) return null;
        ops.push({ relStart: p, length: 1, kind: "SUB", expected: body[p] });
        p++;
      } else if (p < n && isDigit(body[p])) {
        const dStart = p;
        while (p < n && isDigit(body[p])) p++;
        const numStr = body.slice(dStart, p);
        if (numStr.length > 6 || parseInt(numStr, 10) < 2) return null;
        ops.push({ relStart: dStart, length: p - dStart, kind: "SUB", expected: numStr });
      }
    }
    return ops;
  }

  function parseGeneralFexOy(body) {
    const n = body.length;
    if (n < 4 || !isUpper(body[0])) return null;
    let p = 0;
    if (p + 1 < n && isLower(body[1]) && ELEMENTS_2.has(body.slice(0, 2))) {
      p = 2;
    } else if (ELEMENTS_1.has(body[0]) || body[0] === "M" || body[0] === "R") {
      p = 1;
    } else {
      return null;
    }
    if (p >= n || body[p] !== "x") return null;
    const xPos = p;
    p++;
    if (p >= n || !isUpper(body[p])) return null;
    if (p + 1 < n && isLower(body[p + 1]) && ELEMENTS_2.has(body.slice(p, p + 2))) {
      p += 2;
    } else if (ELEMENTS_1.has(body[p])) {
      p += 1;
    } else {
      return null;
    }
    if (p === n - 1 && body[p] === "y") {
      return [
        { relStart: xPos, length: 1, kind: "SUB", expected: "x" },
        { relStart: p, length: 1, kind: "SUB", expected: "y" }
      ];
    }
    return null;
  }

  function parsePolymerOrVarGroup(body) {
    const n = body.length;
    if (n < 4) return null;
    const last = body[n - 1];
    if (last !== "n" && last !== "m" && last !== "x") return null;
    const prev = body[n - 2];
    if (prev !== ")" && prev !== "]") return null;

    const prefix = body.slice(0, -1);
    if (prefix.startsWith("(") && prefix.endsWith(")") && (prefix.includes("-") || prefix.includes("="))) {
      const inner = prefix.slice(1, -1);
      const ops = [];
      let segStart = 0;
      let validAny = false;
      for (let i = 0; i <= inner.length; i++) {
        if (i === inner.length || inner[i] === "-" || inner[i] === "=") {
          const seg = inner.slice(segStart, i);
          if (seg !== "") {
            const res = parseFormula(seg, true, true);
            if (!res.valid) return null;
            validAny = true;
            for (const sub of res.subs) {
              ops.push({
                relStart: 1 + segStart + sub.offset,
                length: sub.length,
                kind: "SUB",
                expected: seg.slice(sub.offset, sub.offset + sub.length)
              });
            }
          }
          segStart = i + 1;
        }
      }
      if (validAny) {
        ops.push({ relStart: n - 1, length: 1, kind: "SUB", expected: last });
        return ops;
      }
      return null;
    }

    const res = parseFormula(prefix, false, true);
    if (res.valid) {
      const ops = res.subs.map((sub) => ({
        relStart: sub.offset,
        length: sub.length,
        kind: "SUB",
        expected: prefix.slice(sub.offset, sub.offset + sub.length)
      }));
      ops.push({ relStart: n - 1, length: 1, kind: "SUB", expected: last });
      return ops;
    }
    return null;
  }

  /**
   * Parse a single chemical unit and return a TargetSpan or null.
   */
  function parseUnitToSpan(rawUnit, rawBasePos, options) {
    const strippedObj = stripOuterBrackets(rawUnit, rawBasePos);
    const unit = strippedObj.unit;
    const basePos = strippedObj.basePos;
    if (!unit) return null;

    let c = 0;
    while (c < unit.length && isDigit(unit[c])) c++;
    if (c >= unit.length) return null;

    const body = unit.slice(c);
    if (EXCLUDED_TOKENS.has(body)) return null;

    const first = body[0];
    if (!isUpper(first) && first !== "(" && first !== "[") return null;

    const shiftOps = (ops) => {
      const filtered = ops.filter((op) => {
        if (op.kind === "SUB") return options.subscripts;
        if (op.kind === "SUP" || op.kind === "DELETE") return options.ions;
        return true;
      });
      if (filtered.length === 0) return null;
      return {
        start: basePos,
        end: basePos + unit.length,
        text: unit,
        ops: filtered.map((op) => ({
          relStart: c + op.relStart,
          length: op.length,
          kind: op.kind,
          expected: op.expected,
          replacement: op.replacement || ""
        }))
      };
    };

    if (options.subscripts) {
      let genOps =
        parseGeneralCnH2n(body) ||
        parseGeneralCxHy(body) ||
        parseGeneralFexOy(body) ||
        parsePolymerOrVarGroup(body);
      if (genOps) return shiftOps(genOps);
    }

    // Explicit caret ion charge: Formula^Charge
    const caret = body.indexOf("^");
    if (caret > 0 && body.indexOf("^", caret + 1) === -1) {
      const formulaPart = body.slice(0, caret);
      const chargePart = body.slice(caret + 1);
      if (isValidCharge(chargePart)) {
        const allowPh = chargePart === "n+" || chargePart === "n-";
        const res = parseFormula(formulaPart, true, allowPh);
        if (res.valid) {
          const ops = res.subs.map((sub) => ({
            relStart: sub.offset,
            length: sub.length,
            kind: "SUB",
            expected: formulaPart.slice(sub.offset, sub.offset + sub.length)
          }));
          ops.push({ relStart: caret, length: 1, kind: "DELETE", expected: "^" });
          ops.push({ relStart: caret + 1, length: chargePart.length, kind: "SUP", expected: chargePart });
          return shiftOps(ops);
        }
      }
      return null;
    } else if (caret === 0) {
      return null;
    }

    // Implicit ion charge (ends with '+' or '-')
    const lastCh = body[body.length - 1];
    if ((lastCh === "+" || lastCh === "-") && body.length >= 2) {
      const prevCh = body[body.length - 2];
      if (prevCh === "+" || prevCh === "-") return null;

      if (POLYATOMIC_MULTI_IONS.has(body)) {
        const formulaPart = body.slice(0, -2);
        const chargePart = body.slice(-2);
        const res = parseFormula(formulaPart, true, false);
        if (res.valid) {
          const ops = res.subs.map((sub) => ({
            relStart: sub.offset,
            length: sub.length,
            kind: "SUB",
            expected: formulaPart.slice(sub.offset, sub.offset + sub.length)
          }));
          ops.push({ relStart: body.length - 2, length: 2, kind: "SUP", expected: chargePart });
          return shiftOps(ops);
        }
      }

      if (body.length >= 4 && "23456789".includes(prevCh) && (body[body.length - 3] === ")" || body[body.length - 3] === "]")) {
        const formulaPart = body.slice(0, -2);
        const chargePart = body.slice(-2);
        const res = parseFormula(formulaPart, true, false);
        if (res.valid) {
          const ops = res.subs.map((sub) => ({
            relStart: sub.offset,
            length: sub.length,
            kind: "SUB",
            expected: formulaPart.slice(sub.offset, sub.offset + sub.length)
          }));
          ops.push({ relStart: body.length - 2, length: 2, kind: "SUP", expected: chargePart });
          return shiftOps(ops);
        }
      }

      if (body.length >= 3 && "234567".includes(prevCh)) {
        const elemPart = body.slice(0, -2);
        if (isSingleElement(elemPart)) {
          return shiftOps([{ relStart: body.length - 2, length: 2, kind: "SUP", expected: body.slice(-2) }]);
        }
      }

      const formulaPart = body.slice(0, -1);
      if (isSingleElement(formulaPart)) {
        if (MONOVALENT_IONS.has(body)) {
          return shiftOps([{ relStart: body.length - 1, length: 1, kind: "SUP", expected: lastCh }]);
        }
        return null;
      } else {
        const res = parseFormula(formulaPart, false, false);
        if (res.valid && res.elemCount >= 2) {
          const ops = res.subs.map((sub) => ({
            relStart: sub.offset,
            length: sub.length,
            kind: "SUB",
            expected: formulaPart.slice(sub.offset, sub.offset + sub.length)
          }));
          ops.push({ relStart: body.length - 1, length: 1, kind: "SUP", expected: lastCh });
          return shiftOps(ops);
        }
        if (formulaPart === "I3" || formulaPart === "N3" || formulaPart === "O3") {
          return shiftOps([
            { relStart: 1, length: 1, kind: "SUB", expected: formulaPart[1] },
            { relStart: 2, length: 1, kind: "SUP", expected: lastCh }
          ]);
        }
      }
      return null;
    }

    // Standard neutral chemical formula
    const res = parseFormula(body, false, false);
    if (res.valid && res.subs.length > 0) {
      const ops = res.subs.map((sub) => ({
        relStart: sub.offset,
        length: sub.length,
        kind: "SUB",
        expected: body.slice(sub.offset, sub.offset + sub.length)
      }));
      return shiftOps(ops);
    }

    return null;
  }

  function splitAndParseToken(tok, tokPos, options, spansOut) {
    const n = tok.length;
    if (n === 0) return;

    let hasUpper = false;
    let hasFormattable = false;
    let hasX = false;
    let hasY = false;

    for (let i = 0; i < n; i++) {
      const ch = tok[i];
      if (isUpper(ch)) hasUpper = true;
      else if (isDigit(ch) || ch === "+" || ch === "-" || ch === "^") hasFormattable = true;
      else if (ch === "x") hasX = true;
      else if (ch === "y") hasY = true;
    }

    if (!hasUpper) return;
    if (!hasFormattable) {
      if (hasX && hasY) {
        hasFormattable = true;
      } else if (
        tok.includes(")n") || tok.includes(")m") || tok.includes(")x") ||
        tok.includes("]n") || tok.includes("]m") || tok.includes("]x")
      ) {
        hasFormattable = true;
      }
    }
    if (!hasFormattable) return;

    // Polymer chain check first (before splitting on '-' or '=')
    if (options.subscripts) {
      const strippedObj = stripOuterBrackets(tok, tokPos);
      let c = 0;
      while (c < strippedObj.unit.length && isDigit(strippedObj.unit[c])) c++;
      if (c < strippedObj.unit.length) {
        const polyOps = parsePolymerOrVarGroup(strippedObj.unit.slice(c));
        if (polyOps && polyOps.length > 0) {
          spansOut.push({
            start: strippedObj.basePos,
            end: strippedObj.basePos + strippedObj.unit.length,
            text: strippedObj.unit,
            ops: polyOps.map((op) => ({
              relStart: c + op.relStart,
              length: op.length,
              kind: op.kind,
              expected: op.expected,
              replacement: ""
            }))
          });
          return;
        }
      }
    }

    let segStart = 0;
    for (let i = 0; i < n; i++) {
      const ch = tok[i];
      let isSep = false;
      if (ch === "." || ch === "\u00b7" || ch === "=" || ch === "\u2261") {
        isSep = true;
      } else if (ch === "+" || ch === "-") {
        if (i > segStart && tok[i - 1] === "^") {
          isSep = false;
        } else if (
          i >= segStart + 5 &&
          tok.slice(segStart, segStart + 5) === "CnH2n" &&
          i + 1 < n &&
          isDigit(tok[i + 1])
        ) {
          isSep = false;
        } else if (i + 1 < n) {
          const nextCh = tok[i + 1];
          if (isUpper(nextCh) || isDigit(nextCh) || nextCh === "(" || nextCh === "[") {
            isSep = true;
          }
        }
      }

      if (isSep) {
        if (i > segStart) {
          const sp = parseUnitToSpan(tok.slice(segStart, i), tokPos + segStart, options);
          if (sp) spansOut.push(sp);
        }
        segStart = i + 1;
      }
    }

    if (segStart < n) {
      const sp = parseUnitToSpan(tok.slice(segStart), tokPos + segStart, options);
      if (sp) spansOut.push(sp);
    }
  }

  /**
   * Collect all non-overlapping TargetSpans in a paragraph string.
   */
  function collectParagraphSpans(text, rawOptions) {
    const options = normalizeOptions(rawOptions);
    const spans = [];
    const n = text.length;
    if (n === 0) return spans;

    const consumed = new Uint8Array(n);
    let i = 0;

    // Pass 1: Arrows and temperature t0
    while (i < n) {
      const s4 = text.slice(i, i + 4);
      if (s4 === "<==>" || s4 === "<-->") {
        for (let k = i; k < i + 4; k++) consumed[k] = 1;
        if (options.arrows) {
          spans.push({
            start: i,
            end: i + 4,
            text: s4,
            ops: [{ relStart: 0, length: 4, kind: "REPLACE", expected: s4, replacement: "\u21cc" }]
          });
        }
        i += 4;
        continue;
      }
      if (s4 === "--->") {
        for (let k = i; k < i + 4; k++) consumed[k] = 1;
        if (options.arrows) {
          spans.push({
            start: i,
            end: i + 4,
            text: s4,
            ops: [{ relStart: 0, length: 4, kind: "REPLACE", expected: s4, replacement: "\u2192" }]
          });
        }
        i += 4;
        continue;
      }

      const s3 = text.slice(i, i + 3);
      if (s3 === "<=>" || s3 === "<->") {
        for (let k = i; k < i + 3; k++) consumed[k] = 1;
        if (options.arrows) {
          spans.push({
            start: i,
            end: i + 3,
            text: s3,
            ops: [{ relStart: 0, length: 3, kind: "REPLACE", expected: s3, replacement: "\u21cc" }]
          });
        }
        i += 3;
        continue;
      }
      if (s3 === "-->") {
        for (let k = i; k < i + 3; k++) consumed[k] = 1;
        if (options.arrows) {
          spans.push({
            start: i,
            end: i + 3,
            text: s3,
            ops: [{ relStart: 0, length: 3, kind: "REPLACE", expected: s3, replacement: "\u2192" }]
          });
        }
        i += 3;
        continue;
      }

      const s2 = text.slice(i, i + 2);
      if (s2 === "->") {
        consumed[i] = 1;
        consumed[i + 1] = 1;
        if (options.arrows) {
          spans.push({
            start: i,
            end: i + 2,
            text: s2,
            ops: [{ relStart: 0, length: 2, kind: "REPLACE", expected: s2, replacement: "\u2192" }]
          });
        }
        i += 2;
        continue;
      }
      if (s2 === "t0") {
        const leftCh = i > 0 ? text[i - 1] : "";
        const rightCh = i + 2 < n ? text[i + 2] : "";
        if (isT0BoundaryLeft(leftCh) && isT0BoundaryRight(rightCh)) {
          consumed[i] = 1;
          consumed[i + 1] = 1;
          if (options.arrows) {
            spans.push({
              start: i,
              end: i + 2,
              text: "t0",
              ops: [{ relStart: 1, length: 1, kind: "REPLACE", expected: "0", replacement: "\u00b0" }]
            });
          }
          i += 2;
          continue;
        }
      }

      i++;
    }

    // Pass 2: Chemical formula & ion tokens
    if (options.subscripts || options.ions) {
      i = 0;
      while (i < n) {
        if (consumed[i] || isTokenDelimiter(text[i])) {
          i++;
          continue;
        }
        const tokStart = i;
        while (i < n && !consumed[i] && !isTokenDelimiter(text[i])) {
          i++;
        }
        const tok = text.slice(tokStart, i);
        splitAndParseToken(tok, tokStart, options, spans);
      }
    }

    spans.sort((a, b) => a.start - b.start);
    return spans;
  }

  /**
   * Find all greedy left-to-right non-overlapping start positions of `needle` in `haystack`.
   */
  function findAllNonOverlapping(haystack, needle) {
    const positions = [];
    if (!needle) return positions;
    let pos = 0;
    while (pos <= haystack.length - needle.length) {
      const idx = haystack.indexOf(needle, pos);
      if (idx === -1) break;
      positions.push(idx);
      pos = idx + needle.length;
    }
    return positions;
  }

  /**
   * Escape Word Find special character `^` when matchWildcards is false.
   */
  function escapeWordSearch(str) {
    return str.replace(/\^/g, "^^");
  }

  function escapeHtml(s) {
    return s
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  /**
   * Render formatted HTML string for Live Preview in Taskpane / Web landing page.
   */
  function previewHtml(text, rawOptions) {
    const spans = collectParagraphSpans(text, rawOptions);
    if (spans.length === 0) return escapeHtml(text).replace(/\n/g, "<br>");

    let out = "";
    let cursor = 0;
    for (const sp of spans) {
      if (sp.start > cursor) {
        out += escapeHtml(text.slice(cursor, sp.start));
      }
      const opsSorted = sp.ops.slice().sort((a, b) => a.relStart - b.relStart);
      let subCur = 0;
      for (const op of opsSorted) {
        if (op.relStart > subCur) {
          out += escapeHtml(sp.text.slice(subCur, op.relStart));
        }
        const rawSeg = sp.text.slice(op.relStart, op.relStart + op.length);
        if (op.kind === "SUB") {
          out += "<sub>" + escapeHtml(rawSeg) + "</sub>";
        } else if (op.kind === "SUP") {
          out += "<sup>" + escapeHtml(rawSeg) + "</sup>";
        } else if (op.kind === "REPLACE") {
          out += '<span class="chem-sym">' + escapeHtml(op.replacement) + "</span>";
        } else if (op.kind === "DELETE") {
          // omit deleted '^'
        }
        subCur = op.relStart + op.length;
      }
      if (subCur < sp.text.length) {
        out += escapeHtml(sp.text.slice(subCur));
      }
      cursor = sp.end;
    }
    if (cursor < text.length) {
      out += escapeHtml(text.slice(cursor));
    }
    return out.replace(/\n/g, "<br>");
  }

  /**
   * Apply ChemFormatter across a list of loaded Word.Range / Word.Paragraph items
   * inside an active `Word.run(async (context) => ...)` session.
   * Uses a fast 3-sync pipeline (Sync A: unit searches, Sync B: sub-part searches, Sync C: apply edits).
   */
  async function applySpansToWordRanges(context, rangeItems, rawOptions, WordApi) {
    const options = normalizeOptions(rawOptions);
    const searchOpts = {
      matchCase: true,
      matchWildcards: false,
      ignorePunct: false,
      ignoreSpace: false
    };

    // Step 1: Parse all range texts in JS (0ms) and queue unit-level searches
    const paraPlans = [];
    for (const rng of rangeItems) {
      if (rng.isNullObject) continue;
      const text = rng.text || "";
      if (!text) continue;

      const spans = collectParagraphSpans(text, options);
      if (spans.length === 0) continue;

      // Group spans by exact span.text
      const byText = new Map();
      for (const sp of spans) {
        const escaped = escapeWordSearch(sp.text);
        if (escaped.length === 0 || escaped.length > 250) continue;
        if (!byText.has(sp.text)) {
          const allOcc = findAllNonOverlapping(text, sp.text);
          const searchCollection = rng.search(escaped, searchOpts);
          searchCollection.load("items/text");
          byText.set(sp.text, {
            spanText: sp.text,
            allOcc,
            searchCollection,
            spans: []
          });
        }
        byText.get(sp.text).spans.push(sp);
      }

      if (byText.size > 0) {
        paraPlans.push({ rng, text, byText });
      }
    }

    if (paraPlans.length === 0) return 0;

    // Sync A: Execute all unit-level searches across the document at once
    await context.sync();

    // Step 2: Match each TargetSpan to its exact Word.Range, and queue sub-searches inside complex units
    const directReplacements = []; // Whole-unit replacements (e.g. "->" -> "→", "<=>" -> "⇌")
    const unitTasks = [];          // Units needing sub-searches ("H2SO4", "SO4^2-", "t0", etc.)
    const fallbackSearches = [];   // Context-disambiguated searches if inline equation/field shifted counts

    for (const plan of paraPlans) {
      for (const group of plan.byText.values()) {
        const exactItems = group.searchCollection.items.filter((it) => it.text === group.spanText);

        for (const sp of group.spans) {
          const occIdx = group.allOcc.indexOf(sp.start);
          if (occIdx !== -1 && exactItems.length === group.allOcc.length) {
            const unitRange = exactItems[occIdx];
            scheduleUnitOps(unitRange, sp, searchOpts, directReplacements, unitTasks);
          } else {
            // Fallback: use unique surrounding context slice if occurrence counts differed
            const ctxLeft = Math.max(0, sp.start - 4);
            const ctxRight = Math.min(plan.text.length, sp.end + 4);
            const ctxStr = plan.text.slice(ctxLeft, ctxRight);
            const ctxEsc = escapeWordSearch(ctxStr);
            if (ctxEsc.length <= 250 && findAllNonOverlapping(plan.text, ctxStr).length === 1) {
              const ctxCol = plan.rng.search(ctxEsc, searchOpts);
              ctxCol.load("items/text");
              fallbackSearches.push({
                ctxCol,
                ctxStr,
                offsetInCtx: sp.start - ctxLeft,
                sp
              });
            }
          }
        }
      }
    }

    // Optional Sync A2 only if fallback context searches were needed
    if (fallbackSearches.length > 0) {
      await context.sync();
      for (const fb of fallbackSearches) {
        const items = fb.ctxCol.items.filter((it) => it.text === fb.ctxStr);
        if (items.length === 1) {
          const subCol = items[0].search(escapeWordSearch(fb.sp.text), searchOpts);
          subCol.load("items/text");
          fb.subCol = subCol;
          fb.occInCtx = findAllNonOverlapping(fb.ctxStr, fb.sp.text).indexOf(fb.offsetInCtx);
        }
      }
      await context.sync();
      for (const fb of fallbackSearches) {
        if (fb.subCol && fb.occInCtx !== -1) {
          const exact = fb.subCol.items.filter((it) => it.text === fb.sp.text);
          if (fb.occInCtx < exact.length) {
            scheduleUnitOps(exact[fb.occInCtx], fb.sp, searchOpts, directReplacements, unitTasks);
          }
        }
      }
    }

    // Sync B: Execute all sub-searches inside matched chemical units at once
    if (unitTasks.length > 0) {
      await context.sync();
    }

    // Step 3: Queue ALL formatting & text mutations in a SINGLE final sync (1-step Cmd+Z Undo!)
    let appliedCount = 0;
    const replaceLoc = (WordApi && WordApi.InsertLocation && WordApi.InsertLocation.replace) || "Replace";

    // 3a. Apply SUB and SUP first while unit text offsets are untouched, then DELETE/REPLACE inside units
    const deferredTextEdits = [];

    for (const task of unitTasks) {
      for (const opEntry of task.opEntries) {
        const { op, subCol, occIdx, totalOcc } = opEntry;
        const exactSubItems = subCol.items.filter((it) => it.text === op.expected);
        if (occIdx === -1 || exactSubItems.length !== totalOcc) continue;

        const targetRange = exactSubItems[occIdx];
        if (op.kind === "SUB") {
          // Idempotency guard: never overwrite characters already formatted as Superscript
          if (targetRange.font.superscript === false) {
            if (targetRange.font.subscript !== true) {
              targetRange.font.subscript = true;
              appliedCount++;
            }
          }
        } else if (op.kind === "SUP") {
          if (targetRange.font.subscript !== false) {
            targetRange.font.subscript = false;
          }
          if (targetRange.font.superscript !== true) {
            targetRange.font.superscript = true;
            appliedCount++;
          }
        } else if (op.kind === "DELETE") {
          deferredTextEdits.push({ range: targetRange, text: "" });
        } else if (op.kind === "REPLACE") {
          deferredTextEdits.push({ range: targetRange, text: op.replacement });
        }
      }
    }

    // 3b. Queue deferred unit text edits ("^" deletion, "0" -> "°" in "t0")
    for (const edit of deferredTextEdits) {
      edit.range.insertText(edit.text, replaceLoc);
      appliedCount++;
    }

    // 3c. Queue whole-span arrow replacements ("->" -> "→", "<=>" -> "⇌")
    for (const rep of directReplacements) {
      rep.range.insertText(rep.replacement, replaceLoc);
      appliedCount++;
    }

    if (appliedCount > 0) {
      await context.sync();
    }

    return appliedCount;
  }

  function scheduleUnitOps(unitRange, sp, searchOpts, directReplacements, unitTasks) {
    // Fast path: single whole-span replacement (e.g. reaction arrows)
    if (
      sp.ops.length === 1 &&
      sp.ops[0].kind === "REPLACE" &&
      sp.ops[0].relStart === 0 &&
      sp.ops[0].length === sp.text.length
    ) {
      directReplacements.push({
        range: unitRange,
        replacement: sp.ops[0].replacement
      });
      return;
    }

    // Group sub-searches by expected substring inside sp.text
    const bySubText = new Map();
    const opEntries = [];

    for (const op of sp.ops) {
      if (!bySubText.has(op.expected)) {
        const allSubOcc = findAllNonOverlapping(sp.text, op.expected);
        const subCol = unitRange.search(escapeWordSearch(op.expected), searchOpts);
        subCol.load("items/text, items/font/subscript, items/font/superscript");
        bySubText.set(op.expected, { allSubOcc, subCol });
      }
      const subGroup = bySubText.get(op.expected);
      opEntries.push({
        op,
        subCol: subGroup.subCol,
        occIdx: subGroup.allSubOcc.indexOf(op.relStart),
        totalOcc: subGroup.allSubOcc.length
      });
    }

    unitTasks.push({ opEntries });
  }

  /**
   * High-level Office.js runner for Word (macOS, Windows, Web).
   * @param {"auto"|"document"|"selection"|"paragraph"} mode
   * @param {object} rawOptions
   * @returns {Promise<{applied: number, scope: string}>}
   */
  async function formatInWord(mode, rawOptions) {
    const options = normalizeOptions(rawOptions);

    return Word.run(async (context) => {
      let actualScope = mode || "auto";
      const selection = context.document.getSelection();

      if (actualScope === "auto") {
        selection.load("isEmpty, text");
        await context.sync();
        const hasSelection =
          selection.isEmpty === false &&
          typeof selection.text === "string" &&
          selection.text.replace(/[\r\n\u0007]/g, "").length > 0;
        actualScope = hasSelection ? "selection" : "document";
      }

      if (actualScope === "selection") {
        selection.load("isEmpty, text");
        const selParas = selection.paragraphs;
        selParas.load("items");
        await context.sync();

        if (selection.isEmpty || !selection.text || selection.text.replace(/[\r\n\u0007]/g, "").length === 0) {
          return { applied: 0, scope: "empty-selection" };
        }

        // Clamp each paragraph in selection to exact selection boundaries
        const clampedRanges = [];
        for (const p of selParas.items) {
          if (typeof p.getRange === "function") {
            const pRange = p.getRange();
            if (typeof pRange.intersectWithOrNullObject === "function") {
              const clipped = pRange.intersectWithOrNullObject(selection);
              clipped.load("isNullObject, text");
              clampedRanges.push(clipped);
            } else {
              p.load("text");
              clampedRanges.push(p);
            }
          } else {
            p.load("text");
            clampedRanges.push(p);
          }
        }
        await context.sync();

        const applied = await applySpansToWordRanges(context, clampedRanges, options, Word);
        return { applied, scope: "selection" };
      }

      if (actualScope === "paragraph") {
        const selParas = selection.paragraphs;
        selParas.load("items/text");
        await context.sync();
        const firstPara = selParas.items.length > 0 ? [selParas.items[0]] : [];
        const applied = await applySpansToWordRanges(context, firstPara, options, Word);
        return { applied, scope: "paragraph" };
      }

      // Whole document: main body (including all tables) + section headers & footers
      const bodyParas = context.document.body.paragraphs;
      bodyParas.load("items/text");

      const sections = context.document.sections;
      sections.load("items");
      await context.sync();

      const allParagraphCollections = [bodyParas];

      // Safely load Primary headers & footers across sections
      try {
        for (const sec of sections.items) {
          const hdr = sec.getHeader("Primary");
          const ftr = sec.getFooter("Primary");
          hdr.paragraphs.load("items/text");
          ftr.paragraphs.load("items/text");
          allParagraphCollections.push(hdr.paragraphs, ftr.paragraphs);
        }
        await context.sync();
      } catch (_err) {
        // Ignore if headers/footers are unsupported in a restricted view
      }

      const allItems = [];
      for (const col of allParagraphCollections) {
        if (col && Array.isArray(col.items)) {
          for (const it of col.items) {
            allItems.push(it);
          }
        }
      }

      const applied = await applySpansToWordRanges(context, allItems, options, Word);
      return { applied, scope: "document" };
    });
  }

  /**
   * Clear Subscript and Superscript formatting on current selection.
   */
  async function clearInWordSelection() {
    return Word.run(async (context) => {
      const sel = context.document.getSelection();
      sel.load("isEmpty, text");
      await context.sync();

      if (sel.isEmpty || !sel.text) {
        return { cleared: false };
      }
      sel.font.subscript = false;
      sel.font.superscript = false;
      await context.sync();
      return { cleared: true };
    });
  }

  const REACTION_ARROWS = [
    { id: "to", label: "t°", top: "t0", bottom: "", eq: false },
    { id: "h2so4_to", label: "H₂SO₄ đ, t°", top: "H2SO4 đ, t0", bottom: "", eq: false },
    { id: "este", label: "đ/c Este", top: "H2SO4 đặc", bottom: "t0", eq: true },
    { id: "ni_to_p", label: "Ni, t°, p", top: "Ni, t0, p", bottom: "", eq: false },
    { id: "lialh4", label: "LiAlH₄, t°", top: "LiAlH4, t0", bottom: "", eq: false },
    { id: "h_plus", label: "H⁺, t°", top: "H+, t0", bottom: "", eq: false },
    { id: "xt_to", label: "xt, t°", top: "xt, t0", bottom: "", eq: false },
    { id: "cao_to", label: "CaO, t°", top: "CaO, t0", bottom: "", eq: false },
    { id: "ni_to", label: "Ni, t°", top: "Ni, t0", bottom: "", eq: false },
    { id: "pd_to", label: "Pđ, t°", top: "Pđ, t0", bottom: "", eq: false },
    { id: "cracking", label: "Cracking", top: "xt, cracking", bottom: "t0", eq: false },
    { id: "thuan_nghich", label: "Thuận nghịch ⇌", top: "", bottom: "", eq: true }
  ];

  function escapeXml(s) {
    return String(s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function ommlRun(text) {
    if (!text) return "";
    return (
      '<m:r><m:rPr><m:nor/></m:rPr>' +
      '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>' +
      '<m:t xml:space="preserve">' + escapeXml(text) + "</m:t></m:r>"
    );
  }

  /**
   * Convert a chemical condition string (e.g. "H2SO4 đ, t0", "H+, t0") into OMML runs
   * with proper <m:sSub> and <m:sSup> elements so it renders crisply in Word Equation.
   */
  function chemTextToOmml(rawText) {
    if (!rawText) return "";
    const text = String(rawText).trim();
    const spans = collectParagraphSpans(text, DEFAULT_OPTIONS);
    if (spans.length === 0) return ommlRun(text);

    // Flatten into character-level styled segments: { text, style: "" | "SUB" | "SUP" }
    const segments = [];
    const pushSeg = (str, style) => {
      if (!str) return;
      if (segments.length > 0 && segments[segments.length - 1].style === style) {
        segments[segments.length - 1].text += str;
      } else {
        segments.push({ text: str, style });
      }
    };

    let cursor = 0;
    for (const sp of spans) {
      if (sp.start > cursor) pushSeg(text.slice(cursor, sp.start), "");
      const opsSorted = sp.ops.slice().sort((a, b) => a.relStart - b.relStart);
      let subCur = 0;
      for (const op of opsSorted) {
        if (op.relStart > subCur) pushSeg(sp.text.slice(subCur, op.relStart), "");
        const segTxt = sp.text.slice(op.relStart, op.relStart + op.length);
        if (op.kind === "SUB") pushSeg(segTxt, "SUB");
        else if (op.kind === "SUP") pushSeg(segTxt, "SUP");
        else if (op.kind === "REPLACE") pushSeg(op.replacement, "");
        subCur = op.relStart + op.length;
      }
      if (subCur < sp.text.length) pushSeg(sp.text.slice(subCur), "");
      cursor = sp.end;
    }
    if (cursor < text.length) pushSeg(text.slice(cursor), "");

    let xml = "";
    let i = 0;
    while (i < segments.length) {
      const cur = segments[i];
      if (cur.style === "") {
        const next1 = segments[i + 1];
        const next2 = segments[i + 2];
        if (next1 && (next1.style === "SUB" || next1.style === "SUP")) {
          // Attach subscript/superscript to the last character of cur.text
          const prefix = cur.text.slice(0, -1);
          const baseCh = cur.text.slice(-1);
          if (prefix) xml += ommlRun(prefix);

          if (next1.style === "SUB" && next2 && next2.style === "SUP") {
            xml +=
              "<m:sSubSup><m:e>" + ommlRun(baseCh) + "</m:e>" +
              "<m:sub>" + ommlRun(next1.text) + "</m:sub>" +
              "<m:sup>" + ommlRun(next2.text) + "</m:sup></m:sSubSup>";
            i += 3;
          } else if (next1.style === "SUB") {
            xml +=
              "<m:sSub><m:e>" + ommlRun(baseCh) + "</m:e>" +
              "<m:sub>" + ommlRun(next1.text) + "</m:sub></m:sSub>";
            i += 2;
          } else {
            xml +=
              "<m:sSup><m:e>" + ommlRun(baseCh) + "</m:e>" +
              "<m:sup>" + ommlRun(next1.text) + "</m:sup></m:sSup>";
            i += 2;
          }
        } else {
          xml += ommlRun(cur.text);
          i++;
        }
      } else {
        xml += ommlRun(cur.text);
        i++;
      }
    }
    return xml;
  }

  /**
   * Build a complete Word OOXML package containing an inline Word Equation
   * for a chemical reaction arrow (→ or ⇌) with optional top/bottom conditions.
   */
  function buildReactionArrowOoxml(topText, bottomText, isEquilibrium) {
    const arrowChar = isEquilibrium ? "\u21cc" : "\u2192";
    const top = (topText || "").trim();
    const bottom = (bottomText || "").trim();

    let mathInner = ommlRun(arrowChar);
    if (top && bottom) {
      mathInner =
        "<m:limLow><m:e>" +
        "<m:limUpp><m:e>" + ommlRun(arrowChar) + "</m:e>" +
        "<m:lim>" + chemTextToOmml(top) + "</m:lim></m:limUpp>" +
        "</m:e><m:lim>" + chemTextToOmml(bottom) + "</m:lim></m:limLow>";
    } else if (top) {
      mathInner =
        "<m:limUpp><m:e>" + ommlRun(arrowChar) + "</m:e>" +
        "<m:lim>" + chemTextToOmml(top) + "</m:lim></m:limUpp>";
    } else if (bottom) {
      mathInner =
        "<m:limLow><m:e>" + ommlRun(arrowChar) + "</m:e>" +
        "<m:lim>" + chemTextToOmml(bottom) + "</m:lim></m:limLow>";
    }

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
      '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
      '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      "</Relationships></pkg:xmlData></pkg:part>" +
      '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
      '<pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
      'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">' +
      "<w:body><w:p>" +
      '<w:r><w:t xml:space="preserve"> </w:t></w:r>' +
      "<m:oMath>" + mathInner + "</m:oMath>" +
      '<w:r><w:t xml:space="preserve"> </w:t></w:r>' +
      "</w:p></w:body></w:document></pkg:xmlData></pkg:part></pkg:package>"
    );
  }

  /**
   * Insert a formatted Word Equation reaction arrow at the current selection/cursor.
   */
  async function insertReactionArrowInWord(topText, bottomText, isEquilibrium) {
    const ooxml = buildReactionArrowOoxml(topText, bottomText, isEquilibrium);
    return Word.run(async (context) => {
      const sel = context.document.getSelection();
      sel.insertOoxml(ooxml, Word.InsertLocation.replace);
      await context.sync();
      return { inserted: true };
    });
  }

  function findNumberNormalizations(text, mode) {
    const edits = [];
    if (!text) return edits;

    if (mode === "comma0") {
      const re = /(^|[^\d,])(\d+),(\d*?)0+(?=[^\d,]|$)/g;
      let m;
      while ((m = re.exec(text)) !== null) {
        const prefixLen = m[1].length;
        const start = m.index + prefixLen;
        const oldText = m[0].slice(prefixLen);
        const newText = m[3].length > 0 ? `${m[2]},${m[3]}` : m[2];
        if (newText !== oldText) {
          edits.push({ start, length: oldText.length, oldText, newText });
        }
      }
    } else if (mode === "dot0") {
      const re = /(^|[^\d.])(\d+)\.(\d*?)0+(?=[^\d.]|$)/g;
      let m;
      while ((m = re.exec(text)) !== null) {
        const prefixLen = m[1].length;
        const start = m.index + prefixLen;
        const oldText = m[0].slice(prefixLen);
        const newText = m[3].length > 0 ? `${m[2]}.${m[3]}` : m[2];
        if (newText !== oldText) {
          edits.push({ start, length: oldText.length, oldText, newText });
        }
      }
    } else if (mode === "commaSpace") {
      const re = /(\d+),\s+(\d+)/g;
      let m;
      while ((m = re.exec(text)) !== null) {
        const rest = text.slice(m.index + m[0].length);
        if (/^,\s*\d/.test(rest)) continue;
        const before = text.slice(0, m.index);
        if (/\d,\s*$/.test(before)) continue;
        edits.push({ start: m.index, length: m[0].length, oldText: m[0], newText: `${m[1]},${m[2]}` });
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

  return {
    DEFAULT_OPTIONS,
    REACTION_ARROWS,
    collectParagraphSpans,
    findAllNonOverlapping,
    escapeWordSearch,
    previewHtml,
    applySpansToWordRanges,
    formatInWord,
    clearInWordSelection,
    chemTextToOmml,
    buildReactionArrowOoxml,
    insertReactionArrowInWord,
    findNumberNormalizations,
    applyNumberNormalizationsToString,
    normalizeNumbersInWord
  };
});
