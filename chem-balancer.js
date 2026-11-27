/**
 * Exact Chemical Equation Balancer (BigInt Rational Matrix Null-Space Solver)
 * 100% client-side, 0ms, mathematically exact — supports redox, ions, hydrates,
 * complex brackets, and organic formulas.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) {
    module.exports = factory();
  } else {
    root.ChemBalancer = factory();
  }
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  const ELEMENTS_1 = new Set([
    "H", "B", "C", "N", "O", "F", "P", "S", "K", "V", "Y", "I", "W", "U", "D"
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

  const POLYATOMIC_MULTI_IONS = new Set([
    "SO42-", "SO32-", "CO32-", "PO43-", "HPO42-", "CrO42-", "Cr2O72-",
    "SiO32-", "C2O42-", "S2O32-", "S2O82-", "S4O62-", "MnO42-", "FeO42-",
    "ZnO22-", "BeO22-", "PbO22-", "SnO22-", "SnO32-", "P2O74-", "HP2O73-",
    "AsO43-", "AsO33-", "BO33-", "O22-", "S22-", "Hg22+", "C22-"
  ]);

  const SUB_MAP = {
    "₀": "0", "₁": "1", "₂": "2", "₃": "3", "₄": "4",
    "₅": "5", "₆": "6", "₇": "7", "₈": "8", "₉": "9"
  };

  const SUP_MAP = {
    "⁰": "0", "¹": "1", "²": "2", "³": "3", "⁴": "4",
    "⁵": "5", "⁶": "6", "⁷": "7", "⁸": "8", "⁹": "9",
    "⁺": "+", "⁻": "-"
  };

  // ============================================================================
  // EXACT BIGINT RATIONAL ARITHMETIC
  // ============================================================================

  function absBig(a) {
    return a < 0n ? -a : a;
  }

  function gcdBig(a, b) {
    a = absBig(a);
    b = absBig(b);
    while (b !== 0n) {
      const t = a % b;
      a = b;
      b = t;
    }
    return a === 0n ? 1n : a;
  }

  function lcmBig(a, b) {
    if (a === 0n || b === 0n) return 0n;
    return absBig(a / gcdBig(a, b) * b);
  }

  function frac(n, d) {
    n = BigInt(n);
    d = BigInt(d === undefined ? 1n : d);
    if (d === 0n) throw new Error("Division by zero");
    if (n === 0n) return { n: 0n, d: 1n };
    if (d < 0n) {
      n = -n;
      d = -d;
    }
    const g = gcdBig(n, d);
    return { n: n / g, d: d / g };
  }

  function fAdd(a, b) {
    return frac(a.n * b.d + b.n * a.d, a.d * b.d);
  }

  function fSub(a, b) {
    return frac(a.n * b.d - b.n * a.d, a.d * b.d);
  }

  function fMul(a, b) {
    return frac(a.n * b.n, a.d * b.d);
  }

  function fDiv(a, b) {
    return frac(a.n * b.d, a.d * b.n);
  }

  // ============================================================================
  // FORMULA & SPECIES PARSER
  // ============================================================================

  function normalizeUnicodeScripts(s) {
    let out = "";
    let inSup = false;
    for (let i = 0; i < s.length; i++) {
      const ch = s[i];
      if (SUB_MAP[ch]) {
        inSup = false;
        out += SUB_MAP[ch];
      } else if (SUP_MAP[ch]) {
        if (!inSup) {
          out += "^";
          inSup = true;
        }
        out += SUP_MAP[ch];
      } else {
        inSup = false;
        out += ch;
      }
    }
    return out;
  }

  function stripStateAndArrows(term) {
    let s = term.trim();
    // Strip trailing gas/precipitate arrows ↑ ↓
    s = s.replace(/[↑↓]+$/g, "").trim();
    // Strip trailing state labels like (r), (l), (k), (g), (s), (aq), (dd), (đặc), (loãng)
    s = s.replace(/\((?:r|l|k|h|g|s|aq|dd|đặc|loãng|khan|đ|dac|loang)\)$/i, "").trim();
    return s;
  }

  function parseChargeFromSpecies(rawFormula) {
    let formula = rawFormula.trim();
    let charge = 0;

    // Explicit electron: e- or e^-
    if (formula === "e-" || formula === "e^-") {
      return { formulaPart: "", charge: -1, isElectron: true };
    }

    // Explicit caret charge: SO4^2-, Fe^3+, NH4^+, Fe^+3
    const caret = formula.indexOf("^");
    if (caret > 0) {
      const fPart = formula.slice(0, caret);
      const cPart = formula.slice(caret + 1);
      const m1 = cPart.match(/^(\d*)([+-])$/);
      const m2 = cPart.match(/^([+-])(\d+)$/);
      if (m1) {
        const mag = m1[1] ? parseInt(m1[1], 10) : 1;
        charge = m1[2] === "+" ? mag : -mag;
        return { formulaPart: fPart, charge, isElectron: false };
      }
      if (m2) {
        const mag = parseInt(m2[2], 10);
        charge = m2[1] === "+" ? mag : -mag;
        return { formulaPart: fPart, charge, isElectron: false };
      }
    }

    // Implicit charge ending in + or -
    if (formula.endsWith("+") || formula.endsWith("-")) {
      const sign = formula.endsWith("+") ? 1 : -1;

      // Known polyatomic multi-charge ions: SO42-, Cr2O72-, PO43-
      if (POLYATOMIC_MULTI_IONS.has(formula)) {
        const mag = parseInt(formula[formula.length - 2], 10);
        return { formulaPart: formula.slice(0, -2), charge: sign * mag, isElectron: false };
      }

      // Bracketed complex ion: [Fe(CN)6]3-, [Zn(OH)4]2-
      if (formula.length >= 4 && /[2-9]/.test(formula[formula.length - 2]) && /[\])]/.test(formula[formula.length - 3])) {
        const mag = parseInt(formula[formula.length - 2], 10);
        return { formulaPart: formula.slice(0, -2), charge: sign * mag, isElectron: false };
      }

      // Monatomic multi-charge ion: Fe2+, Fe3+, Cu2+, O2-, N3-
      if (formula.length >= 3 && /[2-7]/.test(formula[formula.length - 2])) {
        const elem = formula.slice(0, -2);
        if (ELEMENTS_1.has(elem) || ELEMENTS_2.has(elem)) {
          const mag = parseInt(formula[formula.length - 2], 10);
          return { formulaPart: elem, charge: sign * mag, isElectron: false };
        }
      }

      // Single-charge ion: H+, Na+, Cl-, OH-, NH4+, MnO4-, CH3COO-
      return { formulaPart: formula.slice(0, -1), charge: sign, isElectron: false };
    }

    return { formulaPart: formula, charge: 0, isElectron: false };
  }

  function parseAtomCountsSegment(seg) {
    // Strip organic bond symbols inside formula like CH3-CH2-OH or CH2=CH2 or CH≡CH
    const s = seg.replace(/[-=≡]/g, "");
    const stack = [new Map()];
    let i = 0;
    const n = s.length;

    while (i < n) {
      const ch = s[i];
      if (ch === "(" || ch === "[") {
        stack.push(new Map());
        i++;
      } else if (ch === ")" || ch === "]") {
        if (stack.length < 2) {
          throw new Error(`Ngoặc không khớp trong công thức "${seg}"`);
        }
        i++;
        let dStart = i;
        while (i < n && s[i] >= "0" && s[i] <= "9") i++;
        const mult = i > dStart ? parseInt(s.slice(dStart, i), 10) : 1;
        const group = stack.pop();
        const top = stack[stack.length - 1];
        for (const [el, cnt] of group.entries()) {
          top.set(el, (top.get(el) || 0) + cnt * mult);
        }
      } else if (ch >= "A" && ch <= "Z") {
        let elem = ch;
        if (i + 1 < n && s[i + 1] >= "a" && s[i + 1] <= "z") {
          const sym2 = s.slice(i, i + 2);
          if (ELEMENTS_2.has(sym2)) {
            elem = sym2;
            i += 2;
          } else {
            throw new Error(`Ký hiệu nguyên tố không hợp lệ "${sym2}" trong "${seg}"`);
          }
        } else {
          if (ELEMENTS_1.has(ch)) {
            i += 1;
          } else {
            throw new Error(`Ký hiệu nguyên tố không hợp lệ "${ch}" trong "${seg}"`);
          }
        }
        let dStart = i;
        while (i < n && s[i] >= "0" && s[i] <= "9") i++;
        const cnt = i > dStart ? parseInt(s.slice(dStart, i), 10) : 1;
        const top = stack[stack.length - 1];
        top.set(elem, (top.get(elem) || 0) + cnt);
      } else {
        throw new Error(`Ký tự không hợp lệ "${ch}" trong công thức "${seg}"`);
      }
    }

    if (stack.length !== 1) {
      throw new Error(`Thiếu dấu đóng ngoặc trong công thức "${seg}"`);
    }
    return stack[0];
  }

  function parseSpecies(rawTerm) {
    const cleanOrig = rawTerm.trim();
    const norm = normalizeUnicodeScripts(stripStateAndArrows(cleanOrig));

    // Strip any existing leading stoichiometric coefficient (integer or fraction like 3/2)
    let stripped = norm.replace(/^\d+(?:[.,/]\d+)?\s*/, "");
    let displayFormula = cleanOrig.replace(/^\d+(?:[.,/]\d+)?\s*/, "");

    if (!stripped) {
      throw new Error(`Không đọc được chất hóa học từ "${rawTerm}"`);
    }

    const { formulaPart, charge, isElectron } = parseChargeFromSpecies(stripped);
    const totalAtoms = new Map();

    if (!isElectron) {
      // Split hydrate dots: CuSO4.5H2O or FeSO4.(NH4)2SO4.6H2O
      const parts = formulaPart.split(/[.·]/);
      for (const part of parts) {
        if (!part) continue;
        const m = part.match(/^(\d+)(.+)$/);
        const mult = m ? parseInt(m[1], 10) : 1;
        const subFormula = m ? m[2] : part;
        const subMap = parseAtomCountsSegment(subFormula);
        for (const [el, cnt] of subMap.entries()) {
          totalAtoms.set(el, (totalAtoms.get(el) || 0) + cnt * mult);
        }
      }
      if (totalAtoms.size === 0) {
        throw new Error(`Công thức "${rawTerm}" không chứa nguyên tố hợp lệ`);
      }
    }

    return {
      raw: cleanOrig,
      displayFormula,
      atoms: totalAtoms,
      charge
    };
  }

  /**
   * Split one side of an equation on chemical '+' separators while NOT splitting
   * on ion charges like "Fe2+ + MnO4-" or "Fe^3+ + Cl-".
   */
  function splitSideTerms(sideStr) {
    const s = sideStr.trim();
    const terms = [];
    let cur = "";
    let i = 0;

    while (i < s.length) {
      const ch = s[i];
      if (ch === "+") {
        // Is this '+' a term separator or part of an ion charge?
        const prev = i > 0 ? s[i - 1] : "";
        const next = i + 1 < s.length ? s[i + 1] : "";
        // If preceded by space, it's definitely a separator
        if (prev === " " || prev === "\t") {
          if (cur.trim()) terms.push(cur.trim());
          cur = "";
          i++;
          continue;
        }
        // If preceded by '^' (like Fe^+3), it's part of charge
        if (prev === "^") {
          cur += ch;
          i++;
          continue;
        }
        // If followed by space or end-of-string (like "Fe3+ + ..." or "... + H+"), it's an ion charge!
        if (next === "" || next === " " || next === "\t" || next === "+") {
          cur += ch;
          i++;
          continue;
        }
        // Otherwise infix '+' with no spaces: e.g. "2Al+6HCl" -> separator!
        if (cur.trim()) terms.push(cur.trim());
        cur = "";
        i++;
        continue;
      }
      cur += ch;
      i++;
    }

    if (cur.trim()) terms.push(cur.trim());
    return terms;
  }

  // ============================================================================
  // EXACT RREF NULL-SPACE SOLVER
  // ============================================================================

  function solveNullSpace(matrix, numCols) {
    const numRows = matrix.length;
    const M = matrix.map((row) => row.map((v) => frac(v, 1n)));

    const pivotCols = [];
    let r = 0;

    for (let c = 0; c < numCols && r < numRows; c++) {
      // Find non-zero pivot in column c
      let pivotRow = -1;
      for (let i = r; i < numRows; i++) {
        if (M[i][c].n !== 0n) {
          pivotRow = i;
          break;
        }
      }
      if (pivotRow === -1) continue;

      // Swap
      if (pivotRow !== r) {
        const tmp = M[r];
        M[r] = M[pivotRow];
        M[pivotRow] = tmp;
      }

      // Normalize pivot row
      const pivVal = M[r][c];
      for (let j = c; j < numCols; j++) {
        M[r][j] = fDiv(M[r][j], pivVal);
      }

      // Eliminate other rows
      for (let i = 0; i < numRows; i++) {
        if (i !== r && M[i][c].n !== 0n) {
          const factor = M[i][c];
          for (let j = c; j < numCols; j++) {
            M[i][j] = fSub(M[i][j], fMul(factor, M[r][j]));
          }
        }
      }

      pivotCols.push(c);
      r++;
    }

    const pivotSet = new Set(pivotCols);
    const freeCols = [];
    for (let c = 0; c < numCols; c++) {
      if (!pivotSet.has(c)) freeCols.push(c);
    }

    if (freeCols.length === 0) {
      return { ok: false, reason: "NO_SOLUTION" };
    }

    // Build basis vectors for null space
    const basis = freeCols.map((fCol) => {
      const vec = Array.from({ length: numCols }, () => frac(0n, 1n));
      vec[fCol] = frac(1n, 1n);
      for (let i = 0; i < pivotCols.length; i++) {
        const pCol = pivotCols[i];
        vec[pCol] = frac(-M[i][fCol].n, M[i][fCol].d);
      }
      return vec;
    });

    // Helper: convert rational vector to smallest positive integer vector
    const toPositiveInts = (vec) => {
      let commonDen = 1n;
      for (const v of vec) {
        commonDen = lcmBig(commonDen, v.d);
      }
      const ints = vec.map((v) => v.n * (commonDen / v.d));
      if (ints.every((x) => x > 0n)) {
        let g = ints[0];
        for (let i = 1; i < ints.length; i++) g = gcdBig(g, ints[i]);
        return ints.map((x) => x / g);
      }
      if (ints.every((x) => x < 0n)) {
        const pos = ints.map((x) => -x);
        let g = pos[0];
        for (let i = 1; i < pos.length; i++) g = gcdBig(g, pos[i]);
        return pos.map((x) => x / g);
      }
      return null;
    };

    if (basis.length === 1) {
      const sol = toPositiveInts(basis[0]);
      if (sol) return { ok: true, coeffs: sol, unique: true };
      return { ok: false, reason: "NON_POSITIVE" };
    }

    // Multiple free variables (e.g., independent simultaneous reactions):
    // Try simple positive integer combinations of basis vectors
    const sumVec = Array.from({ length: numCols }, () => frac(0n, 1n));
    for (const b of basis) {
      for (let c = 0; c < numCols; c++) {
        sumVec[c] = fAdd(sumVec[c], b[c]);
      }
    }
    const solSum = toPositiveInts(sumVec);
    if (solSum) return { ok: true, coeffs: solSum, unique: false };

    if (basis.length === 2) {
      for (let a = 1; a <= 5; a++) {
        for (let b = 1; b <= 5; b++) {
          const comb = basis[0].map((v0, idx) => fAdd(fMul(frac(a, 1), v0), fMul(frac(b, 1), basis[1][idx])));
          const sol = toPositiveInts(comb);
          if (sol) return { ok: true, coeffs: sol, unique: false };
        }
      }
    }

    return { ok: false, reason: "AMBIGUOUS" };
  }

  /**
   * Main balancer function.
   * Accepts an equation string like:
   *   "Fe + O2 -> Fe3O4"
   *   "KMnO4 + HCl -> KCl + MnCl2 + Cl2 + H2O (t0)"
   *   "Fe2+ + MnO4- + H+ -> Fe3+ + Mn2+ + H2O"
   * Returns { ok, balancedText, arrow, unique, coeffs, error }
   */
  function balanceEquation(rawInput) {
    if (!rawInput || typeof rawInput !== "string") {
      return { ok: false, error: "Vui lòng nhập hoặc chọn một phương trình hóa học." };
    }

    let text = rawInput.trim();
    // Preserve optional trailing condition in parentheses like (t0) or (t°, xt)
    let trailingNote = "";
    const noteMatch = text.match(/(\s*\((?:[^()]*t[0°]|[^()]*xt|[^()]*as|[^()]*p|[^()]*đp)[^()]*\)\s*\.?)$/i);
    if (noteMatch) {
      trailingNote = noteMatch[1];
      text = text.slice(0, text.length - trailingNote.length).trim();
    }

    // Preserve trailing period
    let trailingDot = "";
    if (text.endsWith(".")) {
      trailingDot = ".";
      text = text.slice(0, -1).trim();
    }

    // Detect arrow (keep equilibrium vs unidirectional)
    const arrowRe = /(<==>|<=+>|<-+>|⇌|---+>|--+>|->|→|(?<=\s)=(?=\s))/;
    const arrowMatch = text.match(arrowRe);
    if (!arrowMatch) {
      return {
        ok: false,
        error: "Không tìm thấy mũi tên phản ứng (->, -->, →, <=>, ⇌ hoặc =)."
      };
    }

    const rawArrow = arrowMatch[0];
    const isEquil = /<|⇌/.test(rawArrow);
    const outArrow = isEquil ? "⇌" : "→";

    const leftStr = text.slice(0, arrowMatch.index).trim();
    const rightStr = text.slice(arrowMatch.index + rawArrow.length).trim();

    if (!leftStr || !rightStr) {
      return { ok: false, error: "Phương trình thiếu vế chất tham gia hoặc vế sản phẩm." };
    }

    let leftSpecies;
    let rightSpecies;
    try {
      leftSpecies = splitSideTerms(leftStr).map(parseSpecies);
      rightSpecies = splitSideTerms(rightStr).map(parseSpecies);
    } catch (err) {
      return { ok: false, error: err.message };
    }

    if (leftSpecies.length === 0 || rightSpecies.length === 0) {
      return { ok: false, error: "Không nhận diện được các chất trong phương trình." };
    }

    // Verify both sides have the same set of elements
    const leftEls = new Set();
    const rightEls = new Set();
    leftSpecies.forEach((sp) => sp.atoms.forEach((_, el) => leftEls.add(el)));
    rightSpecies.forEach((sp) => sp.atoms.forEach((_, el) => rightEls.add(el)));

    for (const el of leftEls) {
      if (!rightEls.has(el)) {
        return { ok: false, error: `Nguyên tố ${el} có ở vế trái nhưng thiếu ở vế phải.` };
      }
    }
    for (const el of rightEls) {
      if (!leftEls.has(el)) {
        return { ok: false, error: `Nguyên tố ${el} có ở vế phải nhưng thiếu ở vế trái.` };
      }
    }

    const allElements = Array.from(leftEls);
    const allSpecies = leftSpecies.concat(rightSpecies);
    const numLeft = leftSpecies.length;
    const numCols = allSpecies.length;

    // Build conservation matrix (rows = elements + optional charge row)
    const matrix = [];
    for (const el of allElements) {
      const row = [];
      for (let j = 0; j < numCols; j++) {
        const cnt = allSpecies[j].atoms.get(el) || 0;
        row.push(j < numLeft ? BigInt(cnt) : BigInt(-cnt));
      }
      matrix.push(row);
    }

    const hasCharge = allSpecies.some((sp) => sp.charge !== 0);
    if (hasCharge) {
      const chargeRow = [];
      for (let j = 0; j < numCols; j++) {
        const chg = allSpecies[j].charge;
        chargeRow.push(j < numLeft ? BigInt(chg) : BigInt(-chg));
      }
      matrix.push(chargeRow);
    }

    const solved = solveNullSpace(matrix, numCols);
    if (!solved.ok) {
      return {
        ok: false,
        error: "Không thể cân bằng phương trình này (kiểm tra lại công thức hoặc điện tích các chất)."
      };
    }

    // Format balanced equation cleanly
    const formatSide = (speciesList, startIdx) =>
      speciesList
        .map((sp, idx) => {
          const coeff = solved.coeffs[startIdx + idx];
          return (coeff === 1n ? "" : coeff.toString()) + sp.displayFormula;
        })
        .join(" + ");

    const balancedLeft = formatSide(leftSpecies, 0);
    const balancedRight = formatSide(rightSpecies, numLeft);
    const balancedText = `${balancedLeft} ${outArrow} ${balancedRight}${trailingNote}${trailingDot}`;

    return {
      ok: true,
      balancedText,
      arrow: outArrow,
      unique: solved.unique,
      coeffs: solved.coeffs.map((c) => Number(c))
    };
  }

  /**
   * Word Office.js integration:
   * Balances the selected equation (or the paragraph where the cursor is if nothing is selected),
   * replaces it in Word, and automatically runs ChemEngine subscript/superscript formatting!
   */
  async function balanceInWord(ChemEngineRef) {
    return Word.run(async (context) => {
      const sel = context.document.getSelection();
      sel.load("isEmpty, text");
      await context.sync();

      const hasSelection =
        sel.isEmpty === false &&
        typeof sel.text === "string" &&
        sel.text.replace(/[\r\n\u0007]/g, "").trim().length > 0;

      let targetRange;
      if (hasSelection) {
        targetRange = sel;
      } else {
        const paras = sel.paragraphs;
        paras.load("items/text");
        await context.sync();
        if (paras.items.length === 0) {
          return { ok: false, error: "Hãy đặt con trỏ vào dòng phương trình hoặc bôi đen phương trình cần cân bằng." };
        }
        targetRange = paras.items[0].getRange("Content");
        targetRange.load("text");
        await context.sync();
      }

      const rawText = (targetRange.text || "").trim();
      const res = balanceEquation(rawText);
      if (!res.ok) return res;

      // Replace text and reset baseline font sub/sup before formatting
      const inserted = targetRange.insertText(res.balancedText, Word.InsertLocation.replace);
      inserted.font.subscript = false;
      inserted.font.superscript = false;
      inserted.load("text");
      await context.sync();

      // Automatically format subscripts & ion superscripts using ChemEngine!
      if (ChemEngineRef && typeof ChemEngineRef.applySpansToWordRanges === "function") {
        await ChemEngineRef.applySpansToWordRanges(
          context,
          [inserted],
          ChemEngineRef.DEFAULT_OPTIONS,
          Word
        );
      }

      return res;
    });
  }

  /**
   * Insert a balanced equation string at the Word cursor and format subscripts/superscripts.
   */
  async function insertBalancedInWord(balancedText, ChemEngineRef) {
    return Word.run(async (context) => {
      const sel = context.document.getSelection();
      const inserted = sel.insertText(balancedText, Word.InsertLocation.replace);
      inserted.font.subscript = false;
      inserted.font.superscript = false;
      inserted.load("text");
      await context.sync();

      if (ChemEngineRef && typeof ChemEngineRef.applySpansToWordRanges === "function") {
        await ChemEngineRef.applySpansToWordRanges(
          context,
          [inserted],
          ChemEngineRef.DEFAULT_OPTIONS,
          Word
        );
      }
      return { ok: true };
    });
  }

  return {
    balanceEquation,
    balanceInWord,
    insertBalancedInWord
  };
});
