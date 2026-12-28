// Classifier: the JavaScript twin of categorize() in flock_flag.py.
//
// Every pattern comes from rules.js, which tools/export_rules.py generates
// from flock_flag.py. The only logic duplicated here is categorize() itself
// and the keyboard-mashing detector's few rules; tests/test_parity.mjs runs
// both implementations over the same strings and fails on any difference.

import { RULESET, RULES_VERSION } from "./rules.js";

export { RULES_VERSION };
export const MODERATION_LABEL = RULESET.moderationLabel;
export const CATEGORY_DOCS = RULESET.docs;

class KeyboardMashDetector {
  constructor(p) {
    this.rowRuns = p.rowRuns;
    this.consonants = new RegExp(p.consonants, "g");
    this.rightHand = new RegExp(p.rightHand, "g");
    this.rightHandCons4 = new RegExp(p.rightHandCons4);
    this.heldKey = new RegExp(p.heldKey);
    this.investigata = new RegExp(p.investigata);
    this.homeCluster = new Set(p.homeCluster);
    this.minDistinct = p.minDistinctConsonants;
  }

  test(text) {
    text = text.toLowerCase();
    for (const run of this.rowRuns) if (text.includes(run)) return true;
    for (const m of text.matchAll(this.consonants)) {
      if (new Set(m[0]).size >= this.minDistinct) return true;
    }
    for (const m of text.matchAll(this.rightHand)) {
      const word = m[0];
      let home = true;
      for (const ch of word) if (!this.homeCluster.has(ch)) { home = false; break; }
      if (home || this.rightHandCons4.test(word)) return true;
    }
    if (this.heldKey.test(text)) return true;
    return this.investigata.test(text);
  }
}

const caseField = new Set(RULESET.caseFieldCategories);
const mash = new KeyboardMashDetector(RULESET.keyboardMash);

function compile(rule) {
  let test;
  if (rule.detector === "keyboardMash") test = (s) => mash.test(s);
  else {
    const re = new RegExp(rule.source, rule.flags);
    test = (s) => re.test(s);
  }
  return { label: rule.label, test, caseField: caseField.has(rule.label) };
}

const IMMIGRATION = RULESET.rules.filter((r) => r.group === "immigration").map(compile);
const IFFY = RULESET.rules.filter((r) => r.group === "iffy").map(compile);

/** Every label in the order flock_flag.py checks them (moderation last). */
export const ALL_LABELS = [...IMMIGRATION, ...IFFY].map((r) => r.label).concat(MODERATION_LABEL);
export const IMMIGRATION_LABELS = new Set(IMMIGRATION.map((r) => r.label));

// Case numbers made only of digits and punctuation can never match a
// case-number category (they all need letters or an emoji), so skip them.
const PLAIN_CASE = /^[0-9\s\-\/#.:,_()]*$/;

function union(a, b) {
  if (!b.length) return a;
  if (!a.length) return b;
  return [...new Set([...a, ...b])].sort((x, y) => x - y);
}

/**
 * A memoizing categorize() for the scan loop. With every category on it
 * gives exactly categorize()'s answers (tests/test_parity.mjs checks both),
 * but each distinct reason and case number is classified once. Real audit
 * logs repeat the same reasons thousands of times, so this is most of the
 * scan's speed.
 *
 * `enabled` (a Set of labels, or null for all) lets someone turn categories
 * off before a scan. A label that is off is never reported. For the
 * mutually exclusive immigration labels, the first label that matches AND is
 * on wins, so turning off "ICE Hold / Detainer" lets those searches fall
 * through to the plain "ICE" label.
 * The returned arrays are shared: treat them as read-only.
 */
export function createCategorizer({ maxEntries = 250000, enabled = null } = {}) {
  const on = (label) => !enabled || enabled.has(label);
  const immOn = IMMIGRATION.map((r) => on(r.label));
  const iffyOn = IFFY.map((r) => on(r.label));
  const modOn = on(MODERATION_LABEL);

  const reasonCache = new Map(); // reason -> [immigration indices[], iffy indices[]]
  const caseCache = new Map(); // case number -> same, for case-number rules only
  const labelCache = new Map(); // "imm|i,j,k" -> labels[]

  function hits(text, onlyCaseField) {
    const imm = [];
    for (let i = 0; i < IMMIGRATION.length; i++) {
      if ((!onlyCaseField || IMMIGRATION[i].caseField) && IMMIGRATION[i].test(text)) imm.push(i);
    }
    const iffy = [];
    for (let i = 0; i < IFFY.length; i++) {
      if ((!onlyCaseField || IFFY[i].caseField) && IFFY[i].test(text)) iffy.push(i);
    }
    return [imm, iffy];
  }

  function cached(cache, key, onlyCaseField) {
    let hit = cache.get(key);
    if (hit) return hit;
    hit = hits(key, onlyCaseField);
    if (cache.size >= maxEntries) cache.clear();
    cache.set(key, hit);
    return hit;
  }

  function labels(imm, iffy) {
    const key = imm + "|" + iffy.join(",");
    let out = labelCache.get(key);
    if (!out) {
      out = [];
      if (imm !== -1) out.push(IMMIGRATION[imm].label);
      for (const i of iffy) out.push(IFFY[i].label);
      labelCache.set(key, out);
    }
    return out;
  }

  return function categorizeCached(reason, moderation, caseNumber) {
    let [immIdx, iffyIdx] = cached(reasonCache, reason, false);
    if (caseNumber && !PLAIN_CASE.test(caseNumber)) {
      const [immCase, iffyCase] = cached(caseCache, caseNumber, true);
      immIdx = union(immIdx, immCase);
      iffyIdx = union(iffyIdx, iffyCase);
    }
    let imm = -1;
    for (const i of immIdx) if (immOn[i]) { imm = i; break; }
    const iffy = enabled ? iffyIdx.filter((i) => iffyOn[i]) : iffyIdx;
    const out = labels(imm, iffy);
    if (modOn && moderation && moderation.trim()) return out.concat(MODERATION_LABEL);
    return out;
  };
}

/**
 * Category labels for one row. Mirrors flock_flag.categorize():
 * immigration labels are mutually exclusive (first match wins), the rest
 * stack; case-number categories also look at the Case # field; any
 * moderation text adds the vendor-moderation label.
 */
export function categorize(reason, moderation, caseNumber) {
  const cats = [];
  for (const r of IMMIGRATION) {
    if (r.test(reason) || (caseNumber && r.caseField && r.test(caseNumber))) { cats.push(r.label); break; }
  }
  for (const r of IFFY) {
    if (r.test(reason) || (caseNumber && r.caseField && r.test(caseNumber))) cats.push(r.label);
  }
  if (moderation && moderation.trim()) cats.push(MODERATION_LABEL);
  return cats;
}
