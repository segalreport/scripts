// Grouping categories into families for the charts and the methodology
// list, and rendering the README's category notes (light markdown) safely.

import { ALL_LABELS, CATEGORY_DOCS } from "../engine/classify.js";

export const FAMILIES = [
  { name: "Immigration enforcement", test: (l) => l.startsWith("Immigration") },
  { name: "Protest, politics and the press", test: (l) => /^(Protest|Civil Unrest|Political|Press Freedom)/.test(l) },
  { name: "Race, religion, gender and health", test: (l) => /^(Racial\/Ethnic|Religious|Gender Identity|Reproductive)/.test(l) },
  { name: "No real reason given", test: (l) => /^(No-Purpose|Unprofessional|Personal Use)/.test(l) },
  { name: "Civil and non-criminal use", test: (l) => /^(Civil Use|Private Use|Mission Creep)/.test(l) },
  { name: "Profiling and sweeps", test: (l) => /^(Highway|Juvenile)/.test(l) },
  { name: "Sensitive details in the log", test: (l) => /^(Sensitive PII|CI \/|Vendor Moderation)/.test(l) },
  { name: "Other", test: () => true },
];

export function familyOf(label) {
  return FAMILIES.find((f) => f.test(label)).name;
}

/** [[familyName, [[label, count], ...]], ...] in family order, counts descending. */
export function groupCounts(counts, { includeZero = false } = {}) {
  const out = new Map(FAMILIES.map((f) => [f.name, []]));
  const labels = includeZero ? ALL_LABELS : Object.keys(counts);
  for (const label of labels) {
    const n = counts[label] || 0;
    if (n || includeZero) out.get(familyOf(label)).push([label, n]);
  }
  return [...out].filter(([, items]) => items.length).map(([f, items]) => [f, items.sort((a, b) => b[1] - a[1])]);
}

export function esc(s) {
  return String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);
}

/** README-style markdown (bold, italics, code, https links) -> safe HTML. */
export function md(text) {
  let s = esc(text);
  s = s.replace(/`([^`]+)`/g, "<code>$1</code>");
  s = s.replace(/\*\*([^*]+)\*\*/g, "<b>$1</b>");
  s = s.replace(/(^|[^\w*])\*([^*\s][^*]*)\*/g, "$1<i>$2</i>");
  s = s.replace(/\[([^\]]+)\]\((https:\/\/[^)\s]+)\)/g, '<a href="$2" rel="noopener">$1</a>');
  return s;
}

export function categoryDocsHtml() {
  return groupCounts({}, { includeZero: true })
    .map(
      ([fam, items]) =>
        `<h3>${esc(fam)}</h3>` +
        items
          .map(([label]) => {
            const d = CATEGORY_DOCS[label] || { matches: "", why: "" };
            return `<details><summary>${esc(label)}</summary><p class="m">Matches: ${md(d.matches)}</p><p>${md(d.why)}</p></details>`;
          })
          .join("")
    )
    .join("");
}
