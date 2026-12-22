// Site settings. The share backend is discovered at run time: the page asks
// `${shareApi}/status`, and if nothing answers (a static mirror, a local
// copy, the preview) the "Send to FinePrint" panel explains that sharing is
// off here. Everything else works without a backend.
export const CONFIG = {
  orgName: "FinePrint",
  orgUrl: "https://fineprint.report",
  shareApi: "/api/share",
  sourceUrl: "https://github.com/segalreport/scripts",
  issuesUrl: "https://github.com/segalreport/scripts/issues/new",
  appName: "FinePrint Flock audit log scanner (web)",
};
