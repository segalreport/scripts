// A made-up sample export for people who want to see the scanner work
// before they have records. Agencies are fictional; the flagged reasons are
// phrasings quoted in EFF's published reporting, mixed into ordinary ones.

const ORDINARY = [
  "stolen vehicle", "Burglary 25-001234", "agg assault suspect veh", "Retail theft - Walmart", "missing person",
  "felony warrant", "narcotics investigation", "hit and run with injury", "robbery suspect vehicle",
  "theft of property over $2500", "ATL red sedan", "Amber alert", "shots fired", "catalytic converter theft",
  "Property Crime (theft)", "Violent Crime (assault)", "fraud - stolen card", "runaway juvenile", "death investigation",
];
const NOTABLE = [
  "ICE", "ICE detainer", "HSI assist", "UAC SVI", "assist ICE with locate", "Immigration (civil/administrative)", "border patrol",
  "no kings", "PROTEST CASE", "protest veh.", "DxE Protest Suspect Vehicle", "Portland Riots",
  "gypsy scam", "roma crew burglaries", "romanian crew",
  "because", "BECAUSE I SAID SO", "just because", "becasue", "TBD", "idk", "idk lol", "blah", "LOL", "LMAO", "Haha",
  "asdfg", "lkjhg", "investigatafy", "weird", "driving around being weird", "idiot.",
  "employment background inv", "residency verification", "RV", "music", "noise complaint",
  "custody dispute", "civil matter", "had an abortion, search for female", "daytime search for best result",
  "interdiction check", "my car", "DOB 01/02/1990 J Doe",
];
const AGENCIES = [
  "Example City PD", "Example County Sheriff", "Sample Township PD", "Demo State Patrol", "Placeholder Federal Task Force",
  "Fictional Heights PD", "Model County SO", "Specimen City PD", "Testville PD", "Mock Border Unit",
];

function csvField(v) {
  const s = String(v);
  return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
}

/** Returns a File of about `rows` made-up searches. */
export function makeSample(rows = 150000) {
  let seed = 42;
  const rand = () => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff);
  const pick = (a) => a[Math.floor(rand() * a.length)];
  const header = ["ID", "Name", "Org Name", "Total Networks Searched", "Time Frame", "License Plate", "Reason", "Case #", "Filters", "Search Time", "Search Type", "Text Prompt", "Moderation"];
  const parts = [header.join(",") + "\r\n"];
  let buf = [];
  for (let i = 0; i < rows; i++) {
    const notable = rand() < 0.012;
    const month = 1 + (i % 12);
    const day = 1 + (i % 28);
    const date = `2025-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
    const row = [
      100000 + i,
      `Officer ${1 + Math.floor(rand() * 400)}`,
      pick(AGENCIES),
      1 + Math.floor(rand() * 6000),
      `${date} 00:00\n${date} 23:59`,
      `SMP${String(i % 9999).padStart(4, "0")}`,
      notable ? pick(NOTABLE) : pick(ORDINARY),
      rand() < 0.5 ? `25-${String(i % 99999).padStart(5, "0")}` : "",
      "",
      `${date} ${String(i % 24).padStart(2, "0")}:${String(i % 60).padStart(2, "0")}:00`,
      "Plate",
      "",
      "",
    ];
    buf.push(row.map(csvField).join(","));
    if (buf.length === 5000) {
      parts.push(buf.join("\r\n") + "\r\n");
      buf = [];
    }
  }
  if (buf.length) parts.push(buf.join("\r\n") + "\r\n");
  return new File(parts, "SAMPLE made-up flock audit.csv", { type: "text/csv" });
}
