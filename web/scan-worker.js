// Web Worker: scans one job at a time off the page's main thread, so the
// page stays responsive while gigabytes are read. The page runs several of
// these at once (see app/pool.js).

import { executeJob } from "./engine/execute.js";

self.onmessage = async ({ data }) => {
  if (data.type !== "run") return;
  const { id, job } = data;
  try {
    const res = await executeJob(job, (type, payload) => self.postMessage({ id, type, ...payload }));
    self.postMessage({ id, type: "done", ...res });
  } catch (err) {
    self.postMessage({ id, type: "error", message: err && err.message ? err.message : String(err) });
  }
};
