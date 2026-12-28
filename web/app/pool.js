// A pool of scan workers that plugs into the Coordinator as its runner.
// One worker per spare CPU core (up to 6): a folder of 40 exports is read
// several files at a time. Falls back to scanning on the page's own thread
// in the rare browser that can't run module workers.

import { inlineRunner } from "../engine/coordinator.js";

function moduleWorkersSupported() {
  let supported = false;
  const probe = { get type() { supported = true; return "module"; } };
  const url = URL.createObjectURL(new Blob([""], { type: "text/javascript" }));
  try {
    new Worker(url, probe).terminate();
  } catch {
    /* the getter has already run if the browser reads the option */
  } finally {
    URL.revokeObjectURL(url);
  }
  return supported;
}

export function createRunner() {
  if (typeof Worker === "undefined" || !moduleWorkersSupported()) return inlineRunner({ capacity: 1 });
  const size = Math.max(1, Math.min(6, (navigator.hardwareConcurrency || 4) - 1));
  const url = new URL("../scan-worker.js", import.meta.url);
  const idle = [];
  const all = [];
  let seq = 0;

  function getWorker() {
    if (idle.length) return idle.pop();
    const w = new Worker(url, { type: "module" });
    all.push(w);
    return w;
  }

  return {
    capacity: size,
    run(job, events) {
      const w = getWorker();
      const id = ++seq;
      return new Promise((resolve, reject) => {
        w.onmessage = ({ data }) => {
          if (data.id !== id) return;
          switch (data.type) {
            case "progress": events.progress(data); break;
            case "flags": events.flags(data.key, data.rows); break;
            case "recent": events.recent(data.items); break;
            case "done":
              idle.push(w);
              resolve({ sources: data.sources, extracted: data.extracted, sheetNames: data.sheetNames });
              break;
            case "error":
              idle.push(w);
              reject(new Error(data.message));
              break;
          }
        };
        w.onerror = (e) => {
          e.preventDefault?.();
          reject(new Error(e.message || "The scan worker stopped unexpectedly (the browser may have run out of memory)."));
        };
        const { blob, entry, name, format, enabled } = job;
        w.postMessage({ type: "run", id, job: { id: job.id, blob, entry, name, format, enabled } });
      });
    },
    cancel() {
      for (const w of all) w.terminate();
      all.length = 0;
      idle.length = 0;
    },
  };
}
