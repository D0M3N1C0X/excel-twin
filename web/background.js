// background(task, input) -> Promise(result): runs one of the tasks of worker.js in a worker, or here in the page when
// the browser cannot start a module worker.
let worker = null, broken = typeof Worker === "undefined", next = 0;
const waiting = new Map();

function start() {
  worker = new Worker(new URL("./worker.js", import.meta.url), { type: "module" });
  worker.onmessage = ({ data: { id, result, error } }) => {
    const w = waiting.get(id);
    waiting.delete(id);
    if (error === undefined) w?.resolve(result); else w?.reject(new Error(error));
  };
  // the script did not load, or the worker ran out of memory: what was asked is done in the page instead
  worker.onerror = (e) => {
    e.preventDefault?.();
    broken = true; worker = null;
    for (const w of waiting.values()) here(w.task, w.input).then(w.resolve, w.reject);
    waiting.clear();
  };
}

let opened = null;                               // the workbook the other tasks go back to, if the worker that held it is gone
let held = null;
async function here(task, input) {
  const { tasks } = await import("./worker.js");
  if (task === "open") held = input;
  else if (task !== "read" && held !== opened) { held = opened; await tasks.open(opened); }
  return tasks[task](input);
}

export function background(task, input) {
  if (task === "open") opened = input;
  if (!broken && !worker) { try { start(); } catch { broken = true; } }
  if (broken) return here(task, input);
  return new Promise((resolve, reject) => {
    const id = next++;
    waiting.set(id, { task, input, resolve, reject });
    worker.postMessage({ id, task, input });
  });
}
