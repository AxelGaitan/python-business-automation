/* A static-site replacement for the local HTTP API. */
let worker, sequence = 0;
const pending = new Map();
function resetWorker(message) {
  if (worker) worker.terminate();
  worker = null;
  for (const job of pending.values()) {
    clearTimeout(job.timer);
    job.reject(new Error(message));
  }
  pending.clear();
}
function browserApi(action, payload = {}) {
  return new Promise((resolve, reject) => {
    if (!worker) {
      worker = new Worker('./worker.js');
      worker.onmessage = ({data}) => {
        const job = pending.get(data.id);
        if (!job) return;
        clearTimeout(job.timer);
        pending.delete(data.id);
        if (data.error) job.reject(new Error(data.error));
        else job.resolve(data.result);
      };
      worker.onerror = () => resetWorker('Browser engine failed. Reload and try again.');
    }
    const id = ++sequence;
    const timer = setTimeout(() => resetWorker('Engine timed out. Try again with smaller workbooks.'), 180000);
    pending.set(id, {resolve, reject, timer});
    worker.postMessage({id, action, payload});
  });
}
