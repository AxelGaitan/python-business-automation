/* All workbook payloads stay in this worker's virtual filesystem. */
const CDN = 'https://cdn.jsdelivr.net/pyodide/v0.27.7/full/';
let runtime;
async function initialize() {
  importScripts(CDN + 'pyodide.js');
  const py = await loadPyodide({indexURL: CDN});
  await py.loadPackage('micropip');
  await py.runPythonAsync("import micropip\nawait micropip.install(['openpyxl==3.1.5', 'et-xmlfile==2.0.0'])");
  for (const name of ['excel_consolidator.py','studio_core.py']) {
    const response = await fetch(new URL(name, self.location.href));
    if (!response.ok) throw new Error('Could not load ' + name);
    py.FS.writeFile('/home/pyodide/' + name, await response.text());
  }
  py.runPython("import sys\nsys.path.insert(0, '/home/pyodide')\nimport json\nfrom studio_core import handle, LIMIT");
  return py;
}
let queue = Promise.resolve();
self.onmessage = ({data: {id, action, payload}}) => {
  queue = queue.then(async () => {
    try {
      if (!['demo','inspect','merge','edit'].includes(action)) throw new Error('Unknown operation.');
      const encoded = JSON.stringify(payload);
      if (new TextEncoder().encode(encoded).length > 24 * 1024 * 1024) throw new Error('Combined request exceeds 24 MB.');
      runtime ??= initialize();
      const py = await runtime;
      py.globals.set('request_action', action);
      py.globals.set('request_json', encoded);
      try {
        const response = py.runPython("json.dumps(handle(request_action, json.loads(request_json)), default=str)");
        self.postMessage({id, result: JSON.parse(response)});
      } finally {
        py.globals.delete('request_action');
        py.globals.delete('request_json');
      }
    } catch (error) {
      self.postMessage({id, error: String(error.message || error)});
    }
  });
};
