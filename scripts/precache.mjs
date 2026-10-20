// Writes precache.json into the build: every file the app needs to start and work offline,
// so the installed web app (on an iPhone home screen, say) works with no connection from the
// first day, not only for the screens already visited. Big engines that are rarely used
// (Python, DuckDB) are left out of the list and cached the first time they are used.

const MAX_BYTES = 8 * 1024 * 1024;
const SKIP = /^pyodide\/|\.map$|^precache\.json$/;

export function precachePlugin() {
  return {
    name: 'meebi-precache',
    apply: 'build',
    generateBundle(_opts, bundle) {
      const files = [];
      for (const [name, item] of Object.entries(bundle)) {
        const size = item.type === 'chunk' ? item.code.length : typeof item.source === 'string' ? item.source.length : item.source.byteLength;
        if (SKIP.test(name) || size > MAX_BYTES) continue;
        files.push('./' + name);
      }
      files.push('./manifest.webmanifest', './icon.svg', './icon-192.png', './icon-512.png');
      // the version changes whenever any file does, so an update replaces the old cache
      let h = 0;
      for (const f of files.sort()) for (let i = 0; i < f.length; i++) h = (Math.imul(31, h) + f.charCodeAt(i)) | 0;
      this.emitFile({ type: 'asset', fileName: 'precache.json', source: JSON.stringify({ version: (h >>> 0).toString(36), files }) });
    },
  };
}
