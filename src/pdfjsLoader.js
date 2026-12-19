// Loads pdf.js only when a PDF is actually dropped, so it never slows the normal Excel flow.
// Uses the "legacy" build, which also works on older browsers.
let cached = null;

export async function loadPdfjs() {
  if (!cached) {
    cached = (async () => {
      const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
      const worker = await import('pdfjs-dist/legacy/build/pdf.worker.min.mjs?url');
      pdfjs.GlobalWorkerOptions.workerSrc = worker.default;
      return pdfjs;
    })();
  }
  return cached;
}