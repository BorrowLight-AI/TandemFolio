declare module 'virtual:pdfium-wasm-gzip' {
  const base64: string
  export default base64
}

declare module 'pdfjs-dist/legacy/build/pdf.worker.min.mjs' {
  export const WorkerMessageHandler: unknown
}
