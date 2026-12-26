declare module 'pdfjs-dist/legacy/build/pdf.min.mjs' { export * from 'pdfjs-dist'; }
declare module 'virtual:pdf-files' { const files: Record<string, string>; export default files; }
