import html2canvas from 'html2canvas';
import { jsPDF } from 'jspdf';
import JSZip from 'jszip';
import {
  AlertCircle,
  Archive,
  CheckCircle2,
  Download,
  FileImage,
  FileText,
  Loader2,
  Play,
  Trash2,
  UploadCloud,
  X,
} from 'lucide-react';
import mammoth from 'mammoth';
import * as pdfjsLib from 'pdfjs-dist';
import {
  useCallback,
  useMemo,
  useRef,
  useState,
  type DragEvent,
} from 'react';
import { downloadBlob, formatBytes } from '../utils/format';

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(
  'pdfjs-dist/build/pdf.worker.min.mjs',
  import.meta.url,
).toString();

type ConversionMode = 'docx-to-pdf' | 'images-to-pdf' | 'pdf-to-images';
type PageImageFormat = 'png' | 'jpg';

interface ConvertedPageOutput {
  id: string;
  fileName: string;
  blob: Blob;
  previewUrl: string;
}

interface ConvertedDocOutput {
  id: string;
  sourceName: string;
  outputName: string;
  blob: Blob;
}

const ACCEPTED_TYPES =
  '.docx,.pdf,.png,.jpg,.jpeg,.webp,application/vnd.openxmlformats-officedocument.wordprocessingml.document,application/pdf,image/png,image/jpeg,image/webp';

function detectFileCategory(file: File): ConversionMode | null {
  const name = file.name.toLowerCase();
  if (name.endsWith('.docx')) return 'docx-to-pdf';
  if (name.endsWith('.pdf')) return 'pdf-to-images';
  if (/\.(png|jpe?g|webp)$/i.test(name)) return 'images-to-pdf';
  return null;
}

function loadImageElement(file: File): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      URL.revokeObjectURL(url);
      resolve(img);
    };
    img.onerror = () => {
      URL.revokeObjectURL(url);
      reject(new Error(`Could not load image "${file.name}".`));
    };
    img.src = url;
  });
}

async function convertDocxToPdfBlob(file: File): Promise<Blob> {
  const arrayBuffer = await file.arrayBuffer();
  const { value: html } = await mammoth.convertToHtml({ arrayBuffer });

  // Render inside an isolated iframe so Tailwind v4 styles do not interfere with html2canvas
  const iframe = document.createElement('iframe');
  iframe.style.position = 'fixed';
  iframe.style.left = '-10000px';
  iframe.style.top = '0';
  iframe.style.width = '794px';
  iframe.style.height = '1123px';
  iframe.style.border = '0';
  document.body.appendChild(iframe);

  try {
    const doc = iframe.contentDocument;
    if (!doc) throw new Error('Could not initialize document renderer.');

    doc.open();
    doc.write(`<!doctype html>
<html>
<head>
<meta charset="utf-8" />
<style>
  * { box-sizing: border-box; }
  body {
    margin: 0;
    padding: 48px 56px;
    background: #ffffff;
    color: #111827;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif;
    font-size: 14px;
    line-height: 1.6;
    width: 794px;
  }
  h1, h2, h3, h4 { color: #111827; margin: 1.1em 0 0.45em; line-height: 1.3; }
  h1 { font-size: 24px; }
  h2 { font-size: 19px; }
  h3 { font-size: 16px; }
  p { margin: 0 0 0.75em; }
  ul, ol { margin: 0 0 0.85em; padding-left: 1.5em; }
  img { max-width: 100%; height: auto; display: block; margin: 12px 0; }
  table { width: 100%; border-collapse: collapse; margin: 12px 0; font-size: 13px; }
  th, td { border: 1px solid #d1d5db; padding: 6px 8px; text-align: left; }
  th { background: #f3f4f6; font-weight: 600; }
</style>
</head>
<body>${html || '<p>(Empty document)</p>'}</body>
</html>`);
    doc.close();

    // Wait for embedded images in the iframe to decode
    const imgs = Array.from(doc.images);
    await Promise.all(
      imgs.map((img) =>
        img.complete
          ? Promise.resolve()
          : new Promise<void>((res) => {
              img.onload = () => res();
              img.onerror = () => res();
            }),
      ),
    );

    const fullHeight = Math.max(doc.body.scrollHeight, 1123);
    iframe.style.height = `${fullHeight}px`;

    const canvas = await html2canvas(doc.body, {
      scale: 2,
      backgroundColor: '#ffffff',
      useCORS: true,
      windowWidth: 794,
      windowHeight: fullHeight,
    });

    const pdf = new jsPDF({
      orientation: 'portrait',
      unit: 'mm',
      format: 'a4',
    });

    const pageWidthMm = pdf.internal.pageSize.getWidth();
    const pageHeightMm = pdf.internal.pageSize.getHeight();
    const imgWidthMm = pageWidthMm;
    const totalImgHeightMm = (canvas.height * imgWidthMm) / canvas.width;

    const imgData = canvas.toDataURL('image/jpeg', 0.92);
    let heightLeft = totalImgHeightMm;
    let positionMm = 0;

    pdf.addImage(imgData, 'JPEG', 0, positionMm, imgWidthMm, totalImgHeightMm);
    heightLeft -= pageHeightMm;

    while (heightLeft > 1) {
      positionMm -= pageHeightMm;
      pdf.addPage();
      pdf.addImage(
        imgData,
        'JPEG',
        0,
        positionMm,
        imgWidthMm,
        totalImgHeightMm,
      );
      heightLeft -= pageHeightMm;
    }

    return pdf.output('blob');
  } finally {
    document.body.removeChild(iframe);
  }
}

async function convertImagesToPdfBlob(files: File[]): Promise<Blob> {
  const firstImg = await loadImageElement(files[0]);
  const firstLandscape = firstImg.width > firstImg.height;
  const pdf = new jsPDF({
    orientation: firstLandscape ? 'landscape' : 'portrait',
    unit: 'mm',
    format: 'a4',
  });

  for (let i = 0; i < files.length; i++) {
    const file = files[i];
    const img = i === 0 ? firstImg : await loadImageElement(file);
    const isLandscape = img.width > img.height;

    if (i > 0) {
      pdf.addPage('a4', isLandscape ? 'landscape' : 'portrait');
    }

    const pageW = pdf.internal.pageSize.getWidth();
    const pageH = pdf.internal.pageSize.getHeight();
    const margin = 10;
    const maxW = pageW - margin * 2;
    const maxH = pageH - margin * 2;

    const ratio = Math.min(maxW / img.width, maxH / img.height);
    const drawW = img.width * ratio;
    const drawH = img.height * ratio;
    const x = (pageW - drawW) / 2;
    const y = (pageH - drawH) / 2;

    // Normalize any image (including WebP/PNG transparency) via canvas for universal jsPDF compatibility
    const canvas = document.createElement('canvas');
    canvas.width = img.width;
    canvas.height = img.height;
    const ctx = canvas.getContext('2d');
    if (!ctx) throw new Error('Could not initialize image canvas.');
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.drawImage(img, 0, 0);

    const dataUrl = canvas.toDataURL('image/jpeg', 0.92);
    pdf.addImage(dataUrl, 'JPEG', x, y, drawW, drawH);
  }

  return pdf.output('blob');
}

async function convertPdfToImages(
  file: File,
  format: PageImageFormat,
  onPageProgress: (current: number, total: number) => void,
): Promise<ConvertedPageOutput[]> {
  const buffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: buffer }).promise;
  const totalPages = pdf.numPages;
  const baseName = file.name.replace(/\.pdf$/i, '');
  const mime = format === 'png' ? 'image/png' : 'image/jpeg';
  const ext = format === 'png' ? 'png' : 'jpg';
  const results: ConvertedPageOutput[] = [];

  for (let pageNum = 1; pageNum <= totalPages; pageNum++) {
    onPageProgress(pageNum, totalPages);
    const page = await pdf.getPage(pageNum);
    const viewport = page.getViewport({ scale: 2 });

    const canvas = document.createElement('canvas');
    canvas.width = Math.floor(viewport.width);
    canvas.height = Math.floor(viewport.height);
    const ctx = canvas.getContext('2d');
    if (!ctx) throw new Error('Could not initialize PDF page canvas.');

    if (format === 'jpg') {
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
    }

    await page.render({ canvasContext: ctx, viewport, canvas }).promise;

    const blob = await new Promise<Blob>((resolve, reject) => {
      canvas.toBlob(
        (b) => (b ? resolve(b) : reject(new Error('Failed to export page image.'))),
        mime,
        format === 'jpg' ? 0.9 : undefined,
      );
    });

    results.push({
      id: `${pageNum}-${crypto.randomUUID()}`,
      fileName: `${baseName}-page-${pageNum}.${ext}`,
      blob,
      previewUrl: URL.createObjectURL(blob),
    });
  }

  return results;
}

export function ConvertFormatTool() {
  const [selectedFiles, setSelectedFiles] = useState<File[]>([]);
  const [mode, setMode] = useState<ConversionMode | null>(null);
  const [pdfImageFormat, setPdfImageFormat] = useState<PageImageFormat>('png');
  const [isDragging, setIsDragging] = useState(false);
  const [isConverting, setIsConverting] = useState(false);
  const [progressText, setProgressText] = useState('');
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [docOutputs, setDocOutputs] = useState<ConvertedDocOutput[]>([]);
  const [pageOutputs, setPageOutputs] = useState<ConvertedPageOutput[]>([]);
  const [isZipping, setIsZipping] = useState(false);

  const fileInputRef = useRef<HTMLInputElement>(null);

  const cleanupPreviews = useCallback((pages: ConvertedPageOutput[]) => {
    for (const p of pages) {
      URL.revokeObjectURL(p.previewUrl);
    }
  }, []);

  const handleReset = useCallback(() => {
    if (isConverting) return;
    cleanupPreviews(pageOutputs);
    setSelectedFiles([]);
    setMode(null);
    setDocOutputs([]);
    setPageOutputs([]);
    setErrorMessage(null);
    setProgressText('');
  }, [isConverting, pageOutputs, cleanupPreviews]);

  const handleFiles = useCallback(
    (fileList: FileList | File[]) => {
      const incoming = Array.from(fileList);
      if (incoming.length === 0) return;

      const categorized = incoming
        .map((file) => ({ file, category: detectFileCategory(file) }))
        .filter(
          (entry): entry is { file: File; category: ConversionMode } =>
            entry.category !== null,
        );

      if (categorized.length === 0) {
        setErrorMessage(
          'Unsupported file type. Please select Word (.docx), PDF (.pdf), or image (.png, .jpg, .webp) files.',
        );
        return;
      }

      const nextMode = categorized[0].category;
      const matchingFiles = categorized
        .filter((entry) => entry.category === nextMode)
        .map((entry) => entry.file);

      if (matchingFiles.length < incoming.length) {
        setErrorMessage(
          'Some files were skipped because you can only convert one file type at a time.',
        );
      } else {
        setErrorMessage(null);
      }

      cleanupPreviews(pageOutputs);
      setDocOutputs([]);
      setPageOutputs([]);

      if (nextMode === 'pdf-to-images') {
        // One PDF at a time for clean per-page output
        setMode(nextMode);
        setSelectedFiles([matchingFiles[0]]);
      } else if (mode === nextMode) {
        setSelectedFiles((prev) => [...prev, ...matchingFiles]);
      } else {
        setMode(nextMode);
        setSelectedFiles(matchingFiles);
      }
    },
    [mode, pageOutputs, cleanupPreviews],
  );

  const handleDrop = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    if (e.dataTransfer.files?.length) {
      handleFiles(e.dataTransfer.files);
    }
  };

  const handleConvert = async () => {
    if (!mode || selectedFiles.length === 0 || isConverting) return;

    setIsConverting(true);
    setErrorMessage(null);
    cleanupPreviews(pageOutputs);
    setDocOutputs([]);
    setPageOutputs([]);

    try {
      if (mode === 'docx-to-pdf') {
        const outputs: ConvertedDocOutput[] = [];
        for (let i = 0; i < selectedFiles.length; i++) {
          const file = selectedFiles[i];
          setProgressText(
            `Converting ${file.name} (${i + 1}/${selectedFiles.length})...`,
          );
          const blob = await convertDocxToPdfBlob(file);
          outputs.push({
            id: crypto.randomUUID(),
            sourceName: file.name,
            outputName: file.name.replace(/\.docx$/i, '.pdf'),
            blob,
          });
        }
        setDocOutputs(outputs);
      } else if (mode === 'images-to-pdf') {
        setProgressText(
          `Combining ${selectedFiles.length} ${
            selectedFiles.length === 1 ? 'image' : 'images'
          } into PDF...`,
        );
        const blob = await convertImagesToPdfBlob(selectedFiles);
        const outputName =
          selectedFiles.length === 1
            ? selectedFiles[0].name.replace(/\.(png|jpe?g|webp)$/i, '.pdf')
            : 'combined-images.pdf';
        setDocOutputs([
          {
            id: crypto.randomUUID(),
            sourceName:
              selectedFiles.length === 1
                ? selectedFiles[0].name
                : `${selectedFiles.length} images`,
            outputName,
            blob,
          },
        ]);
      } else if (mode === 'pdf-to-images') {
        const pdfFile = selectedFiles[0];
        const pages = await convertPdfToImages(
          pdfFile,
          pdfImageFormat,
          (current, total) => {
            setProgressText(`Rendering page ${current} of ${total}...`);
          },
        );
        setPageOutputs(pages);
      }
    } catch (err) {
      setErrorMessage(
        err instanceof Error
          ? err.message
          : 'Conversion failed. Please check that the file is not corrupted or password-protected.',
      );
    } finally {
      setIsConverting(false);
      setProgressText('');
    }
  };

  const handleDownloadAllPagesZip = async () => {
    if (pageOutputs.length === 0 || isZipping) return;
    setIsZipping(true);
    try {
      const zip = new JSZip();
      for (const page of pageOutputs) {
        zip.file(page.fileName, page.blob);
      }
      const zipBlob = await zip.generateAsync({
        type: 'blob',
        compression: 'DEFLATE',
        compressionOptions: { level: 6 },
      });
      const base =
        selectedFiles[0]?.name.replace(/\.pdf$/i, '') ?? 'converted-pages';
      downloadBlob(zipBlob, `${base}-pages.zip`);
    } finally {
      setIsZipping(false);
    }
  };

  const modeSummary = useMemo(() => {
    if (mode === 'docx-to-pdf') return 'Word (.docx) → PDF';
    if (mode === 'images-to-pdf') return 'Images → Combined PDF';
    if (mode === 'pdf-to-images') return 'PDF → Page Images';
    return null;
  }, [mode]);

  return (
    <div className="mx-auto w-full max-w-4xl space-y-6">
      {/* Page heading */}
      <div className="space-y-1.5">
        <div className="flex flex-wrap items-center gap-2.5">
          <h1 className="text-2xl font-semibold tracking-tight text-white sm:text-3xl">
            Convert Format
          </h1>
          <div className="flex flex-wrap items-center gap-1.5">
            <span className="rounded-md border border-[#6366F1]/35 bg-[#6366F1]/15 px-2 py-0.5 text-xs font-semibold text-indigo-300">
              DOCX → PDF
            </span>
            <span className="rounded-md border border-[#6366F1]/35 bg-[#6366F1]/15 px-2 py-0.5 text-xs font-semibold text-indigo-300">
              Images → PDF
            </span>
            <span className="rounded-md border border-[#6366F1]/35 bg-[#6366F1]/15 px-2 py-0.5 text-xs font-semibold text-indigo-300">
              PDF → Images
            </span>
          </div>
        </div>
        <p className="text-sm text-slate-400">
          Convert Word documents to PDF, combine images into a PDF, or turn PDF
          pages into PNG or JPG images — 100% locally in your browser.
        </p>
      </div>

      {/* 1. Upload-First Dropzone at the very top */}
      <div
        role="button"
        tabIndex={0}
        onClick={() => fileInputRef.current?.click()}
        onKeyDown={(e) => {
          if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            fileInputRef.current?.click();
          }
        }}
        onDrop={handleDrop}
        onDragOver={(e) => {
          e.preventDefault();
          e.stopPropagation();
          if (!isDragging) setIsDragging(true);
        }}
        onDragLeave={(e) => {
          e.preventDefault();
          e.stopPropagation();
          if (e.currentTarget.contains(e.relatedTarget as Node)) return;
          setIsDragging(false);
        }}
        className={`group relative flex cursor-pointer flex-col items-center justify-center rounded-2xl border-2 border-dashed px-5 py-8 text-center transition focus:outline-none focus-visible:ring-2 focus-visible:ring-[#6366F1] sm:py-10 ${
          isDragging
            ? 'border-[#6366F1] bg-[#6366F1]/10'
            : 'border-[#1E293B] bg-[#131A2A] hover:border-[#6366F1]/60 hover:bg-[#131A2A]/90'
        }`}
      >
        <input
          ref={fileInputRef}
          type="file"
          accept={ACCEPTED_TYPES}
          multiple
          className="hidden"
          onChange={(e) => {
            if (e.target.files?.length) {
              handleFiles(e.target.files);
              e.target.value = '';
            }
          }}
        />

        <div className="mb-3 flex h-11 w-11 items-center justify-center rounded-xl border border-[#1E293B] bg-[#0B0F19] text-[#6366F1] transition group-hover:scale-105">
          <UploadCloud className="h-5 w-5" />
        </div>

        <p className="text-base font-medium text-white">
          Select Files or drop .docx, .pdf, or images here
        </p>
        <p className="mt-1 text-xs text-slate-400">
          Word (.docx), PDF (.pdf), PNG, JPG, or WebP · Stays 100% on your
          device
        </p>
      </div>

      {/* Error / Warning Notice */}
      {errorMessage && (
        <div
          role="alert"
          className="flex items-start justify-between gap-3 rounded-xl border border-amber-500/30 bg-amber-950/30 p-4 text-sm text-amber-200"
        >
          <div className="flex items-start gap-3">
            <AlertCircle className="mt-0.5 h-4 w-4 shrink-0 text-amber-400" />
            <p>{errorMessage}</p>
          </div>
          <button
            type="button"
            onClick={() => setErrorMessage(null)}
            className="rounded-md p-1 text-amber-300/80 hover:bg-amber-900/40 hover:text-amber-100"
            aria-label="Dismiss notice"
          >
            <X className="h-4 w-4" />
          </button>
        </div>
      )}

      {/* Subtle Empty-State How-It-Works Strip */}
      {selectedFiles.length === 0 && (
        <p className="text-center text-xs text-slate-500">
          1. Select Word, PDF, or images &bull; 2. Convert in browser &bull; 3.
          Download locally
        </p>
      )}

      {/* 2. Progressive Disclosure: Selected Files & Conversion Options */}
      {selectedFiles.length > 0 && mode && (
        <section className="space-y-4 rounded-2xl border border-[#1E293B] bg-[#131A2A]/80 p-4 sm:p-5">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2.5">
              <span className="rounded-md border border-[#6366F1]/40 bg-[#6366F1]/15 px-2.5 py-1 text-xs font-semibold text-indigo-300">
                {modeSummary}
              </span>
              <span className="text-xs text-slate-400">
                {selectedFiles.length}{' '}
                {selectedFiles.length === 1 ? 'file' : 'files'} selected
              </span>
            </div>

            <button
              type="button"
              onClick={handleReset}
              disabled={isConverting}
              className="inline-flex items-center gap-1.5 rounded-lg border border-[#1E293B] bg-[#0B0F19] px-3 py-1.5 text-xs font-medium text-slate-300 transition hover:border-slate-600 hover:text-white disabled:opacity-50"
            >
              <Trash2 className="h-3.5 w-3.5" />
              Clear
            </button>
          </div>

          {/* Selected files list */}
          <ul className="space-y-2">
            {selectedFiles.map((file, idx) => (
              <li
                key={`${file.name}-${idx}`}
                className="flex items-center justify-between gap-3 rounded-xl border border-[#1E293B] bg-[#0B0F19] px-3.5 py-2.5"
              >
                <div className="flex min-w-0 items-center gap-2.5">
                  {mode === 'images-to-pdf' ? (
                    <FileImage className="h-4 w-4 shrink-0 text-[#6366F1]" />
                  ) : (
                    <FileText className="h-4 w-4 shrink-0 text-[#6366F1]" />
                  )}
                  <span className="truncate text-sm text-slate-200">
                    {file.name}
                  </span>
                  <span className="shrink-0 text-xs text-slate-500">
                    {formatBytes(file.size)}
                  </span>
                </div>
                {!isConverting && selectedFiles.length > 1 && (
                  <button
                    type="button"
                    onClick={() =>
                      setSelectedFiles((prev) =>
                        prev.filter((_, i) => i !== idx),
                      )
                    }
                    className="rounded-md p-1 text-slate-400 hover:bg-[#131A2A] hover:text-white"
                    aria-label={`Remove ${file.name}`}
                  >
                    <X className="h-3.5 w-3.5" />
                  </button>
                )}
              </li>
            ))}
          </ul>

          {/* PDF -> Images format choice */}
          {mode === 'pdf-to-images' && (
            <div className="space-y-2">
              <span className="block text-xs font-semibold uppercase tracking-wider text-slate-400">
                Output Image Format
              </span>
              <div className="grid grid-cols-2 gap-3 sm:max-w-sm">
                <button
                  type="button"
                  disabled={isConverting}
                  onClick={() => setPdfImageFormat('png')}
                  className={`rounded-xl border p-3 text-left transition ${
                    pdfImageFormat === 'png'
                      ? 'border-[#6366F1] bg-[#6366F1]/15 text-white'
                      : 'border-[#1E293B] bg-[#0B0F19] text-slate-300 hover:border-slate-600'
                  }`}
                >
                  <div className="text-sm font-semibold">PNG</div>
                  <div className="text-xs text-slate-400">
                    Sharpest text &amp; graphics
                  </div>
                </button>
                <button
                  type="button"
                  disabled={isConverting}
                  onClick={() => setPdfImageFormat('jpg')}
                  className={`rounded-xl border p-3 text-left transition ${
                    pdfImageFormat === 'jpg'
                      ? 'border-[#6366F1] bg-[#6366F1]/15 text-white'
                      : 'border-[#1E293B] bg-[#0B0F19] text-slate-300 hover:border-slate-600'
                  }`}
                >
                  <div className="text-sm font-semibold">JPG</div>
                  <div className="text-xs text-slate-400">
                    Smaller file size
                  </div>
                </button>
              </div>
            </div>
          )}

          {/* Primary Convert Action */}
          <div className="flex flex-wrap items-center justify-between gap-3 pt-1">
            <span className="text-xs text-slate-400">{progressText}</span>
            <button
              type="button"
              onClick={handleConvert}
              disabled={isConverting}
              className="inline-flex w-full items-center justify-center gap-2 rounded-xl bg-[#6366F1] px-5 py-2.5 text-sm font-semibold text-white shadow-sm shadow-[#6366F1]/25 transition hover:bg-[#5558E8] disabled:opacity-60 sm:w-auto"
            >
              {isConverting ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  Converting...
                </>
              ) : (
                <>
                  <Play className="h-4 w-4 fill-current" />
                  {mode === 'docx-to-pdf'
                    ? 'Convert to PDF'
                    : mode === 'images-to-pdf'
                      ? 'Create PDF'
                      : 'Convert to Images'}
                </>
              )}
            </button>
          </div>
        </section>
      )}

      {/* 3. Converted Document Outputs (DOCX -> PDF or Images -> PDF) */}
      {docOutputs.length > 0 && (
        <section className="space-y-3" aria-label="Converted files">
          <ul className="space-y-3">
            {docOutputs.map((out) => (
              <li
                key={out.id}
                className="flex flex-col gap-3 rounded-xl border border-[#1E293B] bg-[#131A2A] p-4 sm:flex-row sm:items-center sm:justify-between"
              >
                <div className="flex min-w-0 items-center gap-3">
                  <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg border border-[#1E293B] bg-[#0B0F19]">
                    <CheckCircle2 className="h-4 w-4 text-emerald-400" />
                  </div>
                  <div className="min-w-0">
                    <p className="truncate text-sm font-medium text-white">
                      {out.outputName}
                    </p>
                    <p className="text-xs text-slate-400">
                      Ready · {formatBytes(out.blob.size)}
                    </p>
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => downloadBlob(out.blob, out.outputName)}
                  className="inline-flex items-center justify-center gap-1.5 rounded-lg bg-[#6366F1] px-3.5 py-2 text-xs font-semibold text-white transition hover:bg-[#5558E8]"
                >
                  <Download className="h-3.5 w-3.5" />
                  Download PDF
                </button>
              </li>
            ))}
          </ul>
        </section>
      )}

      {/* 4. Converted PDF Page Outputs */}
      {pageOutputs.length > 0 && (
        <section className="space-y-3" aria-label="Converted pages">
          <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-[#1E293B] bg-[#131A2A] px-4 py-3">
            <span className="text-sm font-medium text-slate-200">
              {pageOutputs.length}{' '}
              {pageOutputs.length === 1 ? 'page' : 'pages'} converted
            </span>
            {pageOutputs.length >= 2 && (
              <button
                type="button"
                onClick={handleDownloadAllPagesZip}
                disabled={isZipping}
                className="inline-flex items-center gap-1.5 rounded-lg bg-[#6366F1] px-3.5 py-1.5 text-xs font-semibold text-white transition hover:bg-[#5558E8] disabled:opacity-60"
              >
                {isZipping ? (
                  <Loader2 className="h-3.5 w-3.5 animate-spin" />
                ) : (
                  <Archive className="h-3.5 w-3.5" />
                )}
                Download All as ZIP
              </button>
            )}
          </div>

          <div className="grid gap-3 sm:grid-cols-2 lg:grid-cols-3">
            {pageOutputs.map((page) => (
              <div
                key={page.id}
                className="flex flex-col justify-between overflow-hidden rounded-xl border border-[#1E293B] bg-[#131A2A]"
              >
                <div className="aspect-[3/4] w-full overflow-hidden bg-[#0B0F19] p-2">
                  <img
                    src={page.previewUrl}
                    alt={page.fileName}
                    className="h-full w-full object-contain"
                  />
                </div>
                <div className="flex items-center justify-between gap-2 border-t border-[#1E293B] px-3 py-2.5">
                  <div className="min-w-0">
                    <p className="truncate text-xs font-medium text-white">
                      {page.fileName}
                    </p>
                    <p className="text-[11px] text-slate-400">
                      {formatBytes(page.blob.size)}
                    </p>
                  </div>
                  <button
                    type="button"
                    onClick={() => downloadBlob(page.blob, page.fileName)}
                    className="inline-flex shrink-0 items-center gap-1 rounded-lg bg-[#6366F1] px-2.5 py-1.5 text-xs font-semibold text-white transition hover:bg-[#5558E8]"
                  >
                    <Download className="h-3 w-3" />
                    Save
                  </button>
                </div>
              </div>
            ))}
          </div>
        </section>
      )}
    </div>
  );
}
