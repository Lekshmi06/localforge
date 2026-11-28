import JSZip from 'jszip';
import {
  AlertCircle,
  Archive,
  CheckCircle2,
  Download,
  FileArchive,
  Info,
  Loader2,
  RefreshCw,
  Trash2,
  UploadCloud,
  X,
} from 'lucide-react';
import {
  useCallback,
  useEffect,
  useMemo,
  useRef,
  useState,
  type DragEvent,
} from 'react';
import {
  COMPRESSION_PRESETS,
  type OfficeDocKind,
  type OfficeQueueItem,
  type OfficeWorkerRequest,
  type OfficeWorkerResponse,
  type PresetId,
} from '../types/office';
import {
  calcSavingsPercent,
  downloadBlob,
  formatBytes,
  getCompressedFileName,
} from '../utils/format';

const PRESET_ORDER: PresetId[] = ['balanced', 'maximum', 'ultra', 'high'];

const ACCEPTED_MIME_AND_EXT =
  '.pptx,.docx,application/vnd.openxmlformats-officedocument.presentationml.presentation,application/vnd.openxmlformats-officedocument.wordprocessingml.document';

interface RejectedNotice {
  legacyOffice: string[];
  unsupported: string[];
}

export function CompressOfficeTool() {
  const [presetId, setPresetId] = useState<PresetId>('balanced');
  const [convertPngToJpeg, setConvertPngToJpeg] = useState<boolean>(
    COMPRESSION_PRESETS.balanced.convertPngToJpeg,
  );
  const [queue, setQueue] = useState<OfficeQueueItem[]>([]);
  const [isDragging, setIsDragging] = useState(false);
  const [isZippingAll, setIsZippingAll] = useState(false);
  const [rejectedNotice, setRejectedNotice] = useState<RejectedNotice | null>(
    null,
  );

  const fileInputRef = useRef<HTMLInputElement>(null);
  const workerRef = useRef<Worker | null>(null);
  const activeIdRef = useRef<string | null>(null);

  const startItemInWorker = useCallback((item: OfficeQueueItem) => {
    if (!workerRef.current) return;
    activeIdRef.current = item.id;
    setQueue((prev) =>
      prev.map((q) =>
        q.id === item.id
          ? {
              ...q,
              status: 'processing',
              stage: 'unpacking',
              progress: 3,
              stageMessage: 'Unpacking archive...',
              error: undefined,
              note: undefined,
            }
          : q,
      ),
    );
    const payload: OfficeWorkerRequest = {
      id: item.id,
      file: item.file,
      preset: {
        ...COMPRESSION_PRESETS[item.presetId],
        convertPngToJpeg: item.convertPngToJpeg,
      },
    };
    workerRef.current.postMessage(payload);
  }, []);

  useEffect(() => {
    const worker = new Worker(
      new URL('../workers/officeWorker.ts', import.meta.url),
      { type: 'module' },
    );

    worker.onmessage = (event: MessageEvent<OfficeWorkerResponse>) => {
      const msg = event.data;

      if (msg.type === 'progress') {
        setQueue((prev) =>
          prev.map((item) =>
            item.id === msg.id
              ? {
                  ...item,
                  status: 'processing',
                  stage: msg.stage,
                  progress: msg.percent,
                  stageMessage: msg.message,
                }
              : item,
          ),
        );
        return;
      }

      if (msg.type === 'result') {
        activeIdRef.current = null;
        setQueue((prev) =>
          prev.map((item) =>
            item.id === msg.id
              ? {
                  ...item,
                  status: 'completed',
                  stage: 'done',
                  progress: 100,
                  stageMessage: msg.keptOriginal
                    ? 'Already optimized'
                    : 'Compression complete',
                  compressedBlob: msg.blob,
                  compressedSize: msg.compressedSize,
                  imagesProcessed: msg.imagesProcessed,
                  imagesCompressed: msg.imagesCompressed,
                  imagesConvertedToJpeg: msg.imagesConvertedToJpeg,
                  keptOriginal: msg.keptOriginal,
                  note: msg.note,
                }
              : item,
          ),
        );
        return;
      }

      if (msg.type === 'error') {
        activeIdRef.current = null;
        setQueue((prev) =>
          prev.map((item) =>
            item.id === msg.id
              ? {
                  ...item,
                  status: 'error',
                  stage: 'error',
                  progress: 0,
                  stageMessage: 'Compression failed',
                  error: msg.error,
                }
              : item,
          ),
        );
      }
    };

    workerRef.current = worker;
    return () => {
      worker.terminate();
      workerRef.current = null;
      activeIdRef.current = null;
    };
  }, []);

  // Automatically pick up the next queued item when the worker is idle
  useEffect(() => {
    if (activeIdRef.current !== null) return;
    const isAnyProcessing = queue.some((item) => item.status === 'processing');
    if (isAnyProcessing) return;

    const nextQueued = queue.find((item) => item.status === 'queued');
    if (nextQueued) {
      startItemInWorker(nextQueued);
    }
  }, [queue, startItemInWorker]);

  const handleSelectPreset = (id: PresetId) => {
    setPresetId(id);
    setConvertPngToJpeg(COMPRESSION_PRESETS[id].convertPngToJpeg);
  };

  const handleFiles = useCallback(
    (fileList: FileList | File[]) => {
      const files = Array.from(fileList);
      if (files.length === 0) return;

      const legacyOffice: string[] = [];
      const unsupported: string[] = [];
      const validItems: OfficeQueueItem[] = [];

      for (const file of files) {
        const lowerName = file.name.toLowerCase();
        if (lowerName.endsWith('.pptx') || lowerName.endsWith('.docx')) {
          const docKind: OfficeDocKind = lowerName.endsWith('.docx')
            ? 'docx'
            : 'pptx';
          validItems.push({
            id: `${crypto.randomUUID()}`,
            file,
            fileName: file.name,
            docKind,
            originalSize: file.size,
            presetId,
            convertPngToJpeg,
            status: 'queued',
            progress: 0,
            stageMessage: 'Queued...',
          });
        } else if (lowerName.endsWith('.ppt') || lowerName.endsWith('.doc')) {
          legacyOffice.push(file.name);
        } else {
          unsupported.push(file.name);
        }
      }

      if (legacyOffice.length > 0 || unsupported.length > 0) {
        setRejectedNotice({ legacyOffice, unsupported });
      } else {
        setRejectedNotice(null);
      }

      if (validItems.length > 0) {
        setQueue((prev) => [...prev, ...validItems]);
      }
    },
    [presetId, convertPngToJpeg],
  );

  const handleDrop = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    if (e.dataTransfer.files?.length) {
      handleFiles(e.dataTransfer.files);
    }
  };

  const handleDragOver = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    if (!isDragging) setIsDragging(true);
  };

  const handleDragLeave = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.currentTarget.contains(e.relatedTarget as Node)) return;
    setIsDragging(false);
  };

  const handleRecompressAll = () => {
    if (queue.some((item) => item.status === 'processing')) return;
    setQueue((prev) =>
      prev.map((item) => ({
        ...item,
        presetId,
        convertPngToJpeg,
        status: 'queued',
        stage: undefined,
        progress: 0,
        stageMessage: 'Queued...',
        compressedBlob: undefined,
        compressedSize: undefined,
        imagesProcessed: undefined,
        imagesCompressed: undefined,
        imagesConvertedToJpeg: undefined,
        keptOriginal: undefined,
        note: undefined,
        error: undefined,
      })),
    );
  };

  const handleRemoveItem = (id: string) => {
    setQueue((prev) => prev.filter((item) => item.id !== id));
  };

  const handleClearAll = () => {
    if (queue.some((item) => item.status === 'processing')) return;
    setQueue([]);
    setRejectedNotice(null);
  };

  const completedItems = useMemo(
    () =>
      queue.filter(
        (item) => item.status === 'completed' && item.compressedBlob,
      ),
    [queue],
  );

  const hasOutdatedSettings = useMemo(
    () =>
      queue.some(
        (item) =>
          item.status === 'completed' &&
          (item.presetId !== presetId ||
            item.convertPngToJpeg !== convertPngToJpeg),
      ),
    [queue, presetId, convertPngToJpeg],
  );

  const isProcessing = queue.some((item) => item.status === 'processing');

  const totalStats = useMemo(() => {
    if (completedItems.length === 0) return null;
    const original = completedItems.reduce((acc, i) => acc + i.originalSize, 0);
    const compressed = completedItems.reduce(
      (acc, i) => acc + (i.compressedSize ?? i.originalSize),
      0,
    );
    return {
      original,
      compressed,
      percent: calcSavingsPercent(original, compressed),
    };
  }, [completedItems]);

  const handleDownloadAllZip = async () => {
    if (completedItems.length < 2 || isZippingAll) return;
    setIsZippingAll(true);
    try {
      const zip = new JSZip();
      const usedNames = new Set<string>();

      for (const item of completedItems) {
        if (!item.compressedBlob) continue;
        let name = item.keptOriginal
          ? item.fileName
          : getCompressedFileName(item.fileName);
        let counter = 2;
        while (usedNames.has(name)) {
          name = name.replace(/\.(pptx|docx)$/i, `-${counter}.$1`);
          counter++;
        }
        usedNames.add(name);
        zip.file(name, item.compressedBlob);
      }

      const zipBlob = await zip.generateAsync({
        type: 'blob',
        compression: 'DEFLATE',
        compressionOptions: { level: 9 },
      });
      downloadBlob(zipBlob, 'localforge-compressed-office-docs.zip');
    } finally {
      setIsZippingAll(false);
    }
  };

  return (
    <div className="mx-auto w-full max-w-4xl space-y-6">
      {/* Page heading */}
      <div className="space-y-1.5">
        <div className="flex flex-wrap items-center gap-2.5">
          <h1 className="text-2xl font-semibold tracking-tight text-white sm:text-3xl">
            Compress Office Docs
          </h1>
          <div className="flex items-center gap-1.5">
            <span className="rounded-md border border-[#6366F1]/35 bg-[#6366F1]/15 px-2 py-0.5 text-xs font-semibold text-indigo-300">
              .PPTX
            </span>
            <span className="rounded-md border border-[#6366F1]/35 bg-[#6366F1]/15 px-2 py-0.5 text-xs font-semibold text-indigo-300">
              .DOCX
            </span>
          </div>
        </div>
        <p className="text-sm text-slate-400">
          Optimize embedded images inside PowerPoint (.pptx) and Word (.docx)
          documents locally in your browser while preserving layouts and XML
          media relationships.
        </p>
      </div>

      {/* Compression Preset Selector */}
      <section aria-labelledby="preset-heading" className="space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <h2
            id="preset-heading"
            className="text-xs font-semibold uppercase tracking-wider text-slate-400"
          >
            Compression Preset
          </h2>
          {hasOutdatedSettings && !isProcessing && (
            <button
              type="button"
              onClick={handleRecompressAll}
              className="inline-flex items-center gap-1.5 rounded-lg border border-[#6366F1]/40 bg-[#6366F1]/15 px-3 py-1 text-xs font-medium text-indigo-200 transition hover:bg-[#6366F1]/25"
            >
              <RefreshCw className="h-3.5 w-3.5" />
              Re-compress queue with {COMPRESSION_PRESETS[presetId].label}
            </button>
          )}
        </div>

        <div className="grid gap-3 sm:grid-cols-2 lg:grid-cols-4">
          {PRESET_ORDER.map((id) => {
            const preset = COMPRESSION_PRESETS[id];
            const selected = presetId === id;
            return (
              <button
                key={id}
                type="button"
                onClick={() => handleSelectPreset(id)}
                className={`flex flex-col items-start rounded-xl border p-3.5 text-left transition focus:outline-none focus-visible:ring-2 focus-visible:ring-[#6366F1] ${
                  selected
                    ? 'border-[#6366F1] bg-[#6366F1]/12 shadow-sm shadow-[#6366F1]/15'
                    : 'border-[#1E293B] bg-[#131A2A] hover:border-slate-600'
                }`}
              >
                <div className="flex w-full items-center justify-between gap-1.5">
                  <span className="text-sm font-semibold text-white">
                    {preset.label}
                  </span>
                  {preset.badge && (
                    <span className="shrink-0 rounded-full bg-[#6366F1]/20 px-2 py-0.5 text-[10px] font-semibold text-indigo-300">
                      {preset.badge}
                    </span>
                  )}
                </div>
                <span className="mt-1 text-xs text-slate-400">
                  {preset.description}
                </span>
              </button>
            );
          })}
        </div>

        {/* PNG-to-JPEG Toggle */}
        <div className="flex items-center justify-between gap-4 rounded-xl border border-[#1E293B] bg-[#131A2A] px-4 py-3">
          <div className="space-y-0.5">
            <label
              htmlFor="png-to-jpeg-toggle"
              className="cursor-pointer text-sm font-medium text-slate-200"
            >
              Convert PNGs to JPEG for maximum size reduction (recommended for
              large docs)
            </label>
            <p className="text-xs text-slate-400">
              Flattens transparency onto white and updates internal .rels and
              [Content_Types].xml references automatically.
            </p>
          </div>
          <button
            id="png-to-jpeg-toggle"
            type="button"
            role="switch"
            aria-checked={convertPngToJpeg}
            onClick={() => setConvertPngToJpeg((prev) => !prev)}
            className={`relative inline-flex h-6 w-11 shrink-0 cursor-pointer items-center rounded-full border transition focus:outline-none focus-visible:ring-2 focus-visible:ring-[#6366F1] ${
              convertPngToJpeg
                ? 'border-[#6366F1] bg-[#6366F1]'
                : 'border-[#1E293B] bg-[#0B0F19]'
            }`}
          >
            <span
              className={`inline-block h-4 w-4 transform rounded-full bg-white transition ${
                convertPngToJpeg ? 'translate-x-6' : 'translate-x-1'
              }`}
            />
          </button>
        </div>
      </section>

      {/* Dropzone */}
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
        onDragOver={handleDragOver}
        onDragLeave={handleDragLeave}
        className={`group relative flex cursor-pointer flex-col items-center justify-center rounded-2xl border-2 border-dashed px-6 py-11 text-center transition focus:outline-none focus-visible:ring-2 focus-visible:ring-[#6366F1] ${
          isDragging
            ? 'border-[#6366F1] bg-[#6366F1]/10'
            : 'border-[#1E293B] bg-[#131A2A] hover:border-[#6366F1]/60 hover:bg-[#131A2A]/90'
        }`}
      >
        <input
          ref={fileInputRef}
          type="file"
          accept={ACCEPTED_MIME_AND_EXT}
          multiple
          className="hidden"
          onChange={(e) => {
            if (e.target.files?.length) {
              handleFiles(e.target.files);
              e.target.value = '';
            }
          }}
        />

        <div className="mb-3 flex h-12 w-12 items-center justify-center rounded-xl border border-[#1E293B] bg-[#0B0F19] text-[#6366F1] transition group-hover:scale-105">
          <UploadCloud className="h-6 w-6" />
        </div>

        <p className="text-base font-medium text-white">
          Drop your <span className="text-[#6366F1]">.pptx</span> or{' '}
          <span className="text-[#6366F1]">.docx</span> files here, or click to
          browse
        </p>
        <p className="mt-1 text-xs text-slate-400">
          Supports single or batch PowerPoint &amp; Word documents · Processed
          100% locally
        </p>
      </div>

      {/* Legacy .ppt / .doc & Unsupported File Notice */}
      {rejectedNotice && (
        <div
          role="alert"
          className="flex items-start justify-between gap-3 rounded-xl border border-amber-500/30 bg-amber-950/30 p-4 text-sm text-amber-200"
        >
          <div className="flex items-start gap-3">
            <AlertCircle
              className="mt-0.5 h-4 w-4 shrink-0 text-amber-400"
              aria-hidden="true"
            />
            <div className="space-y-1">
              {rejectedNotice.legacyOffice.length > 0 && (
                <p
                  title="Legacy binary .ppt and .doc files are not OpenXML archives and cannot be unpacked locally. Save them as .pptx or .docx first."
                >
                  <span className="font-semibold">
                    Legacy .ppt and .doc formats are not supported:
                  </span>{' '}
                  {rejectedNotice.legacyOffice.join(', ')}. Only modern{' '}
                  <code className="rounded bg-amber-900/50 px-1 py-0.5 text-xs">
                    .pptx
                  </code>{' '}
                  and{' '}
                  <code className="rounded bg-amber-900/50 px-1 py-0.5 text-xs">
                    .docx
                  </code>{' '}
                  (OpenXML) files are supported—please re-save as{' '}
                  <code className="rounded bg-amber-900/50 px-1 py-0.5 text-xs">
                    .pptx
                  </code>{' '}
                  or{' '}
                  <code className="rounded bg-amber-900/50 px-1 py-0.5 text-xs">
                    .docx
                  </code>{' '}
                  first.
                </p>
              )}
              {rejectedNotice.unsupported.length > 0 && (
                <p className="text-xs text-amber-300/90">
                  Skipped unsupported file(s):{' '}
                  {rejectedNotice.unsupported.join(', ')}.
                </p>
              )}
            </div>
          </div>
          <button
            type="button"
            onClick={() => setRejectedNotice(null)}
            className="rounded-md p-1 text-amber-300/80 hover:bg-amber-900/40 hover:text-amber-100"
            aria-label="Dismiss notice"
          >
            <X className="h-4 w-4" />
          </button>
        </div>
      )}

      {/* Batch Queue */}
      {queue.length > 0 && (
        <section className="space-y-3" aria-label="Compression queue">
          <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-[#1E293B] bg-[#131A2A] px-4 py-3">
            <div className="flex flex-wrap items-center gap-3 text-sm">
              <span className="font-medium text-slate-200">
                {queue.length} {queue.length === 1 ? 'file' : 'files'}
              </span>
              {totalStats && (
                <span className="text-xs text-slate-400">
                  {formatBytes(totalStats.original)} →{' '}
                  <span className="font-medium text-slate-200">
                    {formatBytes(totalStats.compressed)}
                  </span>
                  {totalStats.percent > 0 && (
                    <span className="ml-2 rounded-full bg-emerald-500/15 px-2 py-0.5 font-semibold text-emerald-400">
                      -{totalStats.percent}% saved
                    </span>
                  )}
                </span>
              )}
            </div>

            <div className="flex items-center gap-2">
              {completedItems.length >= 2 && (
                <button
                  type="button"
                  onClick={handleDownloadAllZip}
                  disabled={isZippingAll}
                  className="inline-flex items-center gap-1.5 rounded-lg bg-[#6366F1] px-3.5 py-1.5 text-xs font-semibold text-white shadow-sm shadow-[#6366F1]/25 transition hover:bg-[#5558E8] disabled:opacity-60"
                >
                  {isZippingAll ? (
                    <Loader2 className="h-3.5 w-3.5 animate-spin" />
                  ) : (
                    <Archive className="h-3.5 w-3.5" />
                  )}
                  Download All as ZIP
                </button>
              )}

              <button
                type="button"
                onClick={handleClearAll}
                disabled={isProcessing}
                className="inline-flex items-center gap-1.5 rounded-lg border border-[#1E293B] bg-[#0B0F19] px-3 py-1.5 text-xs font-medium text-slate-300 transition hover:border-slate-600 hover:text-white disabled:opacity-50"
              >
                <Trash2 className="h-3.5 w-3.5" />
                Clear
              </button>
            </div>
          </div>

          <ul className="space-y-3">
            {queue.map((item) => {
              const savedPercent =
                item.compressedSize !== undefined
                  ? calcSavingsPercent(item.originalSize, item.compressedSize)
                  : 0;

              return (
                <li
                  key={item.id}
                  className="rounded-xl border border-[#1E293B] bg-[#131A2A] p-4 transition"
                >
                  <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
                    <div className="flex min-w-0 items-start gap-3">
                      <div className="mt-0.5 flex h-9 w-9 shrink-0 items-center justify-center rounded-lg border border-[#1E293B] bg-[#0B0F19] text-[#6366F1]">
                        {item.status === 'processing' ? (
                          <Loader2 className="h-4 w-4 animate-spin" />
                        ) : item.status === 'completed' ? (
                          <CheckCircle2 className="h-4 w-4 text-emerald-400" />
                        ) : item.status === 'error' ? (
                          <AlertCircle className="h-4 w-4 text-rose-400" />
                        ) : (
                          <FileArchive className="h-4 w-4" />
                        )}
                      </div>

                      <div className="min-w-0 flex-1">
                        <div className="flex flex-wrap items-center gap-2">
                          <p className="truncate text-sm font-medium text-white">
                            {item.fileName}
                          </p>
                          <span className="rounded-md border border-[#6366F1]/30 bg-[#6366F1]/10 px-1.5 py-0.5 text-[10px] font-semibold uppercase text-indigo-300">
                            {item.docKind}
                          </span>
                          <span className="rounded-md border border-[#1E293B] bg-[#0B0F19] px-1.5 py-0.5 text-[10px] font-medium text-slate-400">
                            {COMPRESSION_PRESETS[item.presetId].label}
                          </span>
                          {item.convertPngToJpeg && (
                            <span className="rounded-md border border-[#1E293B] bg-[#0B0F19] px-1.5 py-0.5 text-[10px] font-medium text-indigo-300">
                              PNG→JPG
                            </span>
                          )}
                        </div>

                        {item.status === 'completed' &&
                        item.compressedSize !== undefined ? (
                          <div className="mt-1 flex flex-wrap items-center gap-2 text-xs text-slate-400">
                            <span>{formatBytes(item.originalSize)}</span>
                            <span>→</span>
                            <span className="font-semibold text-slate-200">
                              {formatBytes(item.compressedSize)}
                            </span>
                            {savedPercent > 0 ? (
                              <span className="rounded-full bg-emerald-500/15 px-2 py-0.5 font-semibold text-emerald-400">
                                -{savedPercent}% saved
                              </span>
                            ) : (
                              <span className="rounded-full bg-slate-700/50 px-2 py-0.5 font-medium text-slate-300">
                                Kept original
                              </span>
                            )}
                            {item.imagesProcessed !== undefined &&
                              item.imagesProcessed > 0 && (
                                <span className="text-slate-500">
                                  · {item.imagesCompressed ?? 0}/
                                  {item.imagesProcessed} images optimized
                                  {item.imagesConvertedToJpeg
                                    ? ` (${item.imagesConvertedToJpeg} PNG→JPG)`
                                    : ''}
                                </span>
                              )}
                          </div>
                        ) : item.status === 'error' ? (
                          <p className="mt-1 text-xs text-rose-400">
                            {item.error ?? 'Failed to compress document.'}
                          </p>
                        ) : (
                          <p className="mt-1 text-xs text-slate-400">
                            {formatBytes(item.originalSize)} ·{' '}
                            {item.stageMessage}
                          </p>
                        )}
                      </div>
                    </div>

                    <div className="flex shrink-0 items-center gap-2">
                      {item.status === 'completed' && item.compressedBlob && (
                        <button
                          type="button"
                          onClick={() =>
                            downloadBlob(
                              item.compressedBlob!,
                              item.keptOriginal
                                ? item.fileName
                                : getCompressedFileName(item.fileName),
                            )
                          }
                          className="inline-flex items-center gap-1.5 rounded-lg bg-[#6366F1] px-3 py-1.5 text-xs font-semibold text-white transition hover:bg-[#5558E8]"
                        >
                          <Download className="h-3.5 w-3.5" />
                          Download
                        </button>
                      )}

                      {item.status !== 'processing' && (
                        <button
                          type="button"
                          onClick={() => handleRemoveItem(item.id)}
                          className="inline-flex h-8 w-8 items-center justify-center rounded-lg border border-[#1E293B] bg-[#0B0F19] text-slate-400 transition hover:border-slate-600 hover:text-white"
                          aria-label={`Remove ${item.fileName}`}
                        >
                          <X className="h-3.5 w-3.5" />
                        </button>
                      )}
                    </div>
                  </div>

                  {/* Live Progress Bar */}
                  {(item.status === 'processing' ||
                    item.status === 'queued') && (
                    <div className="mt-3 space-y-1.5">
                      <div className="h-1.5 w-full overflow-hidden rounded-full bg-[#0B0F19]">
                        <div
                          className="h-full rounded-full bg-[#6366F1] transition-all duration-200"
                          style={{ width: `${Math.max(4, item.progress)}%` }}
                        />
                      </div>
                    </div>
                  )}

                  {/* Edge-case info note (already optimized or no compressible images) */}
                  {item.status === 'completed' && item.note && (
                    <div className="mt-3 flex items-center gap-2 rounded-lg border border-[#1E293B] bg-[#0B0F19] px-3 py-2 text-xs text-slate-300">
                      <Info className="h-3.5 w-3.5 shrink-0 text-[#6366F1]" />
                      <span>{item.note}</span>
                    </div>
                  )}
                </li>
              );
            })}
          </ul>
        </section>
      )}
    </div>
  );
}
