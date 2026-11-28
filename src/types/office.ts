export type PresetId = 'light' | 'medium' | 'strong';

export interface CompressionPreset {
  id: PresetId;
  label: string;
  badge?: string;
  description: string;
  maxWidth: number;
  quality: number;
  maxSizeMB: number;
  convertPngToJpeg: boolean;
}

export const COMPRESSION_PRESETS: Record<PresetId, CompressionPreset> = {
  light: {
    id: 'light',
    label: 'Light Compression',
    description: 'Best quality, slight size reduction',
    maxWidth: 2000,
    quality: 0.85,
    maxSizeMB: 1.2,
    convertPngToJpeg: false,
  },
  medium: {
    id: 'medium',
    label: 'Medium Compression',
    badge: 'Recommended',
    description: 'Balanced quality and file size',
    maxWidth: 1300,
    quality: 0.70,
    maxSizeMB: 0.35,
    convertPngToJpeg: false,
  },
  strong: {
    id: 'strong',
    label: 'Strong Compression',
    description: 'Smallest size, best for email & WhatsApp',
    maxWidth: 900,
    quality: 0.50,
    maxSizeMB: 0.12,
    convertPngToJpeg: true,
  },
};

export type OfficeDocKind = 'pptx' | 'docx';

export type WorkerStage =
  | 'unpacking'
  | 'compressing'
  | 'repackaging'
  | 'done'
  | 'error';

export interface OfficeWorkerRequest {
  id: string;
  file: File;
  preset: CompressionPreset;
}

export interface OfficeWorkerProgress {
  type: 'progress';
  id: string;
  stage: Exclude<WorkerStage, 'done' | 'error'>;
  percent: number;
  message: string;
  currentImage?: number;
  totalImages?: number;
}

export interface OfficeWorkerSuccess {
  type: 'result';
  id: string;
  blob: Blob;
  originalSize: number;
  compressedSize: number;
  imagesProcessed: number;
  imagesCompressed: number;
  imagesConvertedToJpeg: number;
  keptOriginal: boolean;
  note?: string;
}

export interface OfficeWorkerError {
  type: 'error';
  id: string;
  error: string;
}

export type OfficeWorkerResponse =
  | OfficeWorkerProgress
  | OfficeWorkerSuccess
  | OfficeWorkerError;

export type QueueItemStatus =
  | 'queued'
  | 'processing'
  | 'completed'
  | 'error';

export interface OfficeQueueItem {
  id: string;
  file: File;
  fileName: string;
  docKind: OfficeDocKind;
  originalSize: number;
  presetId: PresetId;
  convertPngToJpeg: boolean;
  status: QueueItemStatus;
  stage?: WorkerStage;
  progress: number;
  stageMessage: string;
  compressedBlob?: Blob;
  compressedSize?: number;
  imagesProcessed?: number;
  imagesCompressed?: number;
  imagesConvertedToJpeg?: number;
  keptOriginal?: boolean;
  note?: string;
  error?: string;
}
