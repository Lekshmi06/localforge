export type PresetId = 'high' | 'balanced' | 'maximum' | 'ultra';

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
  high: {
    id: 'high',
    label: 'High Quality',
    description: 'Max 2200px · 85% quality · Keep PNG',
    maxWidth: 2200,
    quality: 0.85,
    maxSizeMB: 1.5,
    convertPngToJpeg: false,
  },
  balanced: {
    id: 'balanced',
    label: 'Balanced',
    badge: 'Recommended',
    description: 'Max 1400px · 72% quality · Keep PNG',
    maxWidth: 1400,
    quality: 0.72,
    maxSizeMB: 0.5,
    convertPngToJpeg: false,
  },
  maximum: {
    id: 'maximum',
    label: 'Maximum Compression',
    description: 'Max 1000px · 55% quality · PNG → JPG',
    maxWidth: 1000,
    quality: 0.55,
    maxSizeMB: 0.12,
    convertPngToJpeg: true,
  },
  ultra: {
    id: 'ultra',
    label: 'Email / Web Ready',
    badge: 'Ultra',
    description: 'Max 850px · 45% quality · Target ~10MB',
    maxWidth: 850,
    quality: 0.45,
    maxSizeMB: 0.1,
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
