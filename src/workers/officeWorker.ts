import JSZip from 'jszip';
import imageCompression from 'browser-image-compression';
import type {
  CompressionPreset,
  OfficeWorkerRequest,
  OfficeWorkerResponse,
} from '../types/office';

const PPTX_MIME =
  'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const DOCX_MIME =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

const COMPRESSIBLE_MEDIA_RE = /^(?:ppt|word)\/media\/.+\.(jpe?g|png)$/i;

function getDocumentFormat(fileName: string): {
  ext: '.pptx' | '.docx';
  mime: string;
  mediaFolder: string;
} {
  if (/\.docx$/i.test(fileName)) {
    return { ext: '.docx', mime: DOCX_MIME, mediaFolder: 'word/media/' };
  }
  return { ext: '.pptx', mime: PPTX_MIME, mediaFolder: 'ppt/media/' };
}

function getMimeType(path: string): 'image/jpeg' | 'image/png' {
  return /\.png$/i.test(path) ? 'image/png' : 'image/jpeg';
}

function getFileName(path: string): string {
  const idx = path.lastIndexOf('/');
  return idx >= 0 ? path.slice(idx + 1) : path;
}

function getUniqueJpgPath(
  originalPngPath: string,
  zip: JSZip,
  claimedPaths: Set<string>,
): string {
  const base = originalPngPath.replace(/\.png$/i, '');
  let candidate = `${base}.jpg`;
  let counter = 1;
  while (zip.files[candidate] || claimedPaths.has(candidate)) {
    candidate = `${base}_${counter}.jpg`;
    counter++;
  }
  claimedPaths.add(candidate);
  return candidate;
}

async function convertPngBytesToJpeg(
  originalBuffer: ArrayBuffer,
  fileName: string,
  preset: CompressionPreset,
): Promise<ArrayBuffer> {
  const pngBlob = new Blob([originalBuffer], { type: 'image/png' });
  const bitmap = await createImageBitmap(pngBlob);

  try {
    const maxDim = Math.max(bitmap.width, bitmap.height);
    const scale = maxDim > preset.maxWidth ? preset.maxWidth / maxDim : 1;
    const targetW = Math.max(1, Math.round(bitmap.width * scale));
    const targetH = Math.max(1, Math.round(bitmap.height * scale));

    const canvas = new OffscreenCanvas(targetW, targetH);
    const ctx = canvas.getContext('2d');
    if (!ctx) {
      throw new Error('Could not initialize 2D OffscreenCanvas context.');
    }

    // Fill white background first so transparent PNGs do not turn black in JPEG
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, targetW, targetH);
    ctx.drawImage(bitmap, 0, 0, targetW, targetH);

    const jpegBlob = await canvas.convertToBlob({
      type: 'image/jpeg',
      quality: preset.quality,
    });

    const maxBytes = preset.maxSizeMB * 1024 * 1024;
    if (jpegBlob.size <= maxBytes) {
      return await jpegBlob.arrayBuffer();
    }

    // Enforce maxSizeMB target when initial JPEG pass is still larger
    const jpgName = fileName.replace(/\.png$/i, '.jpg');
    const jpegFile = new File([jpegBlob], jpgName, { type: 'image/jpeg' });
    const furtherCompressed = await imageCompression(jpegFile, {
      maxSizeMB: preset.maxSizeMB,
      maxWidthOrHeight: preset.maxWidth,
      initialQuality: preset.quality,
      useWebWorker: false,
      fileType: 'image/jpeg',
      preserveExif: false,
    });

    return await furtherCompressed.arrayBuffer();
  } finally {
    bitmap.close();
  }
}

function resolveRelsTarget(relsPath: string, target: string): string {
  const decodedTarget = decodeURIComponent(target).replace(/\\/g, '/');
  if (decodedTarget.startsWith('/')) {
    return decodedTarget.slice(1);
  }

  // rels files live in "<parentDir>/_rels/<file>.rels"; targets are relative to "<parentDir>/"
  const relsMarkerIdx = relsPath.lastIndexOf('/_rels/');
  const baseDir =
    relsMarkerIdx >= 0 ? relsPath.slice(0, relsMarkerIdx) : '';

  const parts = baseDir ? baseDir.split('/') : [];
  for (const segment of decodedTarget.split('/')) {
    if (!segment || segment === '.') continue;
    if (segment === '..') {
      parts.pop();
    } else {
      parts.push(segment);
    }
  }
  return parts.join('/');
}

function updateRelsXml(
  xml: string,
  relsPath: string,
  renamedMap: Map<string, string>,
): string {
  return xml.replace(
    /<Relationship\b([^>]*?)Target=(["'])([^"']+)\2([^>]*?)>/gi,
    (fullMatch, before: string, quote: string, target: string, after: string) => {
      if (/TargetMode\s*=\s*["']External["']/i.test(before + after)) {
        return fullMatch;
      }
      if (/^(?:https?:|mailto:|data:)/i.test(target)) {
        return fullMatch;
      }

      const resolvedOldPath = resolveRelsTarget(relsPath, target);
      const newPath = renamedMap.get(resolvedOldPath);
      if (!newPath) {
        return fullMatch;
      }

      const oldFileName = getFileName(resolvedOldPath);
      const newFileName = getFileName(newPath);
      const lastSlash = target.lastIndexOf('/');
      const targetPrefix = lastSlash >= 0 ? target.slice(0, lastSlash + 1) : '';
      const updatedTarget = target.endsWith(oldFileName)
        ? `${targetPrefix}${newFileName}`
        : `${targetPrefix}${encodeURIComponent(newFileName).replace(/%20/g, ' ')}`;

      return `<Relationship${before}Target=${quote}${updatedTarget}${quote}${after}>`;
    },
  );
}

function updateContentTypesXml(
  xml: string,
  renamedMap: Map<string, string>,
): string {
  let updated = xml;

  // Update any explicit Override PartName entries for renamed PNGs
  for (const [oldPath, newPath] of renamedMap.entries()) {
    const escapedOld = `/${oldPath}`.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const overrideRe = new RegExp(
      `<Override\\b([^>]*?)PartName=(["'])${escapedOld}\\2([^>]*?)>`,
      'gi',
    );
    updated = updated.replace(overrideRe, (_m, b: string, q: string, a: string) => {
      const combined = `${b}PartName=${q}/${newPath}${q}${a}`.replace(
        /ContentType=(["'])[^"']*\1/i,
        'ContentType="image/jpeg"',
      );
      return `<Override${combined}>`;
    });
  }

  const hasJpgDefault =
    /<Default\b[^>]*\bExtension=(["'])jpg\1/i.test(updated);
  const hasJpegDefault =
    /<Default\b[^>]*\bExtension=(["'])jpeg\1/i.test(updated);

  const defaultsToAdd: string[] = [];
  if (!hasJpgDefault) {
    defaultsToAdd.push('<Default Extension="jpg" ContentType="image/jpeg"/>');
  }
  if (!hasJpegDefault) {
    defaultsToAdd.push('<Default Extension="jpeg" ContentType="image/jpeg"/>');
  }

  if (defaultsToAdd.length > 0) {
    updated = updated.replace(
      /<\/Types>/i,
      `${defaultsToAdd.join('')}</Types>`,
    );
  }

  return updated;
}

function post(message: OfficeWorkerResponse): void {
  self.postMessage(message);
}

self.onmessage = async (event: MessageEvent<OfficeWorkerRequest>) => {
  const { id, file, preset } = event.data;
  const docFormat = getDocumentFormat(file.name);

  try {
    post({
      type: 'progress',
      id,
      stage: 'unpacking',
      percent: 5,
      message: 'Unpacking archive...',
    });

    const buffer = await file.arrayBuffer();
    const zip = await JSZip.loadAsync(buffer);

    const mediaPaths = Object.keys(zip.files).filter((path) => {
      const entry = zip.files[path];
      return !entry.dir && COMPRESSIBLE_MEDIA_RE.test(path);
    });

    if (mediaPaths.length === 0) {
      post({
        type: 'result',
        id,
        blob: file,
        originalSize: file.size,
        compressedSize: file.size,
        imagesProcessed: 0,
        imagesCompressed: 0,
        imagesConvertedToJpeg: 0,
        keptOriginal: true,
        note: `No compressible JPG/PNG images found in ${docFormat.mediaFolder} — kept original file.`,
      });
      return;
    }

    let imagesCompressed = 0;
    let imagesConvertedToJpeg = 0;
    const renamedMap = new Map<string, string>();
    const claimedPaths = new Set<string>();

    for (let i = 0; i < mediaPaths.length; i++) {
      const mediaPath = mediaPaths[i];
      const entry = zip.files[mediaPath];
      const current = i + 1;
      const total = mediaPaths.length;
      const percent = 10 + Math.round((i / total) * 68);

      post({
        type: 'progress',
        id,
        stage: 'compressing',
        percent,
        message: `Compressing media (${current}/${total} images)...`,
        currentImage: current,
        totalImages: total,
      });

      const originalBuffer = await entry.async('arraybuffer');
      const mimeType = getMimeType(mediaPath);
      const isPng = mimeType === 'image/png';

      try {
        if (isPng && preset.convertPngToJpeg) {
          const jpegBuffer = await convertPngBytesToJpeg(
            originalBuffer,
            getFileName(mediaPath),
            preset,
          );

          if (jpegBuffer.byteLength < originalBuffer.byteLength) {
            const newPath = getUniqueJpgPath(mediaPath, zip, claimedPaths);
            zip.remove(mediaPath);
            zip.file(newPath, jpegBuffer, {
              binary: true,
              date: entry.date,
            });
            renamedMap.set(mediaPath, newPath);
            imagesCompressed++;
            imagesConvertedToJpeg++;
            continue;
          }
        }

        const imageFile = new File([originalBuffer], getFileName(mediaPath), {
          type: mimeType,
        });

        const compressedFile = await imageCompression(imageFile, {
          maxSizeMB: preset.maxSizeMB,
          maxWidthOrHeight: preset.maxWidth,
          initialQuality: preset.quality,
          useWebWorker: false,
          fileType: mimeType,
          preserveExif: false,
        });

        const compressedBuffer = await compressedFile.arrayBuffer();

        if (compressedBuffer.byteLength < originalBuffer.byteLength) {
          zip.file(mediaPath, compressedBuffer, {
            binary: true,
            date: entry.date,
          });
          imagesCompressed++;
        }
      } catch {
        // Leave malformed or uncompressible images untouched so document XML stays valid
      }
    }

    // Update .rels and [Content_Types].xml if any PNGs were converted to JPG
    if (renamedMap.size > 0) {
      post({
        type: 'progress',
        id,
        stage: 'repackaging',
        percent: 80,
        message: 'Updating XML image references...',
      });

      const relsPaths = Object.keys(zip.files).filter(
        (path) => !zip.files[path].dir && /\.rels$/i.test(path),
      );

      for (const relsPath of relsPaths) {
        const relsEntry = zip.files[relsPath];
        const xml = await relsEntry.async('string');
        const updatedXml = updateRelsXml(xml, relsPath, renamedMap);
        if (updatedXml !== xml) {
          zip.file(relsPath, updatedXml, { date: relsEntry.date });
        }
      }

      const contentTypesEntry = zip.files['[Content_Types].xml'];
      if (contentTypesEntry && !contentTypesEntry.dir) {
        const ctXml = await contentTypesEntry.async('string');
        const updatedCtXml = updateContentTypesXml(ctXml, renamedMap);
        if (updatedCtXml !== ctXml) {
          zip.file('[Content_Types].xml', updatedCtXml, {
            date: contentTypesEntry.date,
          });
        }
      }
    }

    post({
      type: 'progress',
      id,
      stage: 'repackaging',
      percent: 85,
      message: `Repackaging ${docFormat.ext} archive...`,
    });

    const repackagedBlob = await zip.generateAsync(
      {
        type: 'blob',
        mimeType: docFormat.mime,
        compression: 'DEFLATE',
        compressionOptions: { level: 9 },
      },
      (metadata) => {
        const percent = 85 + Math.round((metadata.percent / 100) * 14);
        post({
          type: 'progress',
          id,
          stage: 'repackaging',
          percent: Math.min(99, percent),
          message: `Repackaging ${docFormat.ext} archive...`,
        });
      },
    );

    if (repackagedBlob.size >= file.size) {
      post({
        type: 'result',
        id,
        blob: file,
        originalSize: file.size,
        compressedSize: file.size,
        imagesProcessed: mediaPaths.length,
        imagesCompressed,
        imagesConvertedToJpeg,
        keptOriginal: true,
        note: 'Already optimized — kept original file.',
      });
      return;
    }

    post({
      type: 'result',
      id,
      blob: repackagedBlob,
      originalSize: file.size,
      compressedSize: repackagedBlob.size,
      imagesProcessed: mediaPaths.length,
      imagesCompressed,
      imagesConvertedToJpeg,
      keptOriginal: false,
    });
  } catch (err) {
    const message =
      err instanceof Error
        ? err.message
        : `Failed to process file. Please ensure it is a valid ${docFormat.ext} archive.`;
    post({
      type: 'error',
      id,
      error: message,
    });
  }
};
