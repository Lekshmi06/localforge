import { ArrowLeft, Clock } from 'lucide-react';
import type { ToolId } from './Sidebar';

const TOOL_DETAILS: Record<
  Exclude<ToolId, 'compress-office'>,
  { title: string; description: string }
> = {
  'merge-pdf': {
    title: 'Merge PDF',
    description:
      'Combine multiple PDF documents into a single file locally in your browser without uploading anything.',
  },
  'compress-image': {
    title: 'Compress Image',
    description:
      'Reduce PNG, JPEG, and WebP file sizes offline with visual quality presets.',
  },
  'convert-format': {
    title: 'Convert Format',
    description:
      'Convert images between PNG, JPEG, and WebP instantly on your device.',
  },
  'qr-code': {
    title: 'QR Code Generator',
    description:
      'Generate crisp SVG and PNG QR codes for URLs, Wi-Fi, and text with zero tracking.',
  },
};

interface ComingSoonToolProps {
  toolId: Exclude<ToolId, 'compress-office'>;
  onReturnToWorkspace: () => void;
}

export function ComingSoonTool({
  toolId,
  onReturnToWorkspace,
}: ComingSoonToolProps) {
  const details = TOOL_DETAILS[toolId];

  return (
    <div className="mx-auto flex w-full max-w-2xl flex-col items-center justify-center rounded-2xl border border-[#1E293B] bg-[#131A2A] px-6 py-14 text-center">
      <div className="mb-4 flex h-12 w-12 items-center justify-center rounded-xl border border-[#1E293B] bg-[#0B0F19] text-[#6366F1]">
        <Clock className="h-5 w-5" />
      </div>
      <span className="mb-2 rounded-full border border-[#1E293B] bg-[#0B0F19] px-2.5 py-0.5 text-xs font-medium text-slate-400">
        Coming Soon
      </span>
      <h1 className="text-xl font-semibold text-white">{details.title}</h1>
      <p className="mt-2 max-w-md text-sm text-slate-400">
        {details.description}
      </p>
      <button
        type="button"
        onClick={onReturnToWorkspace}
        className="mt-6 inline-flex items-center gap-2 rounded-lg bg-[#6366F1] px-4 py-2 text-sm font-medium text-white transition hover:bg-[#5558E8]"
      >
        <ArrowLeft className="h-4 w-4" />
        Back to Compress PPTX / DOCX
      </button>
    </div>
  );
}
