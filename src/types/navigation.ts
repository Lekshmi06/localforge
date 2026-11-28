import {
  FileArchive,
  FilePlus2,
  ImageDown,
  QrCode,
  RefreshCw,
} from 'lucide-react';
import type { ComponentType } from 'react';

export type ToolId =
  | 'compress-office'
  | 'merge-pdf'
  | 'compress-image'
  | 'convert-format'
  | 'qr-code';

export interface NavItem {
  id: ToolId;
  label: string;
  icon: ComponentType<{ className?: string }>;
  comingSoon?: boolean;
}

export interface NavGroup {
  title: string;
  items: NavItem[];
}

export const NAV_GROUPS: NavGroup[] = [
  {
    title: 'Documents',
    items: [
      { id: 'compress-office', label: 'Compress PPTX / DOCX', icon: FileArchive },
      {
        id: 'merge-pdf',
        label: 'Merge PDF',
        icon: FilePlus2,
        comingSoon: true,
      },
    ],
  },
  {
    title: 'Image & Media',
    items: [
      {
        id: 'compress-image',
        label: 'Compress Image',
        icon: ImageDown,
        comingSoon: true,
      },
      {
        id: 'convert-format',
        label: 'Convert Format',
        icon: RefreshCw,
      },
    ],
  },
  {
    title: 'Generators',
    items: [
      { id: 'qr-code', label: 'QR Code', icon: QrCode, comingSoon: true },
    ],
  },
];
