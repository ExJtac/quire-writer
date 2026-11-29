import {
  ChevronDown, Check, Download, FilePlus2, FileText, FolderOpen, ListTree,
  Minus, PanelLeft, Plus, Printer, createIcons,
} from 'lucide';

export function drawIcons(): void {
  createIcons({
    icons: {
      ChevronDown, Check, Download, FilePlus2, FileText, FolderOpen, ListTree,
      Minus, PanelLeft, Plus, Printer,
    },
    attrs: { 'aria-hidden': 'true', 'stroke-width': 1.65 },
  });
}
