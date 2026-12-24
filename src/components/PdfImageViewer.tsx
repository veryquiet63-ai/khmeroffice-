import { useEffect, useRef, useState } from 'react';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  ChevronLeft,
  ChevronRight,
  Download,
  PenLine,
  Printer,
  RotateCw,
  Search,
  Trash2,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import type { PdfSignatureStamp } from '../types/office';
import { SignatureModal } from './SignatureModal';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

interface PdfImageViewerProps {
  mode: 'pdf' | 'image';
  fileName: string;
  binaryData?: ArrayBuffer;
  imageDataUrl?: string;
  onNotify: (msg: string, tone?: 'info' | 'success' | 'error') => void;
}

export function PdfImageViewer({ mode, fileName, binaryData, imageDataUrl, onNotify }: PdfImageViewerProps) {
  const [pdfDoc, setPdfDoc] = useState<pdfjsLib.PDFDocumentProxy | null>(null);
  const [pageCount, setPageCount] = useState(0);
  const [currentPage, setCurrentPage] = useState(1);
  const [zoom, setZoom] = useState(1.15);
  const [rotation, setRotation] = useState(0);
  const [searchQuery, setSearchQuery] = useState('');
  const [searchHits, setSearchHits] = useState<number[]>([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [stamps, setStamps] = useState<PdfSignatureStamp[]>([]);
  const [sigModalOpen, setSigModalOpen] = useState(false);

  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const pageWrapRef = useRef<HTMLDivElement | null>(null);
  const dragStampRef = useRef<{ id: string; startX: number; startY: number; origX: number; origY: number } | null>(null);

  // Load PDF document via pdf.js (works on BOTH Desktop AND Android/iOS mobile!)
  useEffect(() => {
    if (mode !== 'pdf' || !binaryData) return;
    let active = true;
    setLoading(true);
    setError(null);
    setStamps([]);
    setSearchHits([]);
    setSearchQuery('');

    const task = pdfjsLib.getDocument({ data: binaryData.slice(0) });
    task.promise
      .then((doc) => {
        if (!active) return;
        setPdfDoc(doc);
        setPageCount(doc.numPages);
        setCurrentPage(1);
      })
      .catch((err) => {
        if (!active) return;
        console.error('PDF load error:', err);
        setError('មិនអាចបើកឯកសារ PDF នេះបានទេ។');
      })
      .finally(() => {
        if (active) setLoading(false);
      });

    return () => {
      active = false;
      task.destroy().catch(() => {});
    };
  }, [mode, binaryData]);

  // Render active page to crisp HiDPI canvas
  useEffect(() => {
    if (mode !== 'pdf' || !pdfDoc || !canvasRef.current) return;
    let renderTask: pdfjsLib.RenderTask | null = null;
    let cancelled = false;

    pdfDoc.getPage(currentPage).then((page) => {
      if (cancelled || !canvasRef.current) return;
      const dpr = Math.min(window.devicePixelRatio || 1, 2);
      const viewport = page.getViewport({ scale: zoom, rotation });
      const canvas = canvasRef.current;
      canvas.width = Math.floor(viewport.width * dpr);
      canvas.height = Math.floor(viewport.height * dpr);
      canvas.style.width = `${Math.floor(viewport.width)}px`;
      canvas.style.height = `${Math.floor(viewport.height)}px`;

      const ctx = canvas.getContext('2d');
      if (!ctx) return;
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);

      renderTask = page.render({ canvasContext: ctx, viewport, canvas });
      renderTask.promise.catch(() => {
        // Ignore cancellation
      });
    });

    return () => {
      cancelled = true;
      renderTask?.cancel();
    };
  }, [mode, pdfDoc, currentPage, zoom, rotation]);

  // Drag signature stamp on PDF page
  useEffect(() => {
    const onMove = (e: PointerEvent) => {
      if (!dragStampRef.current || !pageWrapRef.current) return;
      const rect = pageWrapRef.current.getBoundingClientRect();
      const dx = ((e.clientX - dragStampRef.current.startX) / rect.width) * 100;
      const dy = ((e.clientY - dragStampRef.current.startY) / rect.height) * 100;
      const { id, origX, origY } = dragStampRef.current;
      setStamps((prev) =>
        prev.map((s) =>
          s.id === id
            ? { ...s, xPct: Math.max(0, Math.min(82, origX + dx)), yPct: Math.max(0, Math.min(90, origY + dy)) }
            : s
        )
      );
    };
    const onUp = () => {
      dragStampRef.current = null;
    };
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
    return () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
    };
  }, []);

  const handleSearchPdf = async () => {
    if (!pdfDoc || !searchQuery.trim()) {
      setSearchHits([]);
      return;
    }
    const q = searchQuery.trim().toLowerCase();
    const hits: number[] = [];
    for (let p = 1; p <= pdfDoc.numPages; p++) {
      const page = await pdfDoc.getPage(p);
      const tc = await page.getTextContent();
      const fullText = tc.items
        .map((item) => ('str' in item ? item.str : ''))
        .join(' ')
        .toLowerCase();
      if (fullText.includes(q)) hits.push(p);
    }
    setSearchHits(hits);
    if (hits.length > 0) {
      setCurrentPage(hits[0]);
      onNotify(`រកឃើញលើទំព័រចំនួន ${hits.length}`, 'success');
    } else {
      onNotify('រកមិនឃើញអត្ថបទនេះក្នុង PDF ទេ', 'info');
    }
  };

  const handleDownload = () => {
    if (mode === 'pdf' && binaryData) {
      const blob = new Blob([binaryData], { type: 'application/pdf' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = fileName || 'document.pdf';
      a.click();
      URL.revokeObjectURL(url);
      onNotify('បានទាញយក PDF ដើម', 'success');
    } else if (mode === 'image' && imageDataUrl) {
      const a = document.createElement('a');
      a.href = imageDataUrl;
      a.download = fileName || 'image.png';
      a.click();
    }
  };

  const addSignatureStamp = (dataUrl: string) => {
    setStamps((prev) => [
      ...prev,
      { id: `sig-${Date.now()}`, pageNum: currentPage, xPct: 58, yPct: 72, wPct: 24, dataUrl },
    ]);
    onNotify('អូសហត្ថលេខាដើម្បីដាក់ទីតាំងលើទំព័រ', 'success');
  };

  const btnCls =
    'inline-flex items-center justify-center gap-1 h-8 px-2 rounded-md text-xs text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0 cursor-pointer';

  const pageStamps = stamps.filter((s) => s.pageNum === currentPage);

  return (
    <div className="flex-1 flex flex-col overflow-hidden bg-[#2A2D34]">
      {/* Toolbar */}
      <div className="no-print bg-white dark:bg-[#1A1E25] border-b border-slate-200 dark:border-slate-800 px-3 py-1.5 flex items-center gap-1.5 overflow-x-auto shrink-0">
        {mode === 'pdf' && (
          <>
            <button
              onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
              disabled={currentPage <= 1}
              className={`${btnCls} disabled:opacity-35`}
            >
              <ChevronLeft className="w-4 h-4" />
            </button>
            <div className="flex items-center gap-1 text-xs font-mono tabular-nums text-slate-700 dark:text-slate-200 shrink-0">
              <input
                type="number"
                min={1}
                max={Math.max(1, pageCount)}
                value={currentPage}
                onChange={(e) => {
                  const v = Number(e.target.value);
                  if (v >= 1 && v <= pageCount) setCurrentPage(v);
                }}
                className="w-11 h-7 text-center rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318]"
              />
              <span className="text-slate-400">/ {pageCount}</span>
            </div>
            <button
              onClick={() => setCurrentPage((p) => Math.min(pageCount, p + 1))}
              disabled={currentPage >= pageCount}
              className={`${btnCls} disabled:opacity-35`}
            >
              <ChevronRight className="w-4 h-4" />
            </button>
            <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
            <div className="hidden sm:flex items-center gap-1 shrink-0">
              <input
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') handleSearchPdf();
                }}
                placeholder="ស្វែងរកក្នុង PDF..."
                className="w-36 h-7 px-2 text-xs rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] outline-none"
              />
              <button onClick={handleSearchPdf} className={btnCls} title="ស្វែងរក">
                <Search className="w-3.5 h-3.5" />
              </button>
              {searchHits.length > 0 && (
                <div className="flex items-center gap-1 text-[11px] font-mono text-[#185ABD]">
                  {searchHits.slice(0, 4).map((p) => (
                    <button
                      key={p}
                      onClick={() => setCurrentPage(p)}
                      className={`px-1.5 py-0.5 rounded cursor-pointer ${
                        p === currentPage ? 'bg-[#185ABD] text-white' : 'bg-blue-50 dark:bg-blue-950'
                      }`}
                    >
                      p.{p}
                    </button>
                  ))}
                </div>
              )}
            </div>
          </>
        )}

        <div className="flex items-center gap-1 ml-auto shrink-0">
          <button onClick={() => setZoom((z) => Math.max(0.4, +(z - 0.15).toFixed(2)))} className={btnCls} title="បង្រួម">
            <ZoomOut className="w-3.5 h-3.5" />
          </button>
          <span className="text-xs font-mono tabular-nums w-11 text-center text-slate-600 dark:text-slate-300">
            {Math.round(zoom * 100)}%
          </span>
          <button onClick={() => setZoom((z) => Math.min(2.6, +(z + 0.15).toFixed(2)))} className={btnCls} title="ពង្រីក">
            <ZoomIn className="w-3.5 h-3.5" />
          </button>
          <button onClick={() => setRotation((r) => (r + 90) % 360)} className={btnCls} title="បង្វិល 90°">
            <RotateCw className="w-3.5 h-3.5" />
          </button>
          {mode === 'pdf' && (
            <button
              onClick={() => setSigModalOpen(true)}
              className={`${btnCls} text-[#185ABD] dark:text-[#60A5FA] font-medium`}
            >
              <PenLine className="w-3.5 h-3.5" />
              <span className="hidden sm:inline">ហត្ថលេខា</span>
            </button>
          )}
          <button onClick={() => window.print()} className={btnCls} title="បោះពុម្ព">
            <Printer className="w-3.5 h-3.5" />
          </button>
          <button
            onClick={handleDownload}
            className="h-8 px-3 rounded-md bg-slate-900 dark:bg-slate-100 text-white dark:text-slate-900 text-xs font-medium inline-flex items-center gap-1.5 cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">ទាញយក</span>
          </button>
        </div>
      </div>

      {/* Content Stage */}
      <div className="flex-1 overflow-auto flex items-start justify-center p-4 sm:p-6 print-only-root">
        {mode === 'pdf' ? (
          loading ? (
            <div className="text-sm text-slate-300 py-16">កំពុងអានឯកសារ PDF...</div>
          ) : error ? (
            <div className="text-sm text-red-300 py-16">{error}</div>
          ) : (
            <div ref={pageWrapRef} className="relative bg-white shadow-2xl inline-block">
              <canvas ref={canvasRef} className="block max-w-none" />
              {pageStamps.map((stamp) => (
                <div
                  key={stamp.id}
                  onPointerDown={(e) => {
                    e.stopPropagation();
                    dragStampRef.current = {
                      id: stamp.id,
                      startX: e.clientX,
                      startY: e.clientY,
                      origX: stamp.xPct,
                      origY: stamp.yPct,
                    };
                  }}
                  className="group absolute cursor-move border border-dashed border-transparent hover:border-[#185ABD] p-0.5"
                  style={{
                    left: `${stamp.xPct}%`,
                    top: `${stamp.yPct}%`,
                    width: `${stamp.wPct}%`,
                  }}
                >
                  <img src={stamp.dataUrl} alt="ហត្ថលេខា" className="w-full h-auto pointer-events-none select-none" />
                  <button
                    onClick={(e) => {
                      e.stopPropagation();
                      setStamps((prev) => prev.filter((s) => s.id !== stamp.id));
                    }}
                    className="no-print opacity-0 group-hover:opacity-100 absolute -top-2.5 -right-2.5 w-5 h-5 rounded-full bg-red-600 text-white flex items-center justify-center cursor-pointer transition-opacity"
                    title="លុបហត្ថលេខា"
                  >
                    <Trash2 className="w-3 h-3" />
                  </button>
                </div>
              ))}
            </div>
          )
        ) : (
          imageDataUrl && (
            <img
              src={imageDataUrl}
              alt={fileName}
              className="max-w-full rounded-md shadow-2xl transition-transform"
              style={{
                transform: `scale(${zoom}) rotate(${rotation}deg)`,
                transformOrigin: 'center center',
              }}
            />
          )
        )}
      </div>

      <SignatureModal
        open={sigModalOpen}
        onClose={() => setSigModalOpen(false)}
        onConfirm={addSignatureStamp}
        title="បោះហត្ថលេខាលើទំព័រ PDF"
      />
    </div>
  );
}
