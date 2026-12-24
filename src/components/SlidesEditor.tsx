import { useEffect, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  Bold,
  ChevronLeft,
  ChevronRight,
  Copy,
  Download,
  Image as ImageIcon,
  Italic,
  Play,
  Plus,
  Printer,
  Square,
  StickyNote,
  Trash2,
  Type,
  X,
} from 'lucide-react';
import type { PresentationData, SlideElement, SlideItem } from '../types/office';
import { exportPresentationToPptx } from '../utils/pptxParser';

interface SlidesEditorProps {
  title: string;
  presentation: PresentationData;
  onChangePresentation: (p: PresentationData) => void;
  onNotify: (msg: string, tone?: 'info' | 'success' | 'error') => void;
}

const SLIDE_BG_PRESETS = [
  { bg: '#FFFFFF', label: 'ស' },
  { bg: '#F8FAFC', label: 'ប្រផេះស្រាល' },
  { bg: 'linear-gradient(135deg, #0F2C59 0%, #185ABD 100%)', label: 'ខៀវ' },
  { bg: 'linear-gradient(135deg, #7C2D12 0%, #C43E1C 100%)', label: 'ទឹកក្រូច' },
  { bg: 'linear-gradient(135deg, #064E3B 0%, #107C41 100%)', label: 'បៃតង' },
  { bg: 'linear-gradient(135deg, #1E293B 0%, #0F172A 100%)', label: 'ងងឹត' },
];

export function SlidesEditor({ title, presentation, onChangePresentation, onNotify }: SlidesEditorProps) {
  const [slideIdx, setSlideIdx] = useState(0);
  const [selectedElId, setSelectedElId] = useState<string | null>(null);
  const [showNotes, setShowNotes] = useState(false);
  const [slideshowIdx, setSlideshowIdx] = useState<number | null>(null);

  const stageRef = useRef<HTMLDivElement | null>(null);
  const imgInputRef = useRef<HTMLInputElement | null>(null);
  const dragRef = useRef<{
    id: string;
    startX: number;
    startY: number;
    origX: number;
    origY: number;
  } | null>(null);

  const safeIdx = Math.min(slideIdx, Math.max(0, presentation.slides.length - 1));
  const activeSlide: SlideItem = presentation.slides[safeIdx];
  const selectedEl = activeSlide?.elements.find((e) => e.id === selectedElId) || null;
  const aspectRatio = `${presentation.widthPx} / ${presentation.heightPx}`;

  useEffect(() => {
    if (slideshowIdx === null) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setSlideshowIdx(null);
      else if (e.key === 'ArrowRight' || e.key === ' ') {
        setSlideshowIdx((i) => (i === null ? null : Math.min(presentation.slides.length - 1, i + 1)));
      } else if (e.key === 'ArrowLeft') {
        setSlideshowIdx((i) => (i === null ? null : Math.max(0, i - 1)));
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [slideshowIdx, presentation.slides.length]);

  useEffect(() => {
    const onMove = (e: PointerEvent) => {
      if (!dragRef.current || !stageRef.current) return;
      const rect = stageRef.current.getBoundingClientRect();
      const dxPct = ((e.clientX - dragRef.current.startX) / rect.width) * 100;
      const dyPct = ((e.clientY - dragRef.current.startY) / rect.height) * 100;
      const { id, origX, origY } = dragRef.current;
      updateElement(id, {
        x: Math.max(0, Math.min(95, origX + dxPct)),
        y: Math.max(0, Math.min(95, origY + dyPct)),
      });
    };
    const onUp = () => {
      dragRef.current = null;
    };
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
    return () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
    };
  });

  const updateSlide = (updater: (s: SlideItem) => SlideItem) => {
    const nextSlides = presentation.slides.map((s, i) => (i === safeIdx ? updater(s) : s));
    onChangePresentation({ ...presentation, slides: nextSlides });
  };

  const updateElement = (elId: string, patch: Partial<SlideElement>) => {
    updateSlide((s) => ({
      ...s,
      elements: s.elements.map((el) => (el.id === elId ? { ...el, ...patch } : el)),
    }));
  };

  const addSlide = () => {
    const newSlide: SlideItem = {
      id: `s-${Date.now()}`,
      background: '#FFFFFF',
      elements: [
        {
          id: `t-${Date.now()}`,
          kind: 'text',
          x: 8,
          y: 18,
          w: 84,
          h: 18,
          text: `ចំណងជើងស្លាយ ${presentation.slides.length + 1}`,
          fontSize: 34,
          bold: true,
          color: '#111827',
          align: 'left',
        },
        {
          id: `b-${Date.now()}`,
          kind: 'text',
          x: 8,
          y: 40,
          w: 84,
          h: 35,
          text: '• ចំណុចសំខាន់ទី ១\n• ចំណុចសំខាន់ទី ២',
          fontSize: 20,
          color: '#374151',
          align: 'left',
        },
      ],
    };
    onChangePresentation({ ...presentation, slides: [...presentation.slides, newSlide] });
    setSlideIdx(presentation.slides.length);
    setSelectedElId(null);
  };

  const duplicateSlide = () => {
    const copy: SlideItem = JSON.parse(JSON.stringify(activeSlide));
    copy.id = `s-${Date.now()}`;
    const next = [...presentation.slides];
    next.splice(safeIdx + 1, 0, copy);
    onChangePresentation({ ...presentation, slides: next });
    setSlideIdx(safeIdx + 1);
  };

  const deleteSlide = () => {
    if (presentation.slides.length <= 1) {
      onNotify('ត្រូវមានយ៉ាងតិច ១ ស្លាយ', 'error');
      return;
    }
    const next = presentation.slides.filter((_, i) => i !== safeIdx);
    onChangePresentation({ ...presentation, slides: next });
    setSlideIdx(Math.max(0, safeIdx - 1));
    setSelectedElId(null);
  };

  const addTextBox = () => {
    const el: SlideElement = {
      id: `txt-${Date.now()}`,
      kind: 'text',
      x: 15,
      y: 35,
      w: 50,
      h: 18,
      text: 'អត្ថបទថ្មី',
      fontSize: 24,
      color: activeSlide.background.includes('#0F') || activeSlide.background.includes('#1E') || activeSlide.background.includes('#7C') ? '#FFFFFF' : '#111827',
      align: 'left',
    };
    updateSlide((s) => ({ ...s, elements: [...s.elements, el] }));
    setSelectedElId(el.id);
  };

  const addShape = () => {
    const el: SlideElement = {
      id: `shp-${Date.now()}`,
      kind: 'shape',
      shapeType: 'roundRect',
      x: 20,
      y: 30,
      w: 32,
      h: 24,
      bg: '#EBF3FC',
      borderColor: '#93C5FD',
      borderRadius: 10,
      text: 'ប្រអប់ខ្លឹមសារ',
      fontSize: 18,
      color: '#1E3A8A',
      align: 'center',
    };
    updateSlide((s) => ({ ...s, elements: [...s.elements, el] }));
    setSelectedElId(el.id);
  };

  const handleImageUpload = (file: File | undefined) => {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        const el: SlideElement = {
          id: `img-${Date.now()}`,
          kind: 'image',
          x: 22,
          y: 20,
          w: 44,
          h: 44,
          src: reader.result,
        };
        updateSlide((s) => ({ ...s, elements: [...s.elements, el] }));
        setSelectedElId(el.id);
        onNotify('បានបញ្ចូលរូបភាពក្នុងស្លាយ', 'success');
      }
    };
    reader.readAsDataURL(file);
  };

  const deleteSelectedEl = () => {
    if (!selectedElId) return;
    updateSlide((s) => ({ ...s, elements: s.elements.filter((e) => e.id !== selectedElId) }));
    setSelectedElId(null);
  };

  const handleExportPptx = async () => {
    try {
      await exportPresentationToPptx(presentation, title || 'presentation');
      onNotify('បាននាំចេញឯកសារ .PPTX រួចរាល់', 'success');
    } catch (err) {
      console.error(err);
      onNotify('មានបញ្ហាក្នុងការនាំចេញ .PPTX', 'error');
    }
  };

  const btnCls =
    'inline-flex items-center justify-center gap-1.5 h-8 px-2 rounded-md text-xs text-slate-700 dark:text-slate-200 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0 cursor-pointer';

  const renderSlideContent = (slide: SlideItem, interactive: boolean) => (
    <div
      ref={interactive ? stageRef : undefined}
      onPointerDown={(e) => {
        if (interactive && e.target === e.currentTarget) setSelectedElId(null);
      }}
      className="relative w-full h-full overflow-hidden select-none"
      style={{
        background: slide.backgroundImage ? `url(${slide.backgroundImage}) center/cover no-repeat` : slide.background,
      }}
    >
      {slide.elements.map((el) => {
        const isSel = interactive && el.id === selectedElId;
        const baseStyle: React.CSSProperties = {
          position: 'absolute',
          left: `${el.x}%`,
          top: `${el.y}%`,
          width: `${el.w}%`,
          height: `${el.h}%`,
          borderRadius: el.shapeType === 'ellipse' ? '9999px' : el.borderRadius ? `${el.borderRadius}px` : undefined,
          backgroundColor: el.kind === 'shape' ? el.bg : undefined,
          border: el.borderColor ? `1.5px solid ${el.borderColor}` : undefined,
          outline: isSel ? '2px dashed #C43E1C' : undefined,
          outlineOffset: '2px',
          cursor: interactive ? 'move' : 'default',
        };

        if (el.kind === 'image' && el.src) {
          return (
            <div
              key={el.id}
              style={baseStyle}
              onPointerDown={(e) => {
                if (!interactive) return;
                e.stopPropagation();
                setSelectedElId(el.id);
                dragRef.current = { id: el.id, startX: e.clientX, startY: e.clientY, origX: el.x, origY: el.y };
              }}
            >
              <img src={el.src} alt="" className="w-full h-full object-contain pointer-events-none" />
            </div>
          );
        }

        if (el.kind === 'table' && el.tableRows?.length) {
          return (
            <div
              key={el.id}
              style={{ ...baseStyle, overflow: 'auto', backgroundColor: '#FFFFFF' }}
              onPointerDown={(e) => {
                if (!interactive) return;
                e.stopPropagation();
                setSelectedElId(el.id);
              }}
            >
              <table className="w-full h-full border-collapse text-[11px] text-slate-900">
                <tbody>
                  {el.tableRows.map((row, ri) => (
                    <tr key={ri}>
                      {row.map((cell, ci) => (
                        <td
                          key={ci}
                          className={`border border-slate-300 px-1.5 py-0.5 ${ri === 0 ? 'font-semibold bg-slate-100' : ''}`}
                        >
                          {cell}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          );
        }

        return (
          <div
            key={el.id}
            style={{
              ...baseStyle,
              display: 'flex',
              alignItems: el.kind === 'shape' ? 'center' : 'flex-start',
              justifyContent: el.align === 'center' ? 'center' : el.align === 'right' ? 'flex-end' : 'flex-start',
              padding: el.kind === 'shape' ? '8px 12px' : '2px',
            }}
            onPointerDown={(e) => {
              if (!interactive) return;
              const target = e.target as HTMLElement;
              if (target.isContentEditable && target.dataset.focused === '1') return;
              e.stopPropagation();
              setSelectedElId(el.id);
              dragRef.current = { id: el.id, startX: e.clientX, startY: e.clientY, origX: el.x, origY: el.y };
            }}
          >
            {el.text !== undefined && (
              <div
                contentEditable={interactive}
                suppressContentEditableWarning
                onFocus={(e) => {
                  e.currentTarget.dataset.focused = '1';
                  setSelectedElId(el.id);
                }}
                onBlur={(e) => {
                  e.currentTarget.dataset.focused = '0';
                  if (interactive) updateElement(el.id, { text: e.currentTarget.innerText });
                }}
                className="w-full outline-none whitespace-pre-line break-words leading-snug select-text cursor-text"
                style={{
                  fontSize: interactive ? `${(el.fontSize || 20) * 0.85}px` : `${el.fontSize || 20}px`,
                  fontWeight: el.bold ? 700 : 400,
                  fontStyle: el.italic ? 'italic' : 'normal',
                  color: el.color || '#111827',
                  textAlign: el.align || 'left',
                }}
              >
                {el.text}
              </div>
            )}
          </div>
        );
      })}
    </div>
  );

  return (
    <div className="flex-1 flex flex-col overflow-hidden bg-[#F1F3F6] dark:bg-[#111318]">
      {/* Ribbon */}
      <div className="no-print bg-white dark:bg-[#1A1E25] border-b border-slate-200 dark:border-slate-800 px-3 py-1.5 flex items-center gap-1 overflow-x-auto shrink-0">
        <button onClick={addSlide} className={`${btnCls} text-[#C43E1C] dark:text-[#FB923C] font-semibold`}>
          <Plus className="w-3.5 h-3.5" />
          <span>ស្លាយថ្មី</span>
        </button>
        <button onClick={duplicateSlide} className={btnCls} title="ចម្លងស្លាយ">
          <Copy className="w-3.5 h-3.5" />
        </button>
        <button onClick={deleteSlide} className={`${btnCls} text-red-600 dark:text-red-400`} title="លុបស្លាយ">
          <Trash2 className="w-3.5 h-3.5" />
        </button>
        <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
        <button onClick={addTextBox} className={btnCls}>
          <Type className="w-3.5 h-3.5" />
          <span>អត្ថបទ</span>
        </button>
        <button onClick={addShape} className={btnCls}>
          <Square className="w-3.5 h-3.5" />
          <span>ប្រអប់</span>
        </button>
        <button onClick={() => imgInputRef.current?.click()} className={btnCls}>
          <ImageIcon className="w-3.5 h-3.5" />
          <span>រូបភាព</span>
        </button>
        <input
          ref={imgInputRef}
          type="file"
          accept="image/*"
          className="hidden"
          onChange={(e) => {
            handleImageUpload(e.target.files?.[0]);
            e.target.value = '';
          }}
        />
        <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
        <div className="flex items-center gap-1.5 px-1 shrink-0">
          {SLIDE_BG_PRESETS.map((p) => (
            <button
              key={p.label}
              title={`ផ្ទៃ ${p.label}`}
              onClick={() => updateSlide((s) => ({ ...s, background: p.bg, backgroundImage: undefined }))}
              className="w-5 h-5 rounded-full border border-slate-300 dark:border-slate-600 cursor-pointer transition-transform hover:scale-110"
              style={{ background: p.bg }}
            />
          ))}
        </div>

        {selectedEl && (
          <>
            <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />
            {selectedEl.kind !== 'image' && selectedEl.kind !== 'table' && (
              <>
                <button
                  onClick={() => updateElement(selectedEl.id, { bold: !selectedEl.bold })}
                  className={`${btnCls} ${selectedEl.bold ? 'bg-[#C43E1C]/15 text-[#C43E1C]' : ''}`}
                >
                  <Bold className="w-3.5 h-3.5" />
                </button>
                <button
                  onClick={() => updateElement(selectedEl.id, { italic: !selectedEl.italic })}
                  className={`${btnCls} ${selectedEl.italic ? 'bg-[#C43E1C]/15 text-[#C43E1C]' : ''}`}
                >
                  <Italic className="w-3.5 h-3.5" />
                </button>
                <button onClick={() => updateElement(selectedEl.id, { align: 'left' })} className={btnCls}>
                  <AlignLeft className="w-3.5 h-3.5" />
                </button>
                <button onClick={() => updateElement(selectedEl.id, { align: 'center' })} className={btnCls}>
                  <AlignCenter className="w-3.5 h-3.5" />
                </button>
                <button onClick={() => updateElement(selectedEl.id, { align: 'right' })} className={btnCls}>
                  <AlignRight className="w-3.5 h-3.5" />
                </button>
                <input
                  type="number"
                  min={10}
                  max={72}
                  value={selectedEl.fontSize || 20}
                  onChange={(e) => updateElement(selectedEl.id, { fontSize: Number(e.target.value) })}
                  className="w-13 h-7 text-xs px-1.5 rounded-md border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#111318] font-mono tabular-nums"
                  title="ទំហំអក្សរ"
                />
                <input
                  type="color"
                  value={selectedEl.color || '#111827'}
                  onChange={(e) => updateElement(selectedEl.id, { color: e.target.value })}
                  className="w-6 h-6 border-0 p-0 bg-transparent cursor-pointer"
                  title="ពណ៌អក្សរ"
                />
              </>
            )}
            <button onClick={deleteSelectedEl} className={`${btnCls} text-red-600`} title="លុបធាតុ">
              <Trash2 className="w-3.5 h-3.5" />
            </button>
          </>
        )}

        <div className="ml-auto flex items-center gap-1.5 pl-2 shrink-0">
          <button
            onClick={() => setShowNotes((v) => !v)}
            className={`${btnCls} ${showNotes ? 'bg-slate-200 dark:bg-slate-700' : ''}`}
            title="កំណត់ចំណាំអ្នកបង្ហាញ"
          >
            <StickyNote className="w-3.5 h-3.5" />
          </button>
          <button onClick={handleExportPptx} className={btnCls}>
            <Download className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">.PPTX</span>
          </button>
          <button onClick={() => window.print()} className={btnCls} title="បោះពុម្ព PDF">
            <Printer className="w-3.5 h-3.5" />
          </button>
          <button
            onClick={() => setSlideshowIdx(safeIdx)}
            className="h-8 px-3 rounded-md bg-[#C43E1C] hover:bg-[#9B2E12] text-white text-xs font-semibold inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
          >
            <Play className="w-3.5 h-3.5 fill-current" />
            <span>បង្ហាញស្លាយ</span>
          </button>
        </div>
      </div>

      {/* Main Workspace */}
      <div className="flex-1 flex flex-col md:flex-row overflow-hidden">
        {/* Slide Thumbnails */}
        <aside className="no-print flex md:flex-col gap-2.5 p-3 bg-white dark:bg-[#171A21] border-b md:border-b-0 md:border-r border-slate-200 dark:border-slate-800 overflow-x-auto md:overflow-y-auto md:w-48 shrink-0">
          {presentation.slides.map((s, i) => (
            <button
              key={s.id}
              onClick={() => {
                setSlideIdx(i);
                setSelectedElId(null);
              }}
              className={`shrink-0 w-32 md:w-full text-left rounded-lg overflow-hidden border transition-all cursor-pointer ${
                i === safeIdx
                  ? 'border-[#C43E1C] ring-2 ring-[#C43E1C]/20'
                  : 'border-slate-200 dark:border-slate-700 hover:border-slate-400'
              }`}
            >
              <div className="w-full relative overflow-hidden" style={{ aspectRatio }}>
                <div
                  className="origin-top-left pointer-events-none"
                  style={{
                    width: `${presentation.widthPx}px`,
                    height: `${presentation.heightPx}px`,
                    transform: 'scale(0.165)',
                  }}
                >
                  {renderSlideContent(s, false)}
                </div>
              </div>
              <div className="px-2 py-1 text-[10px] font-mono tabular-nums text-slate-500 dark:text-slate-400 bg-slate-50 dark:bg-[#1E232B]">
                {i + 1} / {presentation.slides.length}
              </div>
            </button>
          ))}
        </aside>

        {/* Active Stage */}
        <div className="flex-1 flex flex-col overflow-hidden">
          <div className="flex-1 overflow-auto p-4 sm:p-8 flex items-center justify-center print-only-root">
            <div
              className="w-full max-w-4xl rounded-md overflow-hidden shadow-lg border border-slate-200 dark:border-slate-700"
              style={{ aspectRatio }}
            >
              {activeSlide && renderSlideContent(activeSlide, true)}
            </div>
          </div>

          {showNotes && (
            <div className="no-print border-t border-slate-200 dark:border-slate-800 bg-white dark:bg-[#1A1E25] px-4 py-2.5 shrink-0">
              <label className="text-[11px] font-medium text-slate-500 dark:text-slate-400 block mb-1">
                កំណត់ចំណាំអ្នកបង្ហាញ (Speaker Notes)
              </label>
              <textarea
                value={activeSlide.notes || ''}
                onChange={(e) => updateSlide((s) => ({ ...s, notes: e.target.value }))}
                rows={2}
                placeholder="បន្ថែមកំណត់ចំណាំសម្រាប់ស្លាយនេះ..."
                className="w-full text-xs rounded-md border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-[#111318] text-slate-800 dark:text-slate-100 p-2 outline-none resize-none focus:ring-1 focus:ring-[#C43E1C]"
              />
            </div>
          )}
        </div>
      </div>

      {/* Print All Slides Hidden Block */}
      <div className="hidden print:block print-only-root">
        {presentation.slides.map((s) => (
          <div key={s.id} className="print-slide-page w-full" style={{ aspectRatio }}>
            {renderSlideContent(s, false)}
          </div>
        ))}
      </div>

      {/* Fullscreen Slideshow */}
      {slideshowIdx !== null && (
        <div className="no-print fixed inset-0 z-[90] bg-black flex flex-col items-center justify-center p-4">
          <div className="w-full max-w-6xl overflow-hidden rounded-sm shadow-2xl" style={{ aspectRatio }}>
            {renderSlideContent(presentation.slides[slideshowIdx], false)}
          </div>
          <div className="mt-5 flex items-center gap-3 text-white text-xs">
            <button
              onClick={() => setSlideshowIdx((i) => (i === null ? null : Math.max(0, i - 1)))}
              disabled={slideshowIdx === 0}
              className="px-3.5 py-2 rounded-lg bg-white/15 hover:bg-white/25 disabled:opacity-30 inline-flex items-center gap-1 cursor-pointer"
            >
              <ChevronLeft className="w-4 h-4" />
              ថយក្រោយ
            </button>
            <span className="font-mono tabular-nums px-2">
              {slideshowIdx + 1} / {presentation.slides.length}
            </span>
            <button
              onClick={() => setSlideshowIdx((i) => (i === null ? null : Math.min(presentation.slides.length - 1, i + 1)))}
              disabled={slideshowIdx >= presentation.slides.length - 1}
              className="px-3.5 py-2 rounded-lg bg-white/15 hover:bg-white/25 disabled:opacity-30 inline-flex items-center gap-1 cursor-pointer"
            >
              បន្ទាប់
              <ChevronRight className="w-4 h-4" />
            </button>
            <button
              onClick={() => setSlideshowIdx(null)}
              className="ml-3 px-3.5 py-2 rounded-lg bg-red-600 hover:bg-red-700 inline-flex items-center gap-1 font-medium cursor-pointer"
            >
              <X className="w-4 h-4" />
              ចាកចេញ
            </button>
          </div>
        </div>
      )}
    </div>
  );
}
