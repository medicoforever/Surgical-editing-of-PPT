import React, { useEffect, useState } from 'react';
import {
  ChevronLeft,
  ChevronRight,
  CheckCircle2,
  AlertTriangle,
  FileText,
  Save,
  BarChart3,
  StickyNote,
} from 'lucide-react';
import {
  PresentationAst,
  SlideAst,
  VerificationReport,
} from '../types/pptxAst';

interface LiveSlideCanvasProps {
  ast: PresentationAst;
  selectedSlideNumber: number;
  onSelectSlide: (slideNumber: number) => void;
  onSaveSpeakerNotes: (slideNumber: number, notesText: string) => Promise<void>;
  lastVerificationReport?: VerificationReport | null;
  isBusy?: boolean;
}

/**
 * Renders rich inline markdown tokens (**bold**, *italic*, ^sup^, ~sub~, [label](url), \n breaks)
 * faithfully inside the live slide preview without unsafe innerHTML.
 */
function renderRichInlineText(text: string): React.ReactNode {
  const lines = String(text || '').split('\n');
  return lines.map((line, lIdx) => {
    const tokens: React.ReactNode[] = [];
    const regex =
      /(\*\*[^*]+\*\*|\*[^*]+\*|\^[^^]+\^|~[^~]+~|\[[^\]]+\]\(https?:\/\/[^)]+\))/g;
    let lastIdx = 0;
    let match: RegExpExecArray | null;
    let tokenKey = 0;

    while ((match = regex.exec(line)) !== null) {
      if (match.index > lastIdx) {
        tokens.push(line.slice(lastIdx, match.index));
      }
      const m = match[0];
      const k = `t_${lIdx}_${tokenKey++}`;
      if (m.startsWith('**') && m.endsWith('**')) {
        tokens.push(
          <strong key={k} className="font-bold">
            {m.slice(2, -2)}
          </strong>
        );
      } else if (m.startsWith('*') && m.endsWith('*')) {
        tokens.push(
          <em key={k} className="italic">
            {m.slice(1, -1)}
          </em>
        );
      } else if (m.startsWith('^') && m.endsWith('^')) {
        tokens.push(
          <sup key={k} className="text-[0.72em] align-super">
            {m.slice(1, -1)}
          </sup>
        );
      } else if (m.startsWith('~') && m.endsWith('~')) {
        tokens.push(
          <sub key={k} className="text-[0.72em] align-sub">
            {m.slice(1, -1)}
          </sub>
        );
      } else if (m.startsWith('[')) {
        const linkMatch = m.match(/^\[([^\]]+)\]\((https?:\/\/[^)]+)\)$/);
        if (linkMatch) {
          tokens.push(
            <a
              key={k}
              href={linkMatch[2]}
              target="_blank"
              rel="noopener noreferrer"
              className="underline text-blue-600 hover:text-blue-500"
            >
              {linkMatch[1]}
            </a>
          );
        } else {
          tokens.push(m);
        }
      }
      lastIdx = match.index + m.length;
    }

    if (lastIdx < line.length) {
      tokens.push(line.slice(lastIdx));
    }

    return (
      <React.Fragment key={`line_${lIdx}`}>
        {tokens.length > 0 ? tokens : line}
        {lIdx < lines.length - 1 && <br />}
      </React.Fragment>
    );
  });
}

function isDarkHex(hex?: string | null): boolean {
  if (!hex || hex.length < 6) return false;
  const r = parseInt(hex.slice(0, 2), 16);
  const g = parseInt(hex.slice(2, 4), 16);
  const b = parseInt(hex.slice(4, 6), 16);
  if ([r, g, b].some((v) => Number.isNaN(v))) return false;
  return 0.299 * r + 0.587 * g + 0.114 * b < 130;
}

export const LiveSlideCanvas: React.FC<LiveSlideCanvasProps> = ({
  ast,
  selectedSlideNumber,
  onSelectSlide,
  onSaveSpeakerNotes,
  lastVerificationReport,
  isBusy = false,
}) => {
  const activeSlide: SlideAst | undefined =
    ast.slides.find((s) => s.slide_number === selectedSlideNumber) || ast.slides[0];

  const [notesDraft, setNotesDraft] = useState(activeSlide?.speaker_notes || '');
  const [notesOpen, setNotesOpen] = useState(true);
  const [savingNotes, setSavingNotes] = useState(false);

  useEffect(() => {
    setNotesDraft(activeSlide?.speaker_notes || '');
  }, [activeSlide?.slide_number, activeSlide?.speaker_notes]);

  if (!activeSlide) {
    return null;
  }

  const aspectRatio =
    ast.slide_width_emu && ast.slide_height_emu && ast.slide_height_emu > 0
      ? ast.slide_width_emu / ast.slide_height_emu
      : 16 / 9;

  // Group text paragraphs by shape_id so shapes render cleanly with exact bounds
  const shapeGroups = new Map<string, typeof activeSlide.text_nodes>();
  for (const node of activeSlide.text_nodes) {
    const key = node.shape_id || node.node_id;
    const list = shapeGroups.get(key) || [];
    list.push(node);
    shapeGroups.set(key, list);
  }

  const bgImages = activeSlide.images.filter(
    (img) =>
      (img.descr || '').startsWith('PDF Page ') ||
      (img.descr || '').includes('Image Backdrop') ||
      ((img.w_ratio ?? 0) >= 0.85 && (img.h_ratio ?? 0) >= 0.85)
  );
  const foregroundImages = activeSlide.images.filter((img) => !bgImages.includes(img));

  const slideBgStyle: React.CSSProperties = activeSlide.background_gradient_hex
    ? {
        background: `linear-gradient(180deg, #${activeSlide.background_gradient_hex[0]} 0%, #${activeSlide.background_gradient_hex[1]} 100%)`,
      }
    : {
        backgroundColor: activeSlide.background_hex ? `#${activeSlide.background_hex}` : '#FFFFFF',
      };

  const darkCanvas = isDarkHex(
    activeSlide.background_gradient_hex?.[0] || activeSlide.background_hex
  );

  const hasUnsavedNotes = notesDraft !== (activeSlide.speaker_notes || '');

  const handleSaveNotes = async () => {
    if (!hasUnsavedNotes || savingNotes || isBusy) return;
    setSavingNotes(true);
    try {
      await onSaveSpeakerNotes(activeSlide.slide_number, notesDraft);
    } finally {
      setSavingNotes(false);
    }
  };

  return (
    <div
      data-testid="live-slide-canvas-panel"
      className="flex flex-col bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl overflow-hidden shadow-2xs"
    >
      {/* Top Toolbar */}
      <div className="px-4 py-3 border-b border-slate-200 dark:border-slate-800 flex flex-wrap items-center justify-between gap-3 bg-slate-50/70 dark:bg-slate-950/60">
        <div className="min-w-0">
          <div className="flex items-center gap-2 text-xs font-semibold text-slate-900 dark:text-slate-100">
            <span>Live Slide Preview</span>
            <span className="text-slate-400">·</span>
            <span className="font-mono tabular-nums text-blue-600 dark:text-blue-400">
              Slide {activeSlide.slide_number} / {ast.slide_count}
            </span>
          </div>
          <p className="text-[11px] font-mono text-slate-500 dark:text-slate-400 truncate mt-0.5 tabular-nums">
            {activeSlide.xml_path} · {activeSlide.text_nodes.length} text ·{' '}
            {activeSlide.images.length} images · {activeSlide.tables.length} tables ·{' '}
            {(activeSlide.charts || []).length} charts
          </p>
        </div>

        <div className="flex items-center gap-1.5">
          <button
            type="button"
            disabled={activeSlide.slide_number <= 1}
            onClick={() => onSelectSlide(activeSlide.slide_number - 1)}
            aria-label="Previous slide"
            className="p-1.5 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 hover:text-slate-900 dark:hover:text-white disabled:opacity-40 cursor-pointer transition-colors"
          >
            <ChevronLeft className="w-4 h-4" />
          </button>

          <select
            aria-label="Jump to slide"
            value={activeSlide.slide_number}
            onChange={(e) => onSelectSlide(Number(e.target.value))}
            className="px-2.5 py-1 text-xs font-mono tabular-nums rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 text-slate-800 dark:text-slate-200 focus:outline-none focus:border-blue-500 cursor-pointer"
          >
            {ast.slides.map((s) => (
              <option key={s.slide_number} value={s.slide_number}>
                Slide {s.slide_number}: {(s.detected_title || '').slice(0, 32)}
              </option>
            ))}
          </select>

          <button
            type="button"
            disabled={activeSlide.slide_number >= ast.slide_count}
            onClick={() => onSelectSlide(activeSlide.slide_number + 1)}
            aria-label="Next slide"
            className="p-1.5 rounded-lg border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-300 hover:text-slate-900 dark:hover:text-white disabled:opacity-40 cursor-pointer transition-colors"
          >
            <ChevronRight className="w-4 h-4" />
          </button>
        </div>
      </div>

      {/* Main 16:9 Slide Stage */}
      <div className="p-4 sm:p-5 bg-slate-100/80 dark:bg-slate-950/80 flex items-center justify-center">
        <div
          data-testid="slide-stage"
          className="relative w-full overflow-hidden rounded-lg border border-slate-300 dark:border-slate-700 shadow-sm select-text"
          style={{
            aspectRatio: `${aspectRatio}`,
            ...slideBgStyle,
          }}
        >
          {/* 1. Background raster image (PDF recreated or image-only slide backdrop) */}
          {bgImages.map((img) =>
            img.data_url ? (
              <img
                key={img.pic_id}
                src={img.data_url}
                alt={img.shape_name}
                referrerPolicy="no-referrer"
                className="absolute inset-0 w-full h-full object-fill pointer-events-none"
              />
            ) : null
          )}

          {/* 2. Foreground <p:pic> images */}
          {foregroundImages.map((img) => {
            if (!img.data_url) return null;
            const leftPct = (img.x_ratio ?? 0.55) * 100;
            const topPct = (img.y_ratio ?? 0.25) * 100;
            const widthPct = (img.w_ratio ?? 0.28) * 100;
            const heightPct = (img.h_ratio ?? 0.28) * 100;
            return (
              <div
                key={img.pic_id}
                title={`${img.pic_id}: ${img.shape_name}`}
                className="absolute overflow-hidden"
                style={{
                  left: `${leftPct}%`,
                  top: `${topPct}%`,
                  width: `${widthPct}%`,
                  height: `${heightPct}%`,
                }}
              >
                <img
                  src={img.data_url}
                  alt={img.descr || img.shape_name}
                  referrerPolicy="no-referrer"
                  className="w-full h-full object-contain"
                />
              </div>
            );
          })}

          {/* 3. Native <a:tbl> Tables */}
          {activeSlide.tables.map((tbl) => {
            const leftPct = (tbl.x_ratio ?? 0.06) * 100;
            const topPct = (tbl.y_ratio ?? 0.24) * 100;
            const widthPct = (tbl.w_ratio ?? 0.88) * 100;
            const heightPct = (tbl.h_ratio ?? 0.52) * 100;
            const rowsMap = new Map<number, typeof tbl.cells>();
            for (const c of tbl.cells) {
              const arr = rowsMap.get(c.row_index) || [];
              arr.push(c);
              rowsMap.set(c.row_index, arr);
            }
            const sortedRowKeys = Array.from(rowsMap.keys()).sort((a, b) => a - b);

            return (
              <div
                key={tbl.table_id}
                className="absolute overflow-hidden rounded border border-slate-300/90 bg-white/95 text-slate-900 shadow-2xs"
                style={{
                  left: `${leftPct}%`,
                  top: `${topPct}%`,
                  width: `${widthPct}%`,
                  height: `${heightPct}%`,
                }}
              >
                <table className="w-full h-full border-collapse text-[clamp(8px,0.95vw,12px)]">
                  <tbody>
                    {sortedRowKeys.map((rIdx) => {
                      const rowCells = (rowsMap.get(rIdx) || []).sort(
                        (a, b) => a.col_index - b.col_index
                      );
                      const isHeader = rIdx === 0;
                      return (
                        <tr
                          key={rIdx}
                          className={
                            isHeader
                              ? 'bg-slate-800 text-white font-semibold'
                              : rIdx % 2 === 1
                                ? 'bg-slate-50/90 text-slate-800'
                                : 'bg-white text-slate-800'
                          }
                        >
                          {rowCells.map((cell) => (
                            <td
                              key={cell.cell_id}
                              className="border border-slate-200 px-1.5 py-0.5 align-middle truncate max-w-[140px]"
                            >
                              {renderRichInlineText(cell.current_text)}
                            </td>
                          ))}
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            );
          })}

          {/* 4. Native DrawingML Charts (SVG Preview) */}
          {(activeSlide.charts || []).map((cht) => {
            const leftPct = (cht.x_ratio ?? 0.52) * 100;
            const topPct = (cht.y_ratio ?? 0.25) * 100;
            const widthPct = (cht.w_ratio ?? 0.42) * 100;
            const heightPct = (cht.h_ratio ?? 0.48) * 100;
            const primarySeries = cht.series[0];
            const values = primarySeries?.values || [];
            const cats = primarySeries?.categories || [];
            const maxVal = Math.max(1, ...values.map((v) => Math.abs(v)));

            return (
              <div
                key={cht.chart_id}
                className="absolute rounded border border-slate-300 bg-white/95 p-2 flex flex-col justify-between text-slate-900 shadow-2xs"
                style={{
                  left: `${leftPct}%`,
                  top: `${topPct}%`,
                  width: `${widthPct}%`,
                  height: `${heightPct}%`,
                }}
              >
                <div className="flex items-center justify-between gap-1 text-[10px] font-semibold text-slate-700 truncate">
                  <span className="truncate">{cht.chart_title}</span>
                  <BarChart3 className="w-3 h-3 text-blue-600 shrink-0" />
                </div>
                {values.length > 0 ? (
                  <svg viewBox="0 0 220 90" className="w-full flex-1 overflow-visible mt-1">
                    {values.slice(0, 8).map((val, vIdx) => {
                      const barW = Math.max(12, Math.floor(180 / Math.max(1, values.length)) - 6);
                      const barH = Math.max(4, Math.round((Math.abs(val) / maxVal) * 62));
                      const bx = 14 + vIdx * (barW + 6);
                      const by = 70 - barH;
                      return (
                        <g key={vIdx}>
                          <rect
                            x={bx}
                            y={by}
                            width={barW}
                            height={barH}
                            rx={2}
                            fill="#2563eb"
                          />
                          <text
                            x={bx + barW / 2}
                            y={83}
                            textAnchor="middle"
                            fontSize="7.5"
                            fill="#475569"
                          >
                            {(cats[vIdx] || `#${vIdx + 1}`).slice(0, 8)}
                          </text>
                        </g>
                      );
                    })}
                  </svg>
                ) : (
                  <div className="text-[10px] text-slate-400 italic m-auto">Chart Data</div>
                )}
              </div>
            );
          })}

          {/* 5. Text Shapes (<p:sp>) positioned by normalized coordinates */}
          {Array.from(shapeGroups.entries()).map(([shapeKey, nodes], shapeOrder) => {
            const first = nodes[0];
            const hasCoords =
              typeof first.x_ratio === 'number' && typeof first.y_ratio === 'number';
            const leftPct = hasCoords ? first.x_ratio! * 100 : 6;
            const topPct = hasCoords
              ? first.y_ratio! * 100
              : shapeOrder === 0
                ? 7
                : 24 + (shapeOrder - 1) * 18;
            const widthPct = hasCoords ? Math.max(10, (first.w_ratio ?? 0.86) * 100) : 88;
            const heightPct = hasCoords ? Math.max(5, (first.h_ratio ?? 0.14) * 100) : 20;

            return (
              <div
                key={shapeKey}
                className="absolute overflow-hidden leading-snug"
                style={{
                  left: `${leftPct}%`,
                  top: `${topPct}%`,
                  width: `${widthPct}%`,
                  height: `${heightPct}%`,
                  padding: '2px 4px',
                }}
              >
                {nodes.map((p) => {
                  const rawPt = p.font_size_pt || (p.placeholder_type === 'title' ? 24 : 14);
                  // Scale font size proportionately to typical ~640px wide canvas preview vs 960pt slide width
                  const clampedPx = Math.max(8.5, Math.min(24, rawPt * 0.62));
                  const textColor = p.color_hex
                    ? `#${p.color_hex}`
                    : darkCanvas
                      ? '#F8FAFC'
                      : '#0F172A';
                  const alignClass =
                    p.align === 'ctr'
                      ? 'text-center'
                      : p.align === 'r'
                        ? 'text-right'
                        : 'text-left';

                  return (
                    <div
                      key={p.node_id}
                      className={`${alignClass} ${p.is_bold ? 'font-bold' : 'font-normal'} ${
                        p.is_italic ? 'italic' : ''
                      } mb-0.5 break-words`}
                      style={{
                        fontSize: `${clampedPx}px`,
                        color: textColor,
                        paddingLeft: p.bullet_level > 0 ? `${p.bullet_level * 10}px` : undefined,
                      }}
                    >
                      {p.has_bullet ? '• ' : ''}
                      {renderRichInlineText(p.current_text)}
                    </div>
                  );
                })}
              </div>
            );
          })}
        </div>
      </div>

      {/* Horizontal Slide Strip */}
      <div className="px-4 py-2.5 border-t border-slate-200 dark:border-slate-800 bg-slate-50/50 dark:bg-slate-950/40 overflow-x-auto">
        <div className="flex items-center gap-1.5">
          {ast.slides.map((s) => {
            const isSelected = s.slide_number === activeSlide.slide_number;
            return (
              <button
                key={s.slide_number}
                type="button"
                onClick={() => onSelectSlide(s.slide_number)}
                className={`px-2.5 py-1 text-[11px] font-mono tabular-nums rounded-md border transition-colors cursor-pointer shrink-0 ${
                  isSelected
                    ? 'border-blue-500 bg-blue-600 text-white font-semibold'
                    : 'border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-400 hover:border-slate-400 dark:hover:border-slate-600'
                }`}
                title={s.detected_title}
              >
                {s.slide_number}
              </button>
            );
          })}
        </div>
      </div>

      {/* Verification Health & Speaker Notes Drawer */}
      <div className="border-t border-slate-200 dark:border-slate-800 divide-y divide-slate-200 dark:divide-slate-800">
        {lastVerificationReport && (
          <div className="px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs bg-slate-50/40 dark:bg-slate-950/30">
            <div className="flex items-center gap-2 font-medium">
              {lastVerificationReport.passed ? (
                <CheckCircle2 className="w-3.5 h-3.5 text-emerald-500 shrink-0" />
              ) : (
                <AlertTriangle className="w-3.5 h-3.5 text-amber-500 shrink-0" />
              )}
              <span className="text-slate-700 dark:text-slate-200">
                Verification: {lastVerificationReport.passed ? 'Clean OOXML' : 'Repairs Noted'}
              </span>
            </div>
            <span className="font-mono text-[11px] text-slate-500 dark:text-slate-400 tabular-nums">
              {lastVerificationReport.actual_slide_count} slides ·{' '}
              {lastVerificationReport.overflow_warnings.length} autofits ·{' '}
              {lastVerificationReport.box_collisions.length} collision repairs
              {lastVerificationReport.repair_passes_run > 0
                ? ` · ${lastVerificationReport.repair_passes_run} critic pass`
                : ''}
            </span>
          </div>
        )}

        <div className="p-4 space-y-2 bg-white dark:bg-slate-900">
          <div className="flex items-center justify-between gap-2">
            <button
              type="button"
              onClick={() => setNotesOpen((v) => !v)}
              className="flex items-center gap-1.5 text-xs font-semibold text-slate-700 dark:text-slate-300 cursor-pointer"
            >
              <StickyNote className="w-3.5 h-3.5 text-amber-500" />
              <span>Speaker Notes (Slide {activeSlide.slide_number})</span>
            </button>

            <div className="flex items-center gap-2">
              {activeSlide.notes_xml_path && (
                <span className="text-[11px] font-mono text-slate-400 hidden sm:inline">
                  {activeSlide.notes_xml_path}
                </span>
              )}
              {hasUnsavedNotes && (
                <button
                  type="button"
                  disabled={savingNotes || isBusy}
                  onClick={handleSaveNotes}
                  data-testid="save-speaker-notes-btn"
                  className="flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-white bg-blue-600 hover:bg-blue-500 rounded-md cursor-pointer disabled:opacity-50"
                >
                  <Save className="w-3 h-3" />
                  <span>{savingNotes ? 'Saving...' : 'Save Notes'}</span>
                </button>
              )}
            </div>
          </div>

          {notesOpen && (
            <textarea
              rows={2}
              value={notesDraft}
              onChange={(e) => setNotesDraft(e.target.value)}
              placeholder={`Add presenter speaking notes for Slide ${activeSlide.slide_number}...`}
              aria-label={`Speaker notes for Slide ${activeSlide.slide_number}`}
              className="w-full p-2.5 text-xs bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 rounded-lg text-slate-800 dark:text-slate-200 placeholder:text-slate-400 focus:outline-none focus:border-blue-500"
            />
          )}

          {ast.ocr_applied && (
            <div className="flex items-center gap-1.5 text-[11px] text-slate-500 dark:text-slate-400">
              <FileText className="w-3 h-3 text-blue-500 shrink-0" />
              <span>Vision OCR &amp; figure extraction active on image-based slides.</span>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
