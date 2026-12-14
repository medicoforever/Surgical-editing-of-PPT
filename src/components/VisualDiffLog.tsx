import React from 'react';
import {
  CheckCircle2,
  ArrowRight,
  Download,
  History,
  FileCode2,
  RotateCcw,
  ShieldCheck,
  ExternalLink,
} from 'lucide-react';
import { EditHistoryBatch, SlideAst } from '../types/pptxAst';

interface VisualDiffLogProps {
  historyBatches: EditHistoryBatch[];
  activeSlide: SlideAst | undefined;
  onSelectSlide: (slideNumber: number) => void;
  onDownloadPptx: () => void;
  onResetToInitial: () => void;
}

export const VisualDiffLog: React.FC<VisualDiffLogProps> = ({
  historyBatches,
  activeSlide,
  onSelectSlide,
  onDownloadPptx,
  onResetToInitial,
}) => {
  const totalChanges = historyBatches.reduce((acc, b) => acc + b.changes.length, 0);

  return (
    <div className="flex flex-col h-full bg-white dark:bg-slate-900 border-l border-slate-200 dark:border-slate-800">
      {/* Header */}
      <div className="p-4 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between gap-2">
        <div>
          <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100 flex items-center gap-1.5">
            <History className="w-4 h-4 text-blue-500" />
            <span>Surgical Diff Log &amp; Chained State</span>
          </h2>
          <p className="text-xs text-slate-500 dark:text-slate-400 font-mono tabular-nums mt-0.5">
            {historyBatches.length} Pass(es) · {totalChanges} Total DOM Mutations
          </p>
        </div>

        {historyBatches.length > 0 && (
          <button
            type="button"
            onClick={onResetToInitial}
            title="Reset Presentation to Original Upload"
            className="flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-100 bg-slate-100 dark:bg-slate-800 rounded-md cursor-pointer transition-colors whitespace-nowrap shrink-0"
          >
            <RotateCcw className="w-3 h-3" />
            <span>Reset</span>
          </button>
        )}
      </div>

      {/* Live Active Slide Preview Card */}
      {activeSlide && (
        <div className="p-4 border-b border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950/50 space-y-2.5">
          <div className="flex items-center justify-between text-xs">
            <span className="font-semibold text-slate-700 dark:text-slate-300">
              Live Slide {activeSlide.slide_number} Canvas Preview
            </span>
            <span className="font-mono text-[11px] text-slate-400">
              {activeSlide.xml_path}
            </span>
          </div>

          <div className="p-3.5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 shadow-2xs space-y-2.5">
            <h3 className="text-xs font-bold text-slate-900 dark:text-slate-100 border-b border-slate-100 dark:border-slate-800 pb-1.5">
              {activeSlide.detected_title}
            </h3>

            <div className="grid grid-cols-1 gap-2">
              <div className="space-y-1">
                {activeSlide.text_nodes.slice(1, 5).map((t) => (
                  <p
                    key={t.node_id}
                    className={`text-[11px] text-slate-600 dark:text-slate-300 leading-relaxed ${
                      t.is_bold ? 'font-semibold' : ''
                    }`}
                  >
                    {t.has_bullet ? '• ' : ''}
                    {t.current_text}
                  </p>
                ))}
              </div>

              {activeSlide.images.length > 0 && (
                <div className="grid grid-cols-2 gap-2 pt-1">
                  {activeSlide.images.map((img) => (
                    <div
                      key={img.pic_id}
                      className="rounded border border-slate-200 dark:border-slate-800 overflow-hidden bg-slate-950"
                    >
                      {img.data_url && (
                        <img
                          src={img.data_url}
                          alt={img.shape_name}
                          referrerPolicy="no-referrer"
                          className="w-full h-20 object-contain"
                        />
                      )}
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Diff Log Feed */}
      <div className="flex-1 overflow-y-auto p-4 space-y-4">
        {historyBatches.length === 0 ? (
          <div className="py-10 px-4 text-center space-y-2">
            <FileCode2 className="w-8 h-8 text-slate-400 mx-auto stroke-[1.5]" />
            <p className="text-xs font-semibold text-slate-700 dark:text-slate-300">
              No Surgical Edits Applied Yet
            </p>
            <p className="text-xs text-slate-500 dark:text-slate-400 leading-relaxed">
              Run a multimodal command or click any AST node in the left explorer to inspect before/after OpenXML DOM patches here.
            </p>
          </div>
        ) : (
          historyBatches.map((batch, bIdx) => (
            <div
              key={batch.batch_id}
              className="rounded-xl border border-slate-200 dark:border-slate-800 bg-slate-50/60 dark:bg-slate-950/60 p-3.5 space-y-3"
            >
              <div className="flex items-center justify-between gap-2 border-b border-slate-200 dark:border-slate-800 pb-2">
                <div className="flex items-center gap-1.5 text-xs font-semibold text-emerald-600 dark:text-emerald-400">
                  <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
                  <span>Pass #{historyBatches.length - bIdx} Applied</span>
                </div>
                <div className="text-[11px] font-mono text-slate-400 tabular-nums">
                  {batch.model_used} · {batch.timestamp}
                </div>
              </div>

              <div className="space-y-1 text-xs">
                <p className="font-medium text-slate-800 dark:text-slate-200">
                  {batch.transcription_summary}
                </p>
                <p className="text-slate-500 dark:text-slate-400 text-[11px]">
                  {batch.explanation_of_changes}
                </p>
              </div>

              {batch.verification_report && (
                <div className="px-2.5 py-2 rounded-lg bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 space-y-1 text-[11px]">
                  <div className="flex items-center justify-between gap-2 font-mono">
                    <span className="inline-flex items-center gap-1 font-semibold text-slate-700 dark:text-slate-200">
                      <ShieldCheck className="w-3.5 h-3.5 text-emerald-500" />
                      Post-Mutation Verifier
                    </span>
                    <span className="text-slate-500 tabular-nums">
                      {batch.verification_report.actual_slide_count} slides ·{' '}
                      {batch.verification_report.overflow_warnings.length} autofits ·{' '}
                      {batch.verification_report.box_collisions.length} overlaps fixed
                    </span>
                  </div>
                  {batch.verification_report.repair_summary.length > 0 && (
                    <ul className="text-[10px] text-slate-500 dark:text-slate-400 space-y-0.5 pl-4 list-disc">
                      {batch.verification_report.repair_summary.slice(0, 4).map((msg, i) => (
                        <li key={i}>{msg}</li>
                      ))}
                    </ul>
                  )}
                </div>
              )}

              {batch.grounding_citations && batch.grounding_citations.length > 0 && (
                <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-[11px] font-mono">
                  <span className="text-slate-500">Sources:</span>
                  {batch.grounding_citations.slice(0, 5).map((c, idx) => (
                    <a
                      key={idx}
                      href={c.uri}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="inline-flex items-center gap-1 text-blue-600 dark:text-blue-400 hover:underline truncate max-w-[200px]"
                    >
                      <ExternalLink className="w-2.5 h-2.5 shrink-0" />
                      <span className="truncate">{c.title}</span>
                    </a>
                  ))}
                </div>
              )}

              <div className="space-y-2">
                {batch.changes.map((chg) => (
                  <div
                    key={chg.id}
                    onClick={() => onSelectSlide(chg.slide_number)}
                    className="p-2.5 rounded-lg bg-white dark:bg-slate-900 border border-slate-200/90 dark:border-slate-800 space-y-1.5 cursor-pointer hover:border-blue-500/60 transition-colors"
                  >
                    <div className="flex items-center justify-between text-[11px] font-mono">
                      <span className="text-blue-600 dark:text-blue-400 font-semibold">
                        Slide {chg.slide_number} · {chg.target_id}
                      </span>
                      <span className="text-slate-400">{chg.type}</span>
                    </div>

                    {chg.before_value !== undefined && chg.after_value !== undefined && (
                      <div className="space-y-1 text-xs">
                        <div className="line-through text-red-600/80 dark:text-red-400/80 bg-red-50/60 dark:bg-red-950/30 px-2 py-1 rounded break-words">
                          {chg.before_value}
                        </div>
                        <div className="text-emerald-700 dark:text-emerald-300 bg-emerald-50/60 dark:bg-emerald-950/30 px-2 py-1 rounded font-medium break-words">
                          {chg.after_value}
                        </div>
                      </div>
                    )}

                    {(chg.before_image_url || chg.after_image_url) && (
                      <div className="flex items-center gap-2 pt-1">
                        {chg.before_image_url && (
                          <div className="flex-1 space-y-0.5">
                            <span className="text-[10px] font-mono text-slate-400 block">
                              Before
                            </span>
                            <img
                              src={chg.before_image_url}
                              alt="Before mutation"
                              referrerPolicy="no-referrer"
                              className="w-full h-16 object-contain rounded bg-slate-950 border border-slate-200 dark:border-slate-800"
                            />
                          </div>
                        )}
                        {chg.after_image_url && (
                          <>
                            <ArrowRight className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                            <div className="flex-1 space-y-0.5">
                              <span className="text-[10px] font-mono text-emerald-500 block">
                                After (Aspect-Fit)
                              </span>
                              <img
                                src={chg.after_image_url}
                                alt="After mutation"
                                referrerPolicy="no-referrer"
                                className="w-full h-16 object-contain rounded bg-slate-950 border border-emerald-500/40"
                              />
                            </div>
                          </>
                        )}
                      </div>
                    )}
                  </div>
                ))}
              </div>
            </div>
          ))
        )}
      </div>

      {/* Bottom Download CTA */}
      <div className="p-4 border-t border-slate-200 dark:border-slate-800 bg-slate-50/60 dark:bg-slate-950/60">
        <button
          type="button"
          onClick={onDownloadPptx}
          className="w-full flex items-center justify-center gap-2 py-2.5 px-4 text-xs font-semibold text-white bg-emerald-600 hover:bg-emerald-500 rounded-lg transition-colors cursor-pointer shadow-xs"
        >
          <Download className="w-4 h-4" />
          <span>Download Modified .pptx Archive</span>
        </button>
      </div>
    </div>
  );
};
