import React, { useState } from 'react';
import {
  FileUp,
  Search,
  Plus,
  Trash2,
  Edit3,
  Check,
  X,
  Copy,
  ArrowUp,
  ArrowDown,
  Image as ImageIcon,
  Table as TableIcon,
  Type as TypeIcon,
  Wand2,
  Layers,
  FileText,
  Globe,
  PlusCircle,
  BarChart3,
  StickyNote,
} from 'lucide-react';
import {
  AI_IMAGE_GENERATION_MODEL,
  ChartMutation,
  ImageNodeAst,
  ImageReplacementSource,
  PresentationAst,
  SlideAddition,
  SlideAst,
  TableCellAst,
  TableStructuralMutation,
  TextParagraphAst,
  UploadedReplacementImage,
} from '../types/pptxAst';

interface SlideAstExplorerProps {
  ast: PresentationAst;
  selectedSlideNumber: number;
  onSelectSlide: (slideNumber: number) => void;
  onUploadFile: (file: File) => void;
  onLoadSampleDeck: () => void;
  onLoadSamplePdf: () => void;
  onManualReplaceText: (nodeId: string, newText: string, bold?: boolean) => Promise<void>;
  onManualDeleteParagraph: (nodeId: string) => Promise<void>;
  onManualInsertParagraph: (afterNodeId: string, text: string, bold?: boolean) => Promise<void>;
  onManualUpdateTableCell: (cellId: string, newText: string, bold?: boolean) => Promise<void>;
  onManualTableStructure: (mutation: TableStructuralMutation) => Promise<void>;
  onManualUpdateChart: (mutation: ChartMutation) => Promise<void>;
  onManualSaveSpeakerNotes: (slideNumber: number, notesText: string) => Promise<void>;
  onManualDeleteImage: (picId: string) => Promise<void>;
  onManualReplaceImage: (
    picId: string,
    source: ImageReplacementSource,
    promptOrIndex?: string | number
  ) => Promise<void>;
  onManualSlideOperation: (
    action: 'delete' | 'duplicate' | 'move',
    slideNumber: number,
    targetPosition?: number
  ) => Promise<void>;
  onManualAddSlideSameLayout: (addition: SlideAddition) => Promise<void>;
  uploadedImages: UploadedReplacementImage[];
  isBusy: boolean;
}

export const SlideAstExplorer: React.FC<SlideAstExplorerProps> = ({
  ast,
  selectedSlideNumber,
  onSelectSlide,
  onUploadFile,
  onLoadSampleDeck,
  onLoadSamplePdf,
  onManualReplaceText,
  onManualDeleteParagraph,
  onManualInsertParagraph,
  onManualUpdateTableCell,
  onManualTableStructure,
  onManualUpdateChart,
  onManualSaveSpeakerNotes,
  onManualDeleteImage,
  onManualReplaceImage,
  onManualSlideOperation,
  onManualAddSlideSameLayout,
  uploadedImages,
  isBusy,
}) => {
  const [searchQuery, setSearchQuery] = useState('');
  const [editingNodeId, setEditingNodeId] = useState<string | null>(null);
  const [editingText, setEditingText] = useState('');
  const [editingBold, setEditingBold] = useState(false);

  const [insertingAfterId, setInsertingAfterId] = useState<string | null>(null);
  const [insertText, setInsertText] = useState('');

  const [replacingPicId, setReplacingPicId] = useState<string | null>(null);
  const [customImagePrompt, setCustomImagePrompt] = useState('');
  const [webSearchQuery, setWebSearchQuery] = useState('');

  // State for "+ Add Extra Slide (Same Layout)" modal/drawer
  const [showAddSlideForm, setShowAddSlideForm] = useState(false);
  const [newSlideTitle, setNewSlideTitle] = useState(
    'OSCE 17: Post-PCI Cardiac Rehab & Secondary Prevention'
  );
  const [newSlideBulletsText, setNewSlideBulletsText] = useState(
    '**Supervised Telemetry Rehab:** 36 sessions initiated within 14 days post-discharge\n**Lipid Lowering Goal:** Achieve LDL-C < 55 mg/dL with high-intensity statin + PCSK9i'
  );
  const [newSlideImgAction, setNewSlideImgAction] = useState<
    'generate' | 'web_search' | 'keep_template' | 'remove'
  >('generate');
  const [newSlideImgQuery, setNewSlideImgQuery] = useState(
    'Cardiac rehabilitation ECG telemetry monitoring clinical chart'
  );
  const [editingChartId, setEditingChartId] = useState<string | null>(null);
  const [editingChartTitle, setEditingChartTitle] = useState('');
  const [editingSeriesValuesText, setEditingSeriesValuesText] = useState('');
  const [editingNotesSlide, setEditingNotesSlide] = useState<number | null>(null);
  const [editingNotesText, setEditingNotesText] = useState('');

  const isPdfRecreatedMode = ast.source_format === 'pdf';

  const filteredSlides = ast.slides.filter((slide) => {
    if (!searchQuery.trim()) return true;
    const q = searchQuery.toLowerCase();
    if (slide.detected_title.toLowerCase().includes(q)) return true;
    if (`slide ${slide.slide_number}`.includes(q)) return true;
    if (slide.xml_path.toLowerCase().includes(q)) return true;
    if (
      slide.text_nodes.some(
        (t) =>
          t.node_id.toLowerCase().includes(q) || t.current_text.toLowerCase().includes(q)
      )
    ) {
      return true;
    }
    if (
      slide.images.some(
        (img) =>
          img.pic_id.toLowerCase().includes(q) || img.shape_name.toLowerCase().includes(q)
      )
    ) {
      return true;
    }
    if (
      slide.tables.some((tbl) =>
        tbl.cells.some(
          (c) =>
            c.cell_id.toLowerCase().includes(q) || c.current_text.toLowerCase().includes(q)
        )
      )
    ) {
      return true;
    }
    return false;
  });

  const activeSlide: SlideAst | undefined =
    ast.slides.find((s) => s.slide_number === selectedSlideNumber) || ast.slides[0];

  const handleStartEditNode = (node: TextParagraphAst) => {
    setEditingNodeId(node.node_id);
    setEditingText(node.current_text);
    setEditingBold(node.is_bold);
  };

  const handleStartEditCell = (cell: TableCellAst) => {
    setEditingNodeId(cell.cell_id);
    setEditingText(cell.current_text);
    setEditingBold(false);
  };

  const handleSaveManualEdit = async (isTableCell: boolean) => {
    if (!editingNodeId) return;
    if (isTableCell) {
      await onManualUpdateTableCell(editingNodeId, editingText, editingBold);
    } else {
      await onManualReplaceText(editingNodeId, editingText, editingBold);
    }
    setEditingNodeId(null);
  };

  const handleSaveInsertParagraph = async () => {
    if (!insertingAfterId || !insertText.trim()) return;
    await onManualInsertParagraph(insertingAfterId, insertText.trim());
    setInsertingAfterId(null);
    setInsertText('');
  };

  const handleCreateExtraSlide = async () => {
    if (!newSlideTitle.trim()) return;
    const bullets = newSlideBulletsText
      .split('\n')
      .map((b) => b.trim())
      .filter(Boolean);
    const templateNum = activeSlide?.slide_number || 1;
    await onManualAddSlideSameLayout({
      template_slide_number: templateNum,
      insert_after_slide: templateNum,
      new_title: newSlideTitle.trim(),
      new_bullets: bullets,
      image_action: newSlideImgAction,
      image_prompt_or_query: newSlideImgQuery.trim(),
    });
    setShowAddSlideForm(false);
  };

  return (
    <div className="flex flex-col h-full bg-white dark:bg-slate-900 border-r border-slate-200 dark:border-slate-800">
      {/* Top Upload & Deck Summary Strip */}
      <div className="p-4 border-b border-slate-200 dark:border-slate-800 space-y-3">
        <div className="flex items-start justify-between gap-2">
          <div className="min-w-0">
            <div className="text-[11px] font-mono text-blue-600 dark:text-blue-400">
              {isPdfRecreatedMode
                ? `PDF → 100% Recreated PPTX (${ast.original_pdf_name})`
                : 'Surgical .pptx OpenXML AST Mode'}
            </div>
            <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100 truncate mt-0.5">
              {ast.file_name}
            </h2>
            <p className="text-xs text-slate-500 dark:text-slate-400 font-mono tabular-nums">
              {ast.slide_count} Slides · {ast.total_text_nodes} Text · {ast.total_images} Images ·{' '}
              {ast.total_tables} Tables
            </p>
          </div>

          <label className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 dark:text-slate-200 bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 rounded-md cursor-pointer transition-colors whitespace-nowrap shrink-0">
            <FileUp className="w-3.5 h-3.5" />
            <span>Upload .pptx / .pdf</span>
            <input
              type="file"
              accept=".pptx,.pdf,application/pdf,application/vnd.openxmlformats-officedocument.presentationml.presentation"
              className="hidden"
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) onUploadFile(f);
                e.target.value = '';
              }}
            />
          </label>
        </div>

        {/* Mode Switcher / Sample Loaders */}
        <div className="flex items-center gap-2">
          <button
            type="button"
            onClick={onLoadSampleDeck}
            className={`flex-1 py-1.5 px-2.5 text-xs font-medium rounded-md border transition-colors cursor-pointer whitespace-nowrap truncate ${
              !isPdfRecreatedMode
                ? 'bg-blue-50 dark:bg-blue-950/50 border-blue-300 dark:border-blue-800 text-blue-700 dark:text-blue-300'
                : 'bg-slate-50 dark:bg-slate-950 border-slate-200 dark:border-slate-800 text-slate-600 dark:text-slate-400 hover:text-slate-900'
            }`}
          >
            OSCE .pptx Mode
          </button>
          <button
            type="button"
            onClick={onLoadSamplePdf}
            className={`flex-1 py-1.5 px-2.5 text-xs font-medium rounded-md border transition-colors cursor-pointer whitespace-nowrap truncate flex items-center justify-center gap-1 ${
              isPdfRecreatedMode
                ? 'bg-emerald-50 dark:bg-emerald-950/50 border-emerald-300 dark:border-emerald-800 text-emerald-700 dark:text-emerald-300'
                : 'bg-slate-50 dark:bg-slate-950 border-slate-200 dark:border-slate-800 text-slate-600 dark:text-slate-400 hover:text-slate-900'
            }`}
          >
            <FileText className="w-3 h-3 shrink-0" />
            <span>SlideShare .pdf → .pptx</span>
          </button>
        </div>

        {/* Search + Add Extra Slide (Same Layout) Button */}
        <div className="flex items-center gap-2">
          <div className="relative flex-1">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Filter slides, node_id, pic_id..."
              aria-label="Filter slides and AST nodes"
              className="w-full pl-8 pr-7 py-1.5 text-xs bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 rounded-md text-slate-900 dark:text-slate-100 placeholder:text-slate-400 focus:outline-none focus:border-blue-500"
            />
            {searchQuery && (
              <button
                type="button"
                onClick={() => setSearchQuery('')}
                aria-label="Clear filter"
                className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 dark:hover:text-slate-200"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>

          <button
            type="button"
            onClick={() => setShowAddSlideForm((v) => !v)}
            className="flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-blue-600 dark:text-blue-400 bg-blue-50 dark:bg-blue-950/60 hover:bg-blue-100 dark:hover:bg-blue-900/60 border border-blue-200 dark:border-blue-800 rounded-md cursor-pointer whitespace-nowrap shrink-0 transition-colors"
          >
            <PlusCircle className="w-3.5 h-3.5" />
            <span>+ Add Slide</span>
          </button>
        </div>

        {/* Add Extra Slide (Same Layout) Drawer */}
        {showAddSlideForm && (
          <div className="p-3 rounded-lg bg-blue-50/60 dark:bg-slate-950 border border-blue-200 dark:border-blue-900/80 space-y-2.5">
            <div className="flex items-center justify-between">
              <span className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                Add Extra Slide (Clones Layout of Slide {activeSlide?.slide_number || 1})
              </span>
              <button
                type="button"
                onClick={() => setShowAddSlideForm(false)}
                className="text-slate-400 hover:text-slate-600 cursor-pointer"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            </div>

            <input
              type="text"
              value={newSlideTitle}
              onChange={(e) => setNewSlideTitle(e.target.value)}
              placeholder="New slide title..."
              aria-label="New slide title"
              className="w-full px-2.5 py-1.5 text-xs bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded text-slate-900 dark:text-slate-100"
            />

            <textarea
              rows={3}
              value={newSlideBulletsText}
              onChange={(e) => setNewSlideBulletsText(e.target.value)}
              placeholder="One bullet per line (supports **bold**)..."
              aria-label="New slide bullets"
              className="w-full p-2 text-xs bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded text-slate-900 dark:text-slate-100"
            />

            <div className="space-y-1.5">
              <label className="text-[11px] font-medium text-slate-600 dark:text-slate-400 block">
                Slide Image Source:
              </label>
              <div className="flex flex-wrap gap-1.5">
                {(
                  [
                    { id: 'generate', label: `AI (${AI_IMAGE_GENERATION_MODEL})` },
                    { id: 'web_search', label: 'Fetch from Internet' },
                    { id: 'keep_template', label: 'Keep Layout Image' },
                    { id: 'remove', label: 'No Image' },
                  ] as const
                ).map((opt) => (
                  <button
                    key={opt.id}
                    type="button"
                    onClick={() => setNewSlideImgAction(opt.id)}
                    className={`px-2 py-1 text-[11px] rounded border cursor-pointer transition-colors ${
                      newSlideImgAction === opt.id
                        ? 'bg-blue-600 text-white border-blue-600 font-medium'
                        : 'bg-white dark:bg-slate-900 text-slate-600 dark:text-slate-400 border-slate-300 dark:border-slate-700'
                    }`}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>
            </div>

            {(newSlideImgAction === 'generate' || newSlideImgAction === 'web_search') && (
              <input
                type="text"
                value={newSlideImgQuery}
                onChange={(e) => setNewSlideImgQuery(e.target.value)}
                placeholder={
                  newSlideImgAction === 'web_search'
                    ? 'Internet search query or direct image URL...'
                    : `AI prompt for ${AI_IMAGE_GENERATION_MODEL}...`
                }
                aria-label="New slide image prompt or search query"
                className="w-full px-2.5 py-1.5 text-xs bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded text-slate-900 dark:text-slate-100"
              />
            )}

            <div className="flex justify-end gap-2 pt-1">
              <button
                type="button"
                disabled={isBusy || !newSlideTitle.trim()}
                onClick={handleCreateExtraSlide}
                className="px-3 py-1.5 text-xs font-semibold text-white bg-blue-600 hover:bg-blue-500 rounded cursor-pointer disabled:opacity-50"
              >
                Insert New Slide After Slide {activeSlide?.slide_number || 1}
              </button>
            </div>
          </div>
        )}
      </div>

      {/* True Sequential Slide List */}
      <div className="border-b border-slate-200 dark:border-slate-800 max-h-56 overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800/60">
        {filteredSlides.map((slide) => {
          const isSelected = activeSlide?.slide_number === slide.slide_number;
          return (
            <div
              key={`${slide.slide_number}_${slide.xml_path}`}
              className={`flex items-center justify-between gap-2 px-4 py-2.5 transition-colors ${
                isSelected
                  ? 'bg-blue-50/80 dark:bg-blue-950/40'
                  : 'hover:bg-slate-50 dark:hover:bg-slate-800/40'
              }`}
            >
              <button
                type="button"
                onClick={() => onSelectSlide(slide.slide_number)}
                className="flex-1 text-left min-w-0 cursor-pointer"
              >
                <div className="flex items-center gap-1.5 text-xs font-mono tabular-nums text-slate-500 dark:text-slate-400">
                  <span
                    className={`font-semibold whitespace-nowrap shrink-0 ${
                      isSelected
                        ? 'text-blue-600 dark:text-blue-400'
                        : 'text-slate-700 dark:text-slate-300'
                    }`}
                  >
                    Slide {slide.slide_number}
                  </span>
                  <span aria-hidden="true">·</span>
                  <span className="truncate">{slide.xml_path.replace('ppt/slides/', '')}</span>
                  <span aria-hidden="true">·</span>
                  <span className="whitespace-nowrap shrink-0">
                    {slide.text_nodes.length}T/{slide.images.length}I
                  </span>
                </div>
                <p className="text-xs font-medium text-slate-900 dark:text-slate-100 truncate mt-0.5">
                  {slide.detected_title}
                </p>
              </button>

              <div className="flex items-center gap-1 shrink-0">
                <button
                  type="button"
                  disabled={isBusy || slide.slide_number <= 1}
                  onClick={() =>
                    onManualSlideOperation('move', slide.slide_number, slide.slide_number - 1)
                  }
                  title="Move Slide Up"
                  aria-label={`Move Slide ${slide.slide_number} up`}
                  className="p-1 text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 disabled:opacity-30 cursor-pointer"
                >
                  <ArrowUp className="w-3.5 h-3.5" />
                </button>
                <button
                  type="button"
                  disabled={isBusy || slide.slide_number >= ast.slide_count}
                  onClick={() =>
                    onManualSlideOperation('move', slide.slide_number, slide.slide_number + 1)
                  }
                  title="Move Slide Down"
                  aria-label={`Move Slide ${slide.slide_number} down`}
                  className="p-1 text-slate-400 hover:text-slate-700 dark:hover:text-slate-200 disabled:opacity-30 cursor-pointer"
                >
                  <ArrowDown className="w-3.5 h-3.5" />
                </button>
                <button
                  type="button"
                  disabled={isBusy}
                  onClick={() => onManualSlideOperation('duplicate', slide.slide_number)}
                  title="Duplicate Slide"
                  aria-label={`Duplicate Slide ${slide.slide_number}`}
                  className="p-1 text-slate-400 hover:text-blue-600 dark:hover:text-blue-400 disabled:opacity-30 cursor-pointer"
                >
                  <Copy className="w-3.5 h-3.5" />
                </button>
                <button
                  type="button"
                  disabled={isBusy || ast.slide_count <= 1}
                  onClick={() => onManualSlideOperation('delete', slide.slide_number)}
                  title="Delete Slide"
                  aria-label={`Delete Slide ${slide.slide_number}`}
                  className="p-1 text-slate-400 hover:text-red-600 dark:hover:text-red-400 disabled:opacity-30 cursor-pointer"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>
          );
        })}
      </div>

      {/* Active Slide AST Node Inspector */}
      <div className="flex-1 overflow-y-auto p-4 space-y-5">
        {activeSlide ? (
          <>
            <div className="flex items-center justify-between border-b border-slate-200 dark:border-slate-800 pb-2.5">
              <div>
                <div className="text-xs font-mono text-blue-600 dark:text-blue-400">
                  Slide {activeSlide.slide_number} AST Inspector · {activeSlide.xml_path}
                </div>
                <h3 className="text-sm font-semibold text-slate-900 dark:text-slate-100 mt-0.5">
                  {activeSlide.detected_title}
                </h3>
              </div>
            </div>

            {/* 1. Text Paragraph Nodes */}
            <div className="space-y-2.5">
              <div className="flex items-center justify-between text-xs font-semibold text-slate-700 dark:text-slate-300">
                <span className="flex items-center gap-1.5">
                  <TypeIcon className="w-3.5 h-3.5 text-blue-500" />
                  <span>Text Paragraph Nodes ({activeSlide.text_nodes.length})</span>
                </span>
                <span className="font-mono text-[11px] font-normal text-slate-400">
                  &lt;p:sp&gt; / &lt;a:p&gt;
                </span>
              </div>

              <div className="space-y-2">
                {activeSlide.text_nodes.map((node) => {
                  const isEditingThis = editingNodeId === node.node_id;
                  const isInsertingAfterThis = insertingAfterId === node.node_id;

                  return (
                    <div
                      key={node.node_id}
                      className="p-2.5 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50/60 dark:bg-slate-950/60 space-y-2"
                    >
                      <div className="flex items-center justify-between gap-2">
                        <div className="flex items-center gap-1.5 text-[11px] font-mono text-slate-500 dark:text-slate-400 flex-wrap">
                          <span className="text-blue-600 dark:text-blue-400 font-semibold">
                            {node.node_id}
                          </span>
                          <span aria-hidden="true">·</span>
                          <span>{node.placeholder_type || node.shape_name}</span>
                          {node.in_group && (
                            <>
                              <span aria-hidden="true">·</span>
                              <span className="inline-flex items-center gap-0.5 text-amber-600 dark:text-amber-400">
                                <Layers className="w-3 h-3" />
                                &lt;p:grpSp&gt;
                              </span>
                            </>
                          )}
                          {node.font_size_pt && (
                            <>
                              <span aria-hidden="true">·</span>
                              <span>{node.font_size_pt}pt</span>
                            </>
                          )}
                        </div>

                        <div className="flex items-center gap-1 shrink-0">
                          <button
                            type="button"
                            onClick={() => handleStartEditNode(node)}
                            title="Quick-Edit Paragraph Text"
                            aria-label={`Edit ${node.node_id}`}
                            className="p-1 text-slate-400 hover:text-blue-600 dark:hover:text-blue-400 cursor-pointer"
                          >
                            <Edit3 className="w-3.5 h-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => {
                              setInsertingAfterId(
                                isInsertingAfterThis ? null : node.node_id
                              );
                              setInsertText('');
                            }}
                            title="Clone & Insert Bullet Below"
                            aria-label={`Insert paragraph after ${node.node_id}`}
                            className="p-1 text-slate-400 hover:text-emerald-600 dark:hover:text-emerald-400 cursor-pointer"
                          >
                            <Plus className="w-3.5 h-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => onManualDeleteParagraph(node.node_id)}
                            title="Delete Paragraph"
                            aria-label={`Delete ${node.node_id}`}
                            className="p-1 text-slate-400 hover:text-red-600 dark:hover:text-red-400 cursor-pointer"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      </div>

                      {isEditingThis ? (
                        <div className="space-y-2 pt-1">
                          <textarea
                            rows={2}
                            value={editingText}
                            onChange={(e) => setEditingText(e.target.value)}
                            aria-label={`Edit text for ${node.node_id}`}
                            className="w-full p-2 text-xs bg-white dark:bg-slate-900 border border-blue-500 rounded-md text-slate-900 dark:text-slate-100 focus:outline-none"
                          />
                          <p className="text-[10px] font-mono text-slate-400">
                            Inline rich text: **bold**, *italic*, ^sup^, ~sub~, [label](https://url)
                          </p>
                          <div className="flex items-center justify-between gap-2">
                            <label className="flex items-center gap-1.5 text-xs text-slate-600 dark:text-slate-400 cursor-pointer">
                              <input
                                type="checkbox"
                                checked={editingBold}
                                onChange={(e) => setEditingBold(e.target.checked)}
                                className="rounded border-slate-300"
                              />
                              <span>Force Bold (&lt;a:rPr b=&quot;1&quot;&gt;)</span>
                            </label>
                            <div className="flex items-center gap-1.5">
                              <button
                                type="button"
                                onClick={() => setEditingNodeId(null)}
                                className="px-2.5 py-1 text-xs text-slate-600 dark:text-slate-400 hover:bg-slate-200 dark:hover:bg-slate-800 rounded cursor-pointer"
                              >
                                Cancel
                              </button>
                              <button
                                type="button"
                                onClick={() => handleSaveManualEdit(false)}
                                className="flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-white bg-blue-600 hover:bg-blue-500 rounded cursor-pointer"
                              >
                                <Check className="w-3 h-3" />
                                <span>Save DOM</span>
                              </button>
                            </div>
                          </div>
                        </div>
                      ) : (
                        <p
                          onClick={() => handleStartEditNode(node)}
                          className={`text-xs text-slate-800 dark:text-slate-200 cursor-pointer hover:text-blue-600 dark:hover:text-blue-400 transition-colors ${
                            node.is_bold ? 'font-semibold' : ''
                          }`}
                        >
                          {node.has_bullet ? '• ' : ''}
                          {node.current_text}
                        </p>
                      )}

                      {isInsertingAfterThis && (
                        <div className="pt-2 border-t border-slate-200 dark:border-slate-800 space-y-2">
                          <input
                            type="text"
                            value={insertText}
                            onChange={(e) => setInsertText(e.target.value)}
                            placeholder="New paragraph text (inherits <a:pPr> & <a:rPr>)..."
                            aria-label={`New paragraph text after ${node.node_id}`}
                            className="w-full px-2.5 py-1.5 text-xs bg-white dark:bg-slate-900 border border-emerald-500 rounded-md text-slate-900 dark:text-slate-100 focus:outline-none"
                          />
                          <div className="flex justify-end gap-1.5">
                            <button
                              type="button"
                              onClick={() => setInsertingAfterId(null)}
                              className="px-2 py-1 text-xs text-slate-500 hover:text-slate-700 cursor-pointer"
                            >
                              Cancel
                            </button>
                            <button
                              type="button"
                              onClick={handleSaveInsertParagraph}
                              className="px-2.5 py-1 text-xs font-medium text-white bg-emerald-600 hover:bg-emerald-500 rounded cursor-pointer"
                            >
                              Insert Cloned &lt;a:p&gt;
                            </button>
                          </div>
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            </div>

            {/* 2. Embedded Slide Images (<p:pic>) */}
            <div className="space-y-2.5">
              <div className="flex items-center justify-between text-xs font-semibold text-slate-700 dark:text-slate-300">
                <span className="flex items-center gap-1.5">
                  <ImageIcon className="w-3.5 h-3.5 text-emerald-500" />
                  <span>Embedded Images ({activeSlide.images.length})</span>
                </span>
                <span className="font-mono text-[11px] font-normal text-slate-400">
                  &lt;p:pic&gt; / &lt;a:blip&gt;
                </span>
              </div>

              {activeSlide.images.length === 0 ? (
                <p className="text-xs text-slate-500 dark:text-slate-400 italic">
                  No &lt;p:pic&gt; elements on this slide.
                </p>
              ) : (
                <div className="space-y-3">
                  {activeSlide.images.map((img: ImageNodeAst) => {
                    const isReplacingThis = replacingPicId === img.pic_id;
                    return (
                      <div
                        key={img.pic_id}
                        className="p-3 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50/60 dark:bg-slate-950/60 space-y-2.5"
                      >
                        <div className="flex items-center justify-between gap-2">
                          <div className="text-[11px] font-mono text-slate-500 dark:text-slate-400">
                            <span className="text-emerald-600 dark:text-emerald-400 font-semibold">
                              {img.pic_id}
                            </span>
                            <span aria-hidden="true"> · </span>
                            <span>Ratio {img.aspect_ratio}:1</span>
                            {img.in_group && (
                              <>
                                <span aria-hidden="true"> · </span>
                                <span className="text-amber-600 dark:text-amber-400">
                                  &lt;p:grpSp&gt;
                                </span>
                              </>
                            )}
                          </div>
                          <div className="flex items-center gap-1">
                            <button
                              type="button"
                              onClick={() => {
                                setReplacingPicId(isReplacingThis ? null : img.pic_id);
                                setCustomImagePrompt(
                                  `Clinical diagnostic illustration for ${activeSlide.detected_title}`
                                );
                                setWebSearchQuery('electrocardiogram cardiology diagram');
                              }}
                              title="Replace Image via AI, Internet Fetch, or Upload"
                              aria-label={`Replace image ${img.pic_id}`}
                              className="px-2 py-1 text-[11px] font-medium text-blue-600 dark:text-blue-400 hover:bg-blue-50 dark:hover:bg-blue-950/60 rounded cursor-pointer whitespace-nowrap"
                            >
                              Replace (AI / Web)
                            </button>
                            <button
                              type="button"
                              onClick={() => onManualDeleteImage(img.pic_id)}
                              title="Delete <p:pic> Element"
                              aria-label={`Delete image ${img.pic_id}`}
                              className="p-1 text-slate-400 hover:text-red-600 dark:hover:text-red-400 cursor-pointer"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        </div>

                        {img.data_url && (
                          <div className="relative rounded overflow-hidden border border-slate-200 dark:border-slate-800 bg-slate-900">
                            <img
                              src={img.data_url}
                              alt={img.descr || img.shape_name}
                              referrerPolicy="no-referrer"
                              className="w-full h-32 object-contain"
                            />
                          </div>
                        )}

                        <div className="text-[11px] text-slate-500 dark:text-slate-400 flex items-center justify-between font-mono truncate">
                          <span className="truncate">{img.shape_name}</span>
                          <span className="truncate ml-2">{img.media_path}</span>
                        </div>

                        {isReplacingThis && (
                          <div className="pt-2 border-t border-slate-200 dark:border-slate-800 space-y-3">
                            {uploadedImages.length > 0 && (
                              <div className="space-y-1">
                                <span className="text-[11px] font-medium text-slate-600 dark:text-slate-300">
                                  Option A — Use Uploaded Tray Image:
                                </span>
                                <div className="flex items-center gap-1.5 flex-wrap">
                                  {uploadedImages.map((uImg, idx) => (
                                    <button
                                      key={uImg.id}
                                      type="button"
                                      onClick={async () => {
                                        await onManualReplaceImage(
                                          img.pic_id,
                                          'uploaded',
                                          idx
                                        );
                                        setReplacingPicId(null);
                                      }}
                                      className="px-2 py-1 text-[11px] bg-slate-200 dark:bg-slate-800 hover:bg-blue-600 hover:text-white rounded cursor-pointer transition-colors"
                                    >
                                      Use #{idx + 1}: {uImg.name.slice(0, 14)}
                                    </button>
                                  ))}
                                </div>
                              </div>
                            )}

                            {/* Option B: AI Generate with gemini-3.1-flash-lite-image */}
                            <div className="space-y-1.5">
                              <span className="text-[11px] font-medium text-slate-600 dark:text-slate-300 block">
                                Option B — Generate AI Image ({AI_IMAGE_GENERATION_MODEL}):
                              </span>
                              <div className="flex gap-1.5">
                                <input
                                  type="text"
                                  value={customImagePrompt}
                                  onChange={(e) => setCustomImagePrompt(e.target.value)}
                                  placeholder="AI prompt..."
                                  aria-label={`AI replacement prompt for ${img.pic_id}`}
                                  className="flex-1 px-2.5 py-1.5 text-xs bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded text-slate-900 dark:text-slate-100"
                                />
                                <button
                                  type="button"
                                  disabled={isBusy || !customImagePrompt.trim()}
                                  onClick={async () => {
                                    await onManualReplaceImage(
                                      img.pic_id,
                                      'generate',
                                      customImagePrompt.trim()
                                    );
                                    setReplacingPicId(null);
                                  }}
                                  className="flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-white bg-blue-600 hover:bg-blue-500 rounded cursor-pointer disabled:opacity-50 whitespace-nowrap shrink-0"
                                >
                                  <Wand2 className="w-3 h-3" />
                                  <span>AI Generate</span>
                                </button>
                              </div>
                            </div>

                            {/* Option C: Fetch Image from the Internet */}
                            <div className="space-y-1.5">
                              <span className="text-[11px] font-medium text-slate-600 dark:text-slate-300 block">
                                Option C — Fetch Image from the Internet (Search Query or URL):
                              </span>
                              <div className="flex gap-1.5">
                                <input
                                  type="text"
                                  value={webSearchQuery}
                                  onChange={(e) => setWebSearchQuery(e.target.value)}
                                  placeholder="Search query (e.g. ECG strip) or https:// image URL..."
                                  aria-label={`Internet search query for ${img.pic_id}`}
                                  className="flex-1 px-2.5 py-1.5 text-xs bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded text-slate-900 dark:text-slate-100"
                                />
                                <button
                                  type="button"
                                  disabled={isBusy || !webSearchQuery.trim()}
                                  onClick={async () => {
                                    await onManualReplaceImage(
                                      img.pic_id,
                                      'web_search',
                                      webSearchQuery.trim()
                                    );
                                    setReplacingPicId(null);
                                  }}
                                  className="flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-white bg-emerald-600 hover:bg-emerald-500 rounded cursor-pointer disabled:opacity-50 whitespace-nowrap shrink-0"
                                >
                                  <Globe className="w-3 h-3" />
                                  <span>Fetch Web</span>
                                </button>
                              </div>
                            </div>
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              )}
            </div>

            {/* 3. Slide Tables (<a:tbl>) with Structural Controls */}
            <div className="space-y-2.5">
              <div className="flex items-center justify-between text-xs font-semibold text-slate-700 dark:text-slate-300">
                <span className="flex items-center gap-1.5">
                  <TableIcon className="w-3.5 h-3.5 text-purple-500" />
                  <span>Tables ({activeSlide.tables.length})</span>
                </span>
                <button
                  type="button"
                  disabled={isBusy}
                  onClick={() =>
                    onManualTableStructure({
                      action: 'create_table',
                      slide_number: activeSlide.slide_number,
                      rows: [
                        ['Parameter', 'Target Range', 'Notes'],
                        ['Metric A', 'Optimal', 'Baseline verified'],
                      ],
                    })
                  }
                  className="px-2 py-0.5 text-[11px] font-medium text-purple-600 dark:text-purple-400 hover:bg-purple-50 dark:hover:bg-purple-950/50 rounded border border-purple-200 dark:border-purple-800/70 cursor-pointer disabled:opacity-50"
                >
                  + Insert Table
                </button>
              </div>

              {activeSlide.tables.map((tbl) => (
                <div
                  key={tbl.table_id}
                  className="p-2.5 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50/60 dark:bg-slate-950/60 space-y-2"
                >
                  <div className="flex flex-wrap items-center justify-between gap-1.5">
                    <div className="text-[11px] font-mono text-purple-600 dark:text-purple-400 font-semibold tabular-nums">
                      {tbl.table_id} · {tbl.shape_name} ({tbl.row_count}×{tbl.col_count})
                    </div>
                    <div className="flex items-center gap-1">
                      <button
                        type="button"
                        disabled={isBusy}
                        onClick={() =>
                          onManualTableStructure({
                            action: 'add_row',
                            slide_number: activeSlide.slide_number,
                            table_id: tbl.table_id,
                          })
                        }
                        className="px-1.5 py-0.5 text-[10px] font-mono bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 hover:border-purple-500 rounded cursor-pointer disabled:opacity-40"
                      >
                        +Row
                      </button>
                      <button
                        type="button"
                        disabled={isBusy || tbl.row_count <= 1}
                        onClick={() =>
                          onManualTableStructure({
                            action: 'delete_row',
                            slide_number: activeSlide.slide_number,
                            table_id: tbl.table_id,
                            row_index: tbl.row_count - 1,
                          })
                        }
                        className="px-1.5 py-0.5 text-[10px] font-mono bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 hover:border-red-500 rounded cursor-pointer disabled:opacity-40"
                      >
                        -Row
                      </button>
                      <button
                        type="button"
                        disabled={isBusy}
                        onClick={() =>
                          onManualTableStructure({
                            action: 'add_col',
                            slide_number: activeSlide.slide_number,
                            table_id: tbl.table_id,
                          })
                        }
                        className="px-1.5 py-0.5 text-[10px] font-mono bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 hover:border-purple-500 rounded cursor-pointer disabled:opacity-40"
                      >
                        +Col
                      </button>
                      <button
                        type="button"
                        disabled={isBusy || tbl.col_count <= 1}
                        onClick={() =>
                          onManualTableStructure({
                            action: 'delete_col',
                            slide_number: activeSlide.slide_number,
                            table_id: tbl.table_id,
                            col_index: tbl.col_count - 1,
                          })
                        }
                        className="px-1.5 py-0.5 text-[10px] font-mono bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 hover:border-red-500 rounded cursor-pointer disabled:opacity-40"
                      >
                        -Col
                      </button>
                    </div>
                  </div>
                  <div className="grid gap-1.5">
                    {tbl.cells.map((cell) => {
                      const isEditingCell = editingNodeId === cell.cell_id;
                      return (
                        <div
                          key={cell.cell_id}
                          className="flex items-center justify-between gap-2 px-2 py-1.5 rounded bg-white dark:bg-slate-900 border border-slate-200/80 dark:border-slate-800 text-xs"
                        >
                          <span className="font-mono text-[10px] text-slate-400 shrink-0 tabular-nums">
                            R{cell.row_index}C{cell.col_index}
                          </span>
                          {isEditingCell ? (
                            <div className="flex items-center gap-1 flex-1">
                              <input
                                type="text"
                                value={editingText}
                                onChange={(e) => setEditingText(e.target.value)}
                                aria-label={`Edit cell ${cell.cell_id}`}
                                className="flex-1 px-1.5 py-0.5 text-xs bg-slate-50 dark:bg-slate-950 border border-blue-500 rounded text-slate-900 dark:text-slate-100"
                              />
                              <button
                                type="button"
                                onClick={() => handleSaveManualEdit(true)}
                                aria-label="Save cell"
                                className="p-1 text-emerald-600 hover:text-emerald-500 cursor-pointer"
                              >
                                <Check className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => setEditingNodeId(null)}
                                aria-label="Cancel cell edit"
                                className="p-1 text-slate-400 hover:text-slate-600 cursor-pointer"
                              >
                                <X className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          ) : (
                            <button
                              type="button"
                              onClick={() => handleStartEditCell(cell)}
                              className="flex-1 text-left text-slate-800 dark:text-slate-200 hover:text-blue-600 dark:hover:text-blue-400 truncate cursor-pointer tabular-nums"
                            >
                              {cell.current_text || '( empty )'}
                            </button>
                          )}
                        </div>
                      );
                    })}
                  </div>
                </div>
              ))}
            </div>

            {/* 4. Native DrawingML Charts */}
            {(activeSlide.charts || []).length > 0 && (
              <div className="space-y-2.5">
                <div className="flex items-center justify-between text-xs font-semibold text-slate-700 dark:text-slate-300">
                  <span className="flex items-center gap-1.5">
                    <BarChart3 className="w-3.5 h-3.5 text-blue-500" />
                    <span>Native Charts ({(activeSlide.charts || []).length})</span>
                  </span>
                  <span className="font-mono text-[11px] font-normal text-slate-400">
                    &lt;c:chart&gt;
                  </span>
                </div>

                {(activeSlide.charts || []).map((cht) => {
                  const isEditingChart = editingChartId === cht.chart_id;
                  const firstSeries = cht.series[0];
                  return (
                    <div
                      key={cht.chart_id}
                      className="p-2.5 rounded-lg border border-slate-200 dark:border-slate-800 bg-slate-50/60 dark:bg-slate-950/60 space-y-2"
                    >
                      <div className="flex items-center justify-between gap-2">
                        <span className="text-[11px] font-mono font-semibold text-blue-600 dark:text-blue-400">
                          {cht.chart_id} · {cht.chart_type}
                        </span>
                        <button
                          type="button"
                          onClick={() => {
                            if (isEditingChart) {
                              setEditingChartId(null);
                            } else {
                              setEditingChartId(cht.chart_id);
                              setEditingChartTitle(cht.chart_title);
                              setEditingSeriesValuesText(
                                (firstSeries?.values || []).join(', ')
                              );
                            }
                          }}
                          className="text-[11px] font-medium text-blue-600 dark:text-blue-400 hover:underline cursor-pointer"
                        >
                          {isEditingChart ? 'Cancel' : 'Edit Chart Data'}
                        </button>
                      </div>

                      {isEditingChart ? (
                        <div className="space-y-2">
                          <input
                            type="text"
                            value={editingChartTitle}
                            onChange={(e) => setEditingChartTitle(e.target.value)}
                            placeholder="Chart title..."
                            className="w-full px-2 py-1 text-xs bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded"
                          />
                          <input
                            type="text"
                            value={editingSeriesValuesText}
                            onChange={(e) => setEditingSeriesValuesText(e.target.value)}
                            placeholder="Comma-separated numbers (e.g. 12, 18, 25, 31)"
                            className="w-full px-2 py-1 text-xs font-mono bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded"
                          />
                          <button
                            type="button"
                            disabled={isBusy}
                            onClick={async () => {
                              const nums = editingSeriesValuesText
                                .split(',')
                                .map((s) => parseFloat(s.trim()))
                                .filter((n) => !Number.isNaN(n));
                              await onManualUpdateChart({
                                chart_id: cht.chart_id,
                                slide_number: activeSlide.slide_number,
                                chart_title: editingChartTitle.trim() || cht.chart_title,
                                series: [
                                  {
                                    series_index: firstSeries?.series_index ?? 0,
                                    name: firstSeries?.name,
                                    categories: firstSeries?.categories,
                                    values: nums.length > 0 ? nums : firstSeries?.values || [],
                                  },
                                ],
                              });
                              setEditingChartId(null);
                            }}
                            className="px-2.5 py-1 text-xs font-medium text-white bg-blue-600 hover:bg-blue-500 rounded cursor-pointer disabled:opacity-50"
                          >
                            Save Chart Values
                          </button>
                        </div>
                      ) : (
                        <div className="text-xs text-slate-700 dark:text-slate-300">
                          <p className="font-medium">{cht.chart_title}</p>
                          {firstSeries && (
                            <p className="text-[11px] font-mono text-slate-500 tabular-nums mt-0.5">
                              {firstSeries.name}: {firstSeries.values.join(', ')}
                            </p>
                          )}
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            )}

            {/* 5. Speaker Notes (<p:notes>) */}
            <div className="space-y-2">
              <div className="flex items-center justify-between text-xs font-semibold text-slate-700 dark:text-slate-300">
                <span className="flex items-center gap-1.5">
                  <StickyNote className="w-3.5 h-3.5 text-amber-500" />
                  <span>Speaker Notes</span>
                </span>
                <button
                  type="button"
                  onClick={() => {
                    if (editingNotesSlide === activeSlide.slide_number) {
                      setEditingNotesSlide(null);
                    } else {
                      setEditingNotesSlide(activeSlide.slide_number);
                      setEditingNotesText(activeSlide.speaker_notes || '');
                    }
                  }}
                  className="text-[11px] font-medium text-blue-600 dark:text-blue-400 hover:underline cursor-pointer"
                >
                  {editingNotesSlide === activeSlide.slide_number ? 'Cancel' : 'Edit Notes'}
                </button>
              </div>

              {editingNotesSlide === activeSlide.slide_number ? (
                <div className="space-y-2">
                  <textarea
                    rows={3}
                    value={editingNotesText}
                    onChange={(e) => setEditingNotesText(e.target.value)}
                    className="w-full p-2 text-xs bg-white dark:bg-slate-900 border border-blue-500 rounded-md"
                  />
                  <button
                    type="button"
                    disabled={isBusy}
                    onClick={async () => {
                      await onManualSaveSpeakerNotes(activeSlide.slide_number, editingNotesText);
                      setEditingNotesSlide(null);
                    }}
                    className="px-2.5 py-1 text-xs font-medium text-white bg-blue-600 hover:bg-blue-500 rounded cursor-pointer disabled:opacity-50"
                  >
                    Save Speaker Notes
                  </button>
                </div>
              ) : (
                <p className="text-xs text-slate-600 dark:text-slate-400 bg-slate-50/60 dark:bg-slate-950/60 border border-slate-200 dark:border-slate-800 rounded-lg p-2.5">
                  {activeSlide.speaker_notes || 'No speaker notes attached to this slide.'}
                </p>
              )}
            </div>
          </>
        ) : (
          <div className="text-center py-8 text-xs text-slate-500">
            Select a slide to inspect its OpenXML AST nodes.
          </div>
        )}
      </div>
    </div>
  );
};
