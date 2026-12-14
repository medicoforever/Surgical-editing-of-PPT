import {
  BeautifyThemeId,
  DiffChangeRecord,
  GroundingCitation,
  MutationPlan,
  PresentationAst,
  ReferenceDocumentItem,
  SlideAddition,
  SlideAst,
  StudioOperationMode,
  SupportedGeminiModel,
  UploadedReplacementImage,
  VerificationReport,
  detectCloneNewTopicIntent,
} from '../types/pptxAst';
import {
  ApplyMutationsOptions,
  PptxAstSession,
  VisionOcrSlideResult,
  applyMutationsToPptxAst,
} from './pptxAstService';

export interface AudioInstructionInput {
  base64: string;
  mimeType: string;
  fileName?: string;
}

export interface VisualCompositeSnapshot {
  mimeType: string;
  base64: string;
  slideNumbers: number[];
  uploadedImageCount: number;
}

export interface GenerateMutationPlanParams {
  ast: PresentationAst;
  instructionText: string;
  audioData?: AudioInstructionInput | null;
  uploadedImages?: UploadedReplacementImage[];
  model: SupportedGeminiModel;
  operationMode?: StudioOperationMode;
  beautifyTheme?: BeautifyThemeId;
  targetSlideCount?: number;
  referenceDocs?: ReferenceDocumentItem[];
  referenceUrls?: string[];
  useGoogleSearch?: boolean;
  isExpandDeck?: boolean;
  onProgress?: (msg: string) => void;
}

const SPATIAL_OR_IMAGE_PROMPT_REGEX =
  /\b(image|images|picture|pictures|photo|photos|pic|pics|figure|diagram|logo|icon|left|right|bottom|top|lower|upper|lowermost|uppermost|middle|center|corner|smaller|bigger|larger|tiny|huge|resize|size|scale|shrink|enlarge|move|position|reposition|place|put|overlap|overlapping|interrupt|interrupting|cover|covering|space|empty|blank|margin|align|adjust|previously uploaded|first image|second image|1st image|2nd image|3rd image|whole deck|all slides|across the deck|table|chart)\b/i;

const EXPLICIT_ADD_SLIDES_COUNT_REGEX =
  /\b(?:add|append|insert)\s+(\d{1,3})\s+(?:more\s+)?slides?\b/i;

const EXPLICIT_AI_IMAGE_REQUEST_REGEX =
  /\b(generate|create|draw|illustrate|ai image|make an image|search web for|find photo|stock photo)\b/i;

export function shouldEnableVisualSlideInspection(
  instructionText: string,
  uploadedImages?: UploadedReplacementImage[],
  operationMode: StudioOperationMode = 'surgical-edit'
): boolean {
  if (operationMode === 'beautify-deck' || operationMode === 'clone-style-new-topic') {
    return false;
  }
  const hasPromptSpatialOrImageKeywords = SPATIAL_OR_IMAGE_PROMPT_REGEX.test(
    instructionText || ''
  );
  if (hasPromptSpatialOrImageKeywords) {
    return true;
  }
  if (uploadedImages && uploadedImages.length > 0 && instructionText.trim().length > 0) {
    return true;
  }
  return false;
}

function loadImageElement(dataUrl: string): Promise<HTMLImageElement | null> {
  if (typeof Image === 'undefined' || !dataUrl) return Promise.resolve(null);
  return new Promise((resolve) => {
    const img = new Image();
    img.crossOrigin = 'anonymous';
    img.onload = () => resolve(img);
    img.onerror = () => resolve(null);
    img.src = dataUrl;
  });
}

/**
 * Renders up to 6 slides per Visual Layout Board with true slide background hex/gradients,
 * tables, chart wireframes, foreground images, text boxes, and an optional uploaded images strip.
 */
async function renderUnifiedVisualComposite(
  slides: SlideAst[],
  uploadedImages: UploadedReplacementImage[],
  boardLabel = 'VISUAL LAYOUT BOARD'
): Promise<VisualCompositeSnapshot | null> {
  if (typeof document === 'undefined' || (slides.length === 0 && uploadedImages.length === 0)) {
    return null;
  }

  try {
    const cols = slides.length === 1 ? 1 : 2;
    const rows = Math.max(1, Math.ceil(slides.length / cols));
    const cellW = slides.length === 1 ? 720 : 460;
    const cellH = slides.length === 1 ? 405 : 258;
    const pad = 14;
    const headerH = 32;

    const hasUploads = uploadedImages.length > 0;
    const uploadStripH = hasUploads ? 150 : 0;

    const canvasW = Math.max(640, cols * cellW + (cols + 1) * pad);
    const canvasH = headerH + rows * cellH + (rows + 1) * pad + uploadStripH;

    const canvas = document.createElement('canvas');
    canvas.width = canvasW;
    canvas.height = canvasH;
    const ctx = canvas.getContext('2d');
    if (!ctx) return null;

    ctx.fillStyle = '#0f172a';
    ctx.fillRect(0, 0, canvasW, canvasH);

    ctx.fillStyle = '#f8fafc';
    ctx.font = 'bold 12px monospace';
    ctx.fillText(
      `${boardLabel} — Orange=Existing Text | Blue=Foreground Image | Purple=Table/Chart`,
      pad,
      20
    );

    for (let idx = 0; idx < slides.length; idx++) {
      const slide = slides[idx];
      const col = idx % cols;
      const row = Math.floor(idx / cols);
      const ox = pad + col * (cellW + pad);
      const oy = headerH + pad + row * (cellH + pad);

      ctx.save();
      ctx.beginPath();
      ctx.rect(ox, oy, cellW, cellH);
      ctx.clip();

      // 1. True Slide background or gradient
      if (slide.background_gradient_hex) {
        const grad = ctx.createLinearGradient(ox, oy, ox, oy + cellH);
        grad.addColorStop(0, `#${slide.background_gradient_hex[0]}`);
        grad.addColorStop(1, `#${slide.background_gradient_hex[1]}`);
        ctx.fillStyle = grad;
      } else {
        ctx.fillStyle = slide.background_hex ? `#${slide.background_hex}` : '#f8fafc';
      }
      ctx.fillRect(ox, oy, cellW, cellH);

      // 2. Subtle 25% coordinate grid lines
      ctx.strokeStyle = 'rgba(148, 163, 184, 0.25)';
      ctx.lineWidth = 1;
      for (const step of [0.25, 0.5, 0.75]) {
        ctx.beginPath();
        ctx.moveTo(ox + cellW * step, oy);
        ctx.lineTo(ox + cellW * step, oy + cellH);
        ctx.stroke();

        ctx.beginPath();
        ctx.moveTo(ox, oy + cellH * step);
        ctx.lineTo(ox + cellW, oy + cellH * step);
        ctx.stroke();
      }

      // 3. Embedded images
      for (const imgNode of slide.images || []) {
        if (!imgNode.data_url) continue;
        const loaded = await loadImageElement(imgNode.data_url);
        if (!loaded) continue;
        const isBg =
          (imgNode.descr || '').startsWith('PDF Page ') ||
          (imgNode.descr || '').includes('Image Backdrop') ||
          ((imgNode.w_ratio ?? 0) >= 0.85 && (imgNode.h_ratio ?? 0) >= 0.85);
        const rx = ox + (isBg ? 0 : (imgNode.x_ratio ?? 0.55) * cellW);
        const ry = oy + (isBg ? 0 : (imgNode.y_ratio ?? 0.25) * cellH);
        const rw = isBg ? cellW : Math.max(24, (imgNode.w_ratio ?? 0.3) * cellW);
        const rh = isBg ? cellH : Math.max(24, (imgNode.h_ratio ?? 0.3) * cellH);
        ctx.drawImage(loaded, rx, ry, rw, rh);

        if (!isBg) {
          ctx.strokeStyle = '#2563eb';
          ctx.lineWidth = 2;
          ctx.strokeRect(rx, ry, rw, rh);

          const label = `${imgNode.pic_id} (${(imgNode.w_ratio ?? 0.25).toFixed(2)}x${(
            imgNode.h_ratio ?? 0.25
          ).toFixed(2)})`;
          ctx.fillStyle = 'rgba(37, 99, 235, 0.9)';
          ctx.fillRect(rx, Math.max(oy, ry - 15), Math.min(rw, 135), 15);
          ctx.fillStyle = '#ffffff';
          ctx.font = 'bold 9.5px monospace';
          ctx.fillText(label, rx + 3, Math.max(oy + 11, ry - 4));
        }
      }

      // 4. Native Tables & Charts wireframes
      for (const tbl of slide.tables || []) {
        const tx = ox + (tbl.x_ratio ?? 0.08) * cellW;
        const ty = oy + (tbl.y_ratio ?? 0.26) * cellH;
        const tw = (tbl.w_ratio ?? 0.84) * cellW;
        const th = (tbl.h_ratio ?? 0.5) * cellH;
        ctx.fillStyle = 'rgba(139, 92, 246, 0.14)';
        ctx.fillRect(tx, ty, tw, th);
        ctx.strokeStyle = '#7c3aed';
        ctx.lineWidth = 1.5;
        ctx.strokeRect(tx, ty, tw, th);
        ctx.fillStyle = '#4c1d95';
        ctx.font = 'bold 9px monospace';
        ctx.fillText(`${tbl.table_id} (${tbl.row_count}x${tbl.col_count})`, tx + 4, ty + 12);
      }

      for (const cht of slide.charts || []) {
        const cx = ox + (cht.x_ratio ?? 0.5) * cellW;
        const cy = oy + (cht.y_ratio ?? 0.25) * cellH;
        const cw = (cht.w_ratio ?? 0.42) * cellW;
        const ch = (cht.h_ratio ?? 0.5) * cellH;
        ctx.fillStyle = 'rgba(16, 185, 129, 0.14)';
        ctx.fillRect(cx, cy, cw, ch);
        ctx.strokeStyle = '#059669';
        ctx.lineWidth = 1.5;
        ctx.strokeRect(cx, cy, cw, ch);
        ctx.fillStyle = '#065f46';
        ctx.font = 'bold 9px monospace';
        ctx.fillText(`${cht.chart_id}: ${cht.chart_title.slice(0, 24)}`, cx + 4, cy + 12);
      }

      // 5. Text bounding boxes & text preview
      for (const tNode of slide.text_nodes || []) {
        if (tNode.x_ratio === undefined || tNode.y_ratio === undefined) continue;
        const tx = ox + tNode.x_ratio * cellW;
        const ty = oy + tNode.y_ratio * cellH;
        const tw = Math.max(30, (tNode.w_ratio ?? 0.4) * cellW);
        const th = Math.max(14, (tNode.h_ratio ?? 0.06) * cellH);

        ctx.fillStyle = 'rgba(245, 158, 11, 0.14)';
        ctx.fillRect(tx, ty, tw, th);
        ctx.strokeStyle = 'rgba(217, 119, 6, 0.65)';
        ctx.lineWidth = 1;
        ctx.strokeRect(tx, ty, tw, th);

        ctx.fillStyle = '#0f172a';
        ctx.font = tNode.is_bold ? 'bold 9.5px sans-serif' : '9px sans-serif';
        const clipped = (tNode.current_text || '').slice(0, 55);
        ctx.fillText(clipped, tx + 2, ty + Math.min(11, th - 2), tw - 4);
      }

      // 6. Slide markers
      ctx.fillStyle = 'rgba(15, 23, 42, 0.82)';
      ctx.fillRect(ox, oy, 175, 18);
      ctx.fillStyle = '#38bdf8';
      ctx.font = 'bold 10.5px monospace';
      ctx.fillText(`SLIDE ${slide.slide_number} [top-left 0,0]`, ox + 5, oy + 13);

      ctx.fillStyle = 'rgba(15, 23, 42, 0.72)';
      ctx.fillRect(ox, oy + cellH - 15, 145, 15);
      ctx.fillRect(ox + cellW - 150, oy + cellH - 15, 150, 15);
      ctx.fillStyle = '#e2e8f0';
      ctx.font = '9px monospace';
      ctx.fillText(`[bottom-left x:0.05,y:0.70]`, ox + 4, oy + cellH - 4);
      ctx.fillText(`[bottom-right x:0.68,y:0.70]`, ox + cellW - 146, oy + cellH - 4);

      ctx.restore();

      ctx.strokeStyle = '#334155';
      ctx.lineWidth = 1.5;
      ctx.strokeRect(ox, oy, cellW, cellH);
    }

    if (hasUploads) {
      const stripY = headerH + rows * cellH + (rows + 1) * pad;
      ctx.fillStyle = '#1e293b';
      ctx.fillRect(pad, stripY, canvasW - pad * 2, uploadStripH - pad);
      ctx.strokeStyle = '#475569';
      ctx.lineWidth = 1;
      ctx.strokeRect(pad, stripY, canvasW - pad * 2, uploadStripH - pad);

      ctx.fillStyle = '#93c5fd';
      ctx.font = 'bold 11px monospace';
      ctx.fillText(
        `USER UPLOADED IMAGES (${uploadedImages.length}) — Reference by uploaded_image_index (0 = 1st, 1 = 2nd, etc.):`,
        pad + 10,
        stripY + 18
      );

      const maxThumbs = Math.min(6, uploadedImages.length);
      const thumbBoxW = Math.floor((canvasW - pad * 2 - 20) / maxThumbs);
      const thumbBoxH = uploadStripH - pad - 30;

      for (let i = 0; i < maxThumbs; i++) {
        const uImg = uploadedImages[i];
        const tx = pad + 10 + i * thumbBoxW;
        const ty = stripY + 24;

        ctx.fillStyle = '#0f172a';
        ctx.fillRect(tx, ty, thumbBoxW - 10, thumbBoxH);

        const loaded = await loadImageElement(uImg.dataUrl);
        if (loaded) {
          const natW = loaded.naturalWidth || loaded.width || 100;
          const natH = loaded.naturalHeight || loaded.height || 100;
          const ratio = natW / natH;
          const availW = thumbBoxW - 18;
          const availH = thumbBoxH - 22;
          let dw = availW;
          let dh = dw / ratio;
          if (dh > availH) {
            dh = availH;
            dw = dh * ratio;
          }
          ctx.drawImage(
            loaded,
            tx + 4 + (availW - dw) / 2,
            ty + 18 + (availH - dh) / 2,
            dw,
            dh
          );
        }

        ctx.fillStyle = '#38bdf8';
        ctx.font = 'bold 9.5px monospace';
        ctx.fillText(
          `#${i + 1} (index:${i}) ${(uImg.name || '').slice(0, 14)}`,
          tx + 4,
          ty + 12,
          thumbBoxW - 16
        );
      }
    }

    const jpegUrl = canvas.toDataURL('image/jpeg', 0.72);
    const base64 = jpegUrl.split(',')[1] || '';
    if (!base64) return null;

    return {
      mimeType: 'image/jpeg',
      base64,
      slideNumbers: slides.map((s) => s.slide_number),
      uploadedImageCount: uploadedImages.length,
    };
  } catch {
    return null;
  }
}

/**
 * Generates paginated Visual Layout Boards (6 slides per board, up to 4 boards = 24 slides)
 * so Gemini can inspect slides beyond slide 6 across large presentations.
 */
async function renderPaginatedVisualComposites(
  slides: SlideAst[],
  uploadedImages: UploadedReplacementImage[]
): Promise<VisualCompositeSnapshot[]> {
  const boards: VisualCompositeSnapshot[] = [];
  const chunkSize = 6;
  const maxSlides = Math.min(slides.length, 24);
  for (let i = 0; i < maxSlides; i += chunkSize) {
    const slice = slides.slice(i, i + chunkSize);
    const boardIdx = Math.floor(i / chunkSize) + 1;
    const totalBoards = Math.ceil(maxSlides / chunkSize);
    const board = await renderUnifiedVisualComposite(
      slice,
      i === 0 ? uploadedImages : [],
      `VISUAL BOARD ${boardIdx}/${totalBoards}`
    );
    if (board) boards.push(board);
  }
  return boards;
}

function buildReferenceDocsText(referenceDocs?: ReferenceDocumentItem[]): string {
  if (!referenceDocs || referenceDocs.length === 0) return '';
  return referenceDocs
    .map((doc) => `--- SOURCE FILE: ${doc.name} (${doc.type.toUpperCase()}) ---\n${doc.summaryText}`)
    .join('\n\n')
    .slice(0, 40000);
}

function buildLightweightAst(ast: PresentationAst) {
  return {
    file_name: ast.file_name,
    source_format: ast.source_format || 'pptx',
    slide_count: ast.slide_count,
    slides: ast.slides.map((s) => ({
      slide_number: s.slide_number,
      detected_title: s.detected_title,
      background_hex: s.background_hex,
      speaker_notes: s.speaker_notes,
      text_nodes: s.text_nodes.map((t) => ({
        node_id: t.node_id,
        shape_id: t.shape_id,
        placeholder_type: t.placeholder_type,
        current_text: t.current_text,
        bullet_level: t.bullet_level,
        is_bold: t.is_bold,
        x_ratio: t.x_ratio,
        y_ratio: t.y_ratio,
        w_ratio: t.w_ratio,
        h_ratio: t.h_ratio,
      })),
      images: s.images.map((img) => ({
        pic_id: img.pic_id,
        shape_name: img.shape_name,
        descr: img.descr,
        aspect_ratio: img.aspect_ratio,
        x_ratio: img.x_ratio,
        y_ratio: img.y_ratio,
        w_ratio: img.w_ratio,
        h_ratio: img.h_ratio,
      })),
      tables: s.tables.map((tbl) => ({
        table_id: tbl.table_id,
        row_count: tbl.row_count,
        col_count: tbl.col_count,
        cells: tbl.cells,
      })),
      charts: (s.charts || []).map((ch) => ({
        chart_id: ch.chart_id,
        chart_title: ch.chart_title,
        chart_type: ch.chart_type,
        series: ch.series,
      })),
    })),
  };
}

/**
 * Two-stage Batched Generator for large decks (>12 slides, up to 60+)
 */
async function generateLargeDeckPlanInBatches(
  params: GenerateMutationPlanParams,
  targetSlideCount: number,
  isCloneMode: boolean,
  isExpandDeck: boolean
): Promise<{ plan: MutationPlan; modelUsed: string }> {
  const referenceDocsText = buildReferenceDocsText(params.referenceDocs);
  const referenceUrls = params.referenceUrls || [];
  const useGoogleSearch = Boolean(params.useGoogleSearch);

  params.onProgress?.(
    `Stage 1/2: Planning ${targetSlideCount}-slide syllabus & topic progression...`
  );

  const syllabusResp = await fetch('/api/gemini/generate-syllabus', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      ast: buildLightweightAst(params.ast),
      instructionText: params.instructionText,
      targetSlideCount,
      isExpandDeck,
      referenceDocsText,
      referenceUrls,
      useGoogleSearch,
      model: params.model,
    }),
  });

  if (!syllabusResp.ok) {
    const errBody = await syllabusResp.json().catch(() => ({}));
    throw new Error(errBody.error || `Failed to generate deck syllabus (${syllabusResp.status})`);
  }

  const { syllabus, researchBrief, citations, modelUsed } = await syllabusResp.json();
  const syllabusSlides: any[] = Array.isArray(syllabus?.slides) ? syllabus.slides : [];
  if (syllabusSlides.length === 0) {
    throw new Error('Syllabus stage returned zero slides.');
  }

  const batchSize = 10;
  const totalBatches = Math.ceil(syllabusSlides.length / batchSize);
  const allAdditions: SlideAddition[] = [];
  const userRequestsAiImages = EXPLICIT_AI_IMAGE_REQUEST_REGEX.test(params.instructionText || '');

  for (let bIdx = 0; bIdx < totalBatches; bIdx++) {
    const start = bIdx * batchSize;
    const slice = syllabusSlides.slice(start, start + batchSize);
    const startSlide = start + 1;
    const endSlide = Math.min(syllabusSlides.length, start + slice.length);
    params.onProgress?.(
      `Stage 2/2: Generating slide batch ${bIdx + 1}/${totalBatches} (slides ${startSlide}–${endSlide} of ${syllabusSlides.length})...`
    );

    const baseInsertAfter = isExpandDeck ? params.ast.slide_count + start : start;

    const batchResp = await fetch('/api/gemini/generate-slide-batch', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        ast: buildLightweightAst(params.ast),
        topic: syllabus.extracted_topic || params.instructionText,
        syllabusSlice: slice,
        researchBrief,
        isCloneMode,
        baseInsertAfter,
        userRequestsAiImages,
        model: params.model,
      }),
    });

    if (!batchResp.ok) {
      const errBody = await batchResp.json().catch(() => ({}));
      throw new Error(
        errBody.error || `Failed generating slide batch ${bIdx + 1} (${batchResp.status})`
      );
    }

    const batchData = await batchResp.json();
    const additions: SlideAddition[] = Array.isArray(batchData?.slide_additions)
      ? batchData.slide_additions
      : [];

    for (let i = 0; i < additions.length; i++) {
      additions[i].insert_after_slide = isExpandDeck
        ? params.ast.slide_count + start + i
        : start + i;
      allAdditions.push(additions[i]);
    }
  }

  const plan: MutationPlan = {
    transcription_summary: `${
      isCloneMode ? 'Created new' : 'Expanded'
    } ${allAdditions.length}-slide deck on "${syllabus.extracted_topic || params.instructionText}"`,
    explanation_of_changes: `Executed 2-stage syllabus + batched generation across ${totalBatches} batches to synthesize ${allAdditions.length} cohesive slides matching the uploaded template styling.`,
    detected_intent: isCloneMode ? 'clone-style-new-topic' : 'surgical-edit',
    requested_slide_count: allAdditions.length,
    extracted_topic: syllabus.extracted_topic,
    replace_entire_deck: isCloneMode,
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
    slide_additions: allAdditions,
    grounding_citations: citations as GroundingCitation[] | undefined,
  };

  return { plan, modelUsed: modelUsed || params.model };
}

export async function generateSurgicalMutationPlan(
  params: GenerateMutationPlanParams
): Promise<{ plan: MutationPlan; modelUsed: string }> {
  const cloneIntent = detectCloneNewTopicIntent(params.instructionText || '');
  let operationMode: StudioOperationMode = params.operationMode || 'surgical-edit';
  if (operationMode === 'surgical-edit' && cloneIntent.isClone) {
    operationMode = 'clone-style-new-topic';
  }

  const addMatch = (params.instructionText || '').match(EXPLICIT_ADD_SLIDES_COUNT_REGEX);
  const addCount = addMatch ? parseInt(addMatch[1], 10) : undefined;
  const effectiveTargetCount =
    cloneIntent.requestedSlideCount ||
    (operationMode === 'clone-style-new-topic' ? params.targetSlideCount : addCount) ||
    params.targetSlideCount;

  // Use 2-stage syllabus + batched generation whenever generating > 12 slides (New Topic or Expand)
  const shouldUseBatchedGeneration =
    !params.audioData &&
    operationMode !== 'beautify-deck' &&
    typeof effectiveTargetCount === 'number' &&
    effectiveTargetCount > 12 &&
    (operationMode === 'clone-style-new-topic' || Boolean(addCount && addCount > 12) || Boolean(params.isExpandDeck));

  if (shouldUseBatchedGeneration && effectiveTargetCount) {
    return generateLargeDeckPlanInBatches(
      params,
      effectiveTargetCount,
      operationMode === 'clone-style-new-topic',
      operationMode !== 'clone-style-new-topic'
    );
  }

  const useVision = shouldEnableVisualSlideInspection(
    params.instructionText,
    params.uploadedImages,
    operationMode
  );

  let visualCompositeSnapshots: VisualCompositeSnapshot[] = [];
  if (useVision && params.ast.slides.length > 0) {
    params.onProgress?.(
      'Composing visual inspection boards (true slide colors, tables, charts & text zones)...'
    );
    const mentionedSlideNums = new Set<number>();
    const matches = (params.instructionText || '').matchAll(/slide\s*#?\s*(\d+)/gi);
    for (const m of matches) {
      const n = parseInt(m[1], 10);
      if (n >= 1 && n <= params.ast.slides.length) {
        mentionedSlideNums.add(n);
      }
    }

    let candidateSlides: SlideAst[];
    if (mentionedSlideNums.size > 0) {
      candidateSlides = params.ast.slides.filter((s) => mentionedSlideNums.has(s.slide_number));
    } else {
      const slidesWithForegroundPics = params.ast.slides.filter((s) =>
        (s.images || []).some((img) => !(img.descr || '').startsWith('PDF Page '))
      );
      candidateSlides =
        slidesWithForegroundPics.length > 0 &&
        (!params.uploadedImages || params.uploadedImages.length === 0)
          ? slidesWithForegroundPics
          : params.ast.slides;
    }

    visualCompositeSnapshots = await renderPaginatedVisualComposites(
      candidateSlides,
      params.uploadedImages || []
    );
  }

  const response = await fetch('/api/gemini/plan-mutations', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({
      ast: buildLightweightAst(params.ast),
      instructionText: params.instructionText,
      audioData: params.audioData || null,
      uploadedImages: (params.uploadedImages || []).map((img, idx) => ({
        id: img.id,
        index: idx,
        name: img.name,
        mimeType: img.mimeType,
      })),
      visualCompositeSnapshot: visualCompositeSnapshots[0] || null,
      visualCompositeSnapshots,
      operationMode,
      beautifyTheme: params.beautifyTheme || 'auto-harmonize',
      targetSlideCount: effectiveTargetCount,
      referenceDocsText: buildReferenceDocsText(params.referenceDocs),
      referenceUrls: params.referenceUrls || [],
      useGoogleSearch: Boolean(params.useGoogleSearch),
      model: params.model,
    }),
  });

  if (!response.ok) {
    const errBody = await response.json().catch(() => ({}));
    throw new Error(errBody.error || `Failed to generate mutation plan (${response.status})`);
  }

  return response.json();
}

export async function requestAiGeneratedImage(params: {
  kind: 'generate' | 'web_search';
  prompt: string;
  aspectRatio?: string;
}): Promise<{ dataUrl: string; mimeType: string; base64Data: string; modelUsed: string }> {
  const resp = await fetch('/api/gemini/generate-image', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      prompt: params.prompt,
      aspectRatio: params.aspectRatio || '16:9',
      useWebSearch: params.kind === 'web_search',
    }),
  });
  if (!resp.ok) {
    const err = await resp.json().catch(() => ({}));
    throw new Error(err.error || `Image generation failed (${resp.status})`);
  }
  return resp.json();
}

export async function requestVisionOcrForSlideImage(
  imageDataUrl: string,
  slideNumber: number,
  model: SupportedGeminiModel = 'gemini-3.8-flash'
): Promise<VisionOcrSlideResult | null> {
  try {
    const resp = await fetch('/api/gemini/ocr-slide', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ imageDataUrl, slideNumber, model }),
    });
    if (!resp.ok) return null;
    const data = await resp.json();
    return {
      text_blocks: Array.isArray(data.text_blocks) ? data.text_blocks : [],
      diagram_regions: Array.isArray(data.diagram_regions) ? data.diagram_regions : [],
    };
  } catch {
    return null;
  }
}

/**
 * Executes a MutationPlan cleanly with deterministic verification & 1-pass autonomous critic repair
 * if skipped IDs, un-repaired collisions, or slide-count discrepancies remain.
 */
export async function executePlanWithAutonomousVerification(
  session: PptxAstSession,
  plan: MutationPlan,
  options: ApplyMutationsOptions & {
    model?: SupportedGeminiModel;
    originalPrompt?: string;
    onProgress?: (msg: string) => void;
    enableAiRepairPass?: boolean;
  } = {}
): Promise<{
  updatedSession: PptxAstSession;
  diffRecords: DiffChangeRecord[];
  verificationReport: VerificationReport;
}> {
  const resolveAiOrWebImage: NonNullable<ApplyMutationsOptions['resolveAiOrWebImage']> =
    options.resolveAiOrWebImage ||
    (async (req) => {
      options.onProgress?.(`Generating AI visual: "${req.prompt.slice(0, 60)}"...`);
      try {
        const res = await requestAiGeneratedImage({
          kind: req.kind,
          prompt: req.prompt,
          aspectRatio: '16:9',
        });
        return res.dataUrl || null;
      } catch {
        return null;
      }
    });

  const expectedSlideCount = plan.replace_entire_deck
    ? plan.requested_slide_count || plan.slide_additions?.length || undefined
    : undefined;

  const firstPass = await applyMutationsToPptxAst(session, plan, {
    ...options,
    resolveAiOrWebImage,
    expectedSlideCount,
  });

  let currentSession = firstPass.updatedSession;
  const allDiffs: DiffChangeRecord[] = [...firstPass.diffRecords];
  let report = firstPass.verificationReport;

  const hasSkippedTargets =
    report.skipped_node_ids.length > 0 ||
    report.skipped_pic_ids.length > 0 ||
    report.skipped_table_ids.length > 0 ||
    report.skipped_chart_ids.length > 0;
  const missingSlides =
    typeof report.expected_slide_count === 'number' &&
    report.actual_slide_count < report.expected_slide_count;

  if (
    !report.passed &&
    options.enableAiRepairPass !== false &&
    (hasSkippedTargets || missingSlides) &&
    options.originalPrompt
  ) {
    options.onProgress?.(
      'Autonomous Critic: detected skipped IDs or missing slides — issuing targeted repair pass...'
    );
    try {
      const repairResp = await fetch('/api/gemini/repair-plan', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          ast: buildLightweightAst(currentSession.ast),
          verificationReport: report,
          originalPrompt: options.originalPrompt,
          model: options.model || 'gemini-3.8-flash',
        }),
      });
      if (repairResp.ok) {
        const { plan: repairPlan } = await repairResp.json();
        const secondPass = await applyMutationsToPptxAst(currentSession, repairPlan, {
          ...options,
          resolveAiOrWebImage,
          expectedSlideCount: report.expected_slide_count,
        });
        currentSession = secondPass.updatedSession;
        allDiffs.push(
          ...secondPass.diffRecords.map((d) => ({
            ...d,
            summary: `[Auto-Repair] ${d.summary}`,
          }))
        );
        report = {
          ...secondPass.verificationReport,
          repair_passes_run: 1,
          repair_summary: [
            ...report.repair_summary,
            `Executed 1 autonomous critic repair pass (${secondPass.diffRecords.length} fix(es) applied).`,
            ...secondPass.verificationReport.repair_summary,
          ],
        };
      }
    } catch (err) {
      console.warn('Critic repair pass skipped:', err);
    }
  }

  return {
    updatedSession: currentSession,
    diffRecords: allDiffs,
    verificationReport: report,
  };
}
