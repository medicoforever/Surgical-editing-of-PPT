export type SupportedGeminiModel =
  | 'gemini-4-hydrogen'
  | 'gemini-3.8-flash'
  | 'gemini-3.6-flash'
  | 'gemini-3.5-flash-lite';

export interface AIModelConfig {
  id: SupportedGeminiModel;
  label: string;
  badge: string;
  description: string;
}

export const AI_MODELS: AIModelConfig[] = [
  {
    id: 'gemini-4-hydrogen',
    label: 'gemini-4-hydrogen',
    badge: 'Flagship',
    description: 'Next-gen Gemini 4 multimodal AST reasoning & structured slide generation',
  },
  {
    id: 'gemini-3.8-flash',
    label: 'gemini-3.8-flash',
    badge: 'Recommended',
    description: 'High-precision multimodal AST reasoning & audio comprehension',
  },
  {
    id: 'gemini-3.6-flash',
    label: 'gemini-3.6-flash',
    badge: 'Balanced',
    description: 'Balanced slide structure analysis & rapid schema synthesis',
  },
  {
    id: 'gemini-3.5-flash-lite',
    label: 'gemini-3.5-flash-lite',
    badge: 'Ultra-Low Latency',
    description: 'Lightweight high-speed surgical text & table mutations',
  },
];

export interface TextParagraphAst {
  node_id: string; // e.g., "s1_sp2_p0"
  slide_number: number;
  shape_id: string;
  shape_name: string;
  placeholder_type: string | null; // e.g., "title", "subTitle", "body", null
  paragraph_index: number;
  current_text: string;
  bullet_level: number;
  has_bullet: boolean;
  is_bold: boolean;
  is_italic?: boolean;
  font_size_pt: number | null;
  font_family: string | null;
  color_hex?: string | null;
  align?: 'l' | 'ctr' | 'r';
  has_rich_inline?: boolean;
  in_group: boolean;
  x_ratio?: number;
  y_ratio?: number;
  w_ratio?: number;
  h_ratio?: number;
}

export interface ImageNodeAst {
  pic_id: string; // e.g., "s16_pic1"
  slide_number: number;
  shape_id: string;
  shape_name: string;
  descr: string;
  r_embed: string;
  media_path: string; // e.g., "ppt/media/image1.png"
  mime_type: string;
  data_url: string; // base64 preview URL for UI & conditional vision
  x?: number; // left offset in EMUs
  y?: number; // top offset in EMUs
  cx: number; // width in EMUs
  cy: number; // height in EMUs
  x_ratio?: number; // 0.0 to 1.0 relative to slide width
  y_ratio?: number; // 0.0 to 1.0 relative to slide height
  w_ratio?: number; // 0.0 to 1.0 relative to slide width
  h_ratio?: number; // 0.0 to 1.0 relative to slide height
  aspect_ratio: number; // cx / cy
  in_group: boolean;
}

export interface TableCellAst {
  cell_id: string; // e.g., "s3_tbl1_r0_c1"
  slide_number: number;
  table_id: string;
  row_index: number;
  col_index: number;
  current_text: string;
}

export interface TableNodeAst {
  table_id: string; // e.g., "s3_tbl1"
  slide_number: number;
  shape_id: string;
  shape_name: string;
  row_count: number;
  col_count: number;
  x_ratio?: number;
  y_ratio?: number;
  w_ratio?: number;
  h_ratio?: number;
  cells: TableCellAst[];
}

export interface ChartSeriesAst {
  series_index: number;
  name: string;
  categories: string[];
  values: number[];
}

export interface ChartNodeAst {
  chart_id: string; // e.g., "s2_cht1"
  slide_number: number;
  shape_id: string;
  shape_name: string;
  chart_title: string;
  chart_type: string;
  chart_xml_path: string;
  x_ratio?: number;
  y_ratio?: number;
  w_ratio?: number;
  h_ratio?: number;
  series: ChartSeriesAst[];
}

export interface SlideAst {
  slide_number: number; // 1-indexed true presentation order
  slide_id: string; // <p:sldId id="...">
  rel_id: string; // <p:sldId r:id="...">
  xml_path: string; // e.g., "ppt/slides/slide3.xml"
  rels_path: string; // e.g., "ppt/slides/_rels/slide3.xml.rels"
  detected_title: string;
  background_hex?: string;
  background_gradient_hex?: [string, string];
  speaker_notes?: string;
  notes_xml_path?: string;
  text_nodes: TextParagraphAst[];
  images: ImageNodeAst[];
  tables: TableNodeAst[];
  charts: ChartNodeAst[];
}

export interface PresentationAst {
  file_name: string;
  source_format?: 'pptx' | 'pdf' | 'image-pptx';
  original_pdf_name?: string;
  is_image_only?: boolean;
  ocr_applied?: boolean;
  slide_width_emu?: number;
  slide_height_emu?: number;
  slide_count: number;
  total_text_nodes: number;
  total_images: number;
  total_tables: number;
  total_charts?: number;
  total_notes?: number;
  slides: SlideAst[];
}

// Structured Mutation Plan returned by Gemini or manual edits
export interface TextMutation {
  node_id: string; // Can be a paragraph node_id ("s1_sp2_p0") or table cell_id ("s3_tbl1_r0_c1")
  action: 'replace_text' | 'delete_paragraph' | 'set_table_cell';
  new_text?: string;
  bold?: boolean;
}

export interface ParagraphInsertion {
  after_node_id: string;
  text: string;
  bold?: boolean;
}

export interface ImageDeletion {
  pic_id: string;
  reason?: string;
}

export const AI_IMAGE_GENERATION_MODEL = 'gemini-3.1-flash-lite-image';

export type ImageReplacementSource =
  | 'uploaded'
  | 'existing'
  | 'generate'
  | 'web_search';

export type ImagePositionPreset =
  | 'bottom-left'
  | 'bottom-right'
  | 'top-left'
  | 'top-right'
  | 'center'
  | 'left'
  | 'right'
  | 'top-center'
  | 'bottom-center'
  | 'custom';

export interface ImageReplacement {
  pic_id: string;
  slide_number?: number;
  source: ImageReplacementSource;
  uploaded_image_index?: number;
  image_prompt?: string;
  web_query?: string;
  position_preset?: ImagePositionPreset;
  x_ratio?: number;
  y_ratio?: number;
  w_ratio?: number;
  h_ratio?: number;
  scale_factor?: number;
  avoid_text_overlap?: boolean;
}

export interface SlideOperation {
  action: 'delete' | 'duplicate' | 'move';
  slide_number: number;
  target_position?: number;
}

export interface SpeakerNoteMutation {
  slide_number: number;
  notes_text: string;
}

export interface TableStructuralMutation {
  action: 'add_row' | 'delete_row' | 'add_col' | 'delete_col' | 'create_table';
  slide_number: number;
  table_id?: string;
  row_index?: number;
  col_index?: number;
  row_values?: string[];
  col_header?: string;
  col_values?: string[];
  rows?: string[][];
  position_preset?: ImagePositionPreset;
}

export interface ChartMutation {
  chart_id: string;
  slide_number: number;
  chart_title?: string;
  series: Array<{
    series_index: number;
    name?: string;
    categories?: string[];
    values: number[];
  }>;
}

export type BeautifyThemeId =
  | 'auto-harmonize'
  | 'executive-navy'
  | 'modern-minimal'
  | 'academic-royal'
  | 'warm-editorial';

export interface BeautifyThemeOption {
  id: BeautifyThemeId;
  label: string;
  description: string;
  headingFont: string;
  bodyFont: string;
  titleColorHex: string;
  accentColorHex: string;
  bodyColorHex: string;
  slideBgTopHex: string;
  slideBgBottomHex: string;
  cardFillHex: string;
  cardBorderHex: string;
  tableHeaderFillHex: string;
  tableAltRowHex: string;
}

export const BEAUTIFY_THEMES: BeautifyThemeOption[] = [
  {
    id: 'auto-harmonize',
    label: 'Auto-Harmonize Deck',
    description: 'Upgrades cards, accent bars, fonts, lead-ins, tables & spacing with a crisp slate-blue finish',
    headingFont: 'Segoe UI',
    bodyFont: 'Calibri',
    titleColorHex: '0F172A',
    accentColorHex: '2563EB',
    bodyColorHex: '1E293B',
    slideBgTopHex: 'F8FAFC',
    slideBgBottomHex: 'EEF2FF',
    cardFillHex: 'FFFFFF',
    cardBorderHex: 'BFDBFE',
    tableHeaderFillHex: '1E3A8A',
    tableAltRowHex: 'EFF6FF',
  },
  {
    id: 'executive-navy',
    label: 'Executive Navy & Cobalt',
    description: 'Commanding navy headers, cobalt bold lead-ins, elevated cards & crisp slate typography',
    headingFont: 'Segoe UI',
    bodyFont: 'Calibri',
    titleColorHex: '0F172A',
    accentColorHex: '1D4ED8',
    bodyColorHex: '334155',
    slideBgTopHex: 'F1F5F9',
    slideBgBottomHex: 'E0E7FF',
    cardFillHex: 'FFFFFF',
    cardBorderHex: '93C5FD',
    tableHeaderFillHex: '0F172A',
    tableAltRowHex: 'F1F5F9',
  },
  {
    id: 'modern-minimal',
    label: 'Modern Teal & Charcoal',
    description: 'Clean geometric card containers with deep teal accent bars and balanced breathing room',
    headingFont: 'Calibri',
    bodyFont: 'Calibri',
    titleColorHex: '134E4A',
    accentColorHex: '0F766E',
    bodyColorHex: '1E293B',
    slideBgTopHex: 'F8FAFC',
    slideBgBottomHex: 'CCFBF1',
    cardFillHex: 'FFFFFF',
    cardBorderHex: '99F6E4',
    tableHeaderFillHex: '115E59',
    tableAltRowHex: 'F0FDFA',
  },
  {
    id: 'academic-royal',
    label: 'Academic Royal Indigo',
    description: 'Editorial serif headings paired with royal indigo card borders and clinical bullets',
    headingFont: 'Georgia',
    bodyFont: 'Calibri',
    titleColorHex: '1E1B4B',
    accentColorHex: '4338CA',
    bodyColorHex: '1E293B',
    slideBgTopHex: 'F8FAFC',
    slideBgBottomHex: 'E0E7FF',
    cardFillHex: 'FFFFFF',
    cardBorderHex: 'C7D2FE',
    tableHeaderFillHex: '312E81',
    tableAltRowHex: 'EEF2FF',
  },
  {
    id: 'warm-editorial',
    label: 'Warm Espresso & Amber',
    description: 'Refined warm espresso titles with amber accent bars, ivory cards, and clean spacing',
    headingFont: 'Georgia',
    bodyFont: 'Segoe UI',
    titleColorHex: '292524',
    accentColorHex: 'B45309',
    bodyColorHex: '44403C',
    slideBgTopHex: 'FFFBEB',
    slideBgBottomHex: 'FEF3C7',
    cardFillHex: 'FFFFFF',
    cardBorderHex: 'FDE68A',
    tableHeaderFillHex: '78350F',
    tableAltRowHex: 'FFFBEB',
  },
];

export interface SlideCardContent {
  card_title?: string;
  bullets: string[];
}

export interface SlideAddition {
  template_slide_number: number;
  insert_after_slide?: number;
  new_title: string;
  new_bullets: string[];
  secondary_title?: string;
  secondary_bullets?: string[];
  cards?: SlideCardContent[];
  speaker_notes?: string;
  image_action?: 'keep_template' | 'uploaded' | 'remove' | 'generate' | 'web_search';
  image_prompt_or_query?: string;
  uploaded_image_index?: number;
  position_preset?: ImagePositionPreset;
}

export interface VerificationOverflowItem {
  slide_number: number;
  node_id: string;
  shape_name: string;
  estimated_fill_ratio: number;
  auto_adjusted: boolean;
}

export interface VerificationCollisionItem {
  slide_number: number;
  item_a: string;
  item_b: string;
  overlap_ratio: number;
  auto_repaired: boolean;
}

export interface VerificationReport {
  passed: boolean;
  skipped_node_ids: string[];
  skipped_pic_ids: string[];
  skipped_table_ids: string[];
  skipped_chart_ids: string[];
  overflow_warnings: VerificationOverflowItem[];
  box_collisions: VerificationCollisionItem[];
  expected_slide_count?: number;
  actual_slide_count: number;
  repair_passes_run: number;
  repair_summary: string[];
}

export interface GroundingCitation {
  title: string;
  uri: string;
}

export type StudioOperationMode =
  | 'surgical-edit'
  | 'beautify-deck'
  | 'clone-style-new-topic';

export interface MutationPlan {
  transcription_summary: string;
  explanation_of_changes: string;
  detected_intent?: StudioOperationMode;
  requested_slide_count?: number;
  extracted_topic?: string;
  beautify_presentation?: boolean;
  beautify_theme?: BeautifyThemeId;
  replace_entire_deck?: boolean;
  text_mutations: TextMutation[];
  paragraph_insertions: ParagraphInsertion[];
  image_deletions: ImageDeletion[];
  image_replacements: ImageReplacement[];
  slide_operations: SlideOperation[];
  slide_additions?: SlideAddition[];
  speaker_note_mutations?: SpeakerNoteMutation[];
  table_structural_mutations?: TableStructuralMutation[];
  chart_mutations?: ChartMutation[];
  grounding_citations?: GroundingCitation[];
  verification_report?: VerificationReport;
}

export interface DiffChangeRecord {
  id: string;
  type:
    | 'replace_text'
    | 'delete_paragraph'
    | 'insert_paragraph'
    | 'set_table_cell'
    | 'delete_image'
    | 'replace_image'
    | 'slide_operation'
    | 'add_slide'
    | 'beautify_slide'
    | 'speaker_notes'
    | 'table_structure'
    | 'update_chart'
    | 'ai_generate_image'
    | 'critic_repair';
  slide_number: number;
  target_id: string;
  before_value?: string;
  after_value?: string;
  before_image_url?: string;
  after_image_url?: string;
  summary: string;
}

export interface EditHistoryBatch {
  batch_id: string;
  timestamp: string;
  model_used: string;
  user_instruction: string;
  transcription_summary: string;
  explanation_of_changes: string;
  changes: DiffChangeRecord[];
  verification_report?: VerificationReport;
  grounding_citations?: GroundingCitation[];
}

export interface UploadedReplacementImage {
  id: string;
  name: string;
  mimeType: string;
  dataUrl: string;
  base64Data: string;
}

export interface ReferenceDocumentItem {
  id: string;
  name: string;
  type: 'pdf' | 'docx' | 'csv' | 'xlsx' | 'text';
  summaryText: string;
  charCount: number;
}

export interface CloneNewTopicIntentResult {
  isClone: boolean;
  requestedSlideCount?: number;
  extractedTopic?: string;
}

export function detectCloneNewTopicIntent(instructionText: string): CloneNewTopicIntentResult {
  if (!instructionText) return { isClone: false };
  const text = instructionText.trim();

  const isAddSlideToExisting = /\b(?:add|append|insert)\s+\d+\s+slides?\b/i.test(text);

  const countMatch =
    text.match(/\b(?:create|make|generate|produce|build|give\s+me|write)\s+(\d{1,3})\s+slides?\b/i) ||
    text.match(/\b(\d{1,3})\s+slides?\s+(?:on|about|of|for)\b/i) ||
    text.match(/\bin\s+(\d{1,3})\s+slides?\b/i);

  let requestedSlideCount: number | undefined;
  if (countMatch && !isAddSlideToExisting) {
    const parsed = parseInt(countMatch[1], 10);
    if (!isNaN(parsed) && parsed > 0) {
      requestedSlideCount = Math.min(60, parsed);
    }
  }

  let extractedTopic: string | undefined;

  const parenMatch = text.match(/\((?:new\s+topic:\s*|topic:\s*)?([^)]+)\)/i);
  if (parenMatch && parenMatch[1].trim().length > 2) {
    extractedTopic = parenMatch[1].replace(/^(?:new\s+topic\s*(?:is|:)?|topic\s*(?:is|:)?)\s*/i, '').trim();
  }

  if (!extractedTopic) {
    const topicMatch =
      text.match(/\b(?:create|make|generate|produce|build|give\s+me|write)\s+(?:\d{1,3}\s+slides?\s+(?:of|on|about|for)?\s*|(?:a\s+)?(?:new\s+)?(?:presentation|deck|ppt|slideshow)\s+(?:on|about|of|for)\s+)([\s\S]+)/i) ||
      text.match(/\b(?:new|another|different)\s+topic\s*(?:[-:–—]\s*|\s+is\s+|\s+on\s+)([\s\S]+)/i) ||
      text.match(/\buse\s+(?:this|the)\s+(?:deck|presentation|ppt)(?:'s)?\s+(?:design|style|layout|template)\s+(?:to\s+)?(?:teach|present|explain|cover|create)\b[\s\S]*?\b(?:about|on|for)\s+([\s\S]+)/i);

    if (topicMatch) {
      extractedTopic = (topicMatch[1] || topicMatch[2] || '').replace(/[()]/g, '').trim();
    }
  }

  if (extractedTopic) {
    extractedTopic = extractedTopic
      .replace(/\s+in\s+(?:the\s+)?(?:same|uploaded|this)\s+(?:style|format|layout)\b.*/i, '')
      .replace(/^[-:–—\s]+/, '')
      .trim();
  }

  const isClone =
    (/\b(?:create|make|generate|produce|build|give\s+me|write)\s+\d{1,3}\s+slides?\b/i.test(text) && !isAddSlideToExisting) ||
    (/\b\d{1,3}\s+slides?\s+(?:of|on|about|for)\b/i.test(text) && !isAddSlideToExisting) ||
    /\b(?:create|make|generate|produce|build)\s+(?:a\s+)?(?:new\s+)?(?:presentation|deck|ppt|slideshow)\b/i.test(text) ||
    /\b(?:create|make|generate|switch|change)\b.*\b(?:another|new|different)\s+topic\b/i.test(text) ||
    /\bnew topic in (?:the )?(?:same|uploaded|this)\s+(?:style|layout|format)\b/i.test(text) ||
    /\b(?:different|another|new)\s+topic\b.*\b(?:same\s+style|uploaded\s+ppt)\b/i.test(text) ||
    /\b(?:switch|change|replace)\s+(?:the\s+)?(?:topic|presentation|deck|all\s+slides)\b/i.test(text) ||
    /\b(?:replace|overwrite)\s+(?:entire|all|whole)\s+(?:deck|presentation|slides)\b/i.test(text) ||
    /\buse\s+(?:this|the)\s+(?:deck|presentation|ppt)(?:'s)?\s+(?:design|style|layout|template)\s+to\b/i.test(text);

  return {
    isClone,
    requestedSlideCount,
    extractedTopic,
  };
}
