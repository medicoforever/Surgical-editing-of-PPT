import 'dotenv/config';
import express from 'express';
import path from 'path';
import { fileURLToPath } from 'url';
import { createServer as createViteServer } from 'vite';
import { GoogleGenAI, ThinkingLevel, Type } from '@google/genai';
import {
  AI_IMAGE_GENERATION_MODEL,
  GroundingCitation,
  detectCloneNewTopicIntent,
} from './src/types/pptxAst';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

function resolveServerApiKeys(): string[] {
  const rawCandidates = [
    process.env.GEMINI_API_KEY,
    process.env.API_KEY,
    process.env.GOOGLE_API_KEY,
  ];
  const seen = new Set<string>();
  const valid: string[] = [];
  for (const val of rawCandidates) {
    const cleaned = (val || '')
      .trim()
      .replace(/^["']|["']$/g, '')
      .trim();
    if (
      cleaned &&
      !/\s/.test(cleaned) &&
      !/^(MY_GEMINI_API_KEY|YOUR_.*|PLACEHOLDER.*|changeme|null|undefined|test)$/i.test(cleaned) &&
      !seen.has(cleaned)
    ) {
      seen.add(cleaned);
      valid.push(cleaned);
    }
  }
  return valid;
}

function getGenAIClient(apiKey: string): GoogleGenAI {
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

function getCandidateModels(model: string): string[] {
  const sdkModelMap: Record<string, string[]> = {
    'gemini-4-hydrogen': [
      'gemini-4-hydrogen',
      'gemini-3.8-flash',
      'gemini-3.6-flash',
      'gemini-3.1-flash-lite',
    ],
    'gemini-3.8-flash': ['gemini-3.8-flash', 'gemini-3.6-flash', 'gemini-3.1-flash-lite'],
    'gemini-3.6-flash': ['gemini-3.6-flash', 'gemini-3.8-flash', 'gemini-3.1-flash-lite'],
    'gemini-3.5-flash-lite': [
      'gemini-3.5-flash-lite',
      'gemini-3.1-flash-lite',
      'gemini-3.6-flash',
    ],
  };
  return sdkModelMap[model] || [model, 'gemini-3.6-flash', 'gemini-3.1-flash-lite'];
}

async function runGeminiCallWithFallback(
  apiKeys: string[],
  candidateModels: string[],
  callFactory: (ai: GoogleGenAI, candidateModel: string) => Promise<any>,
  timeoutMs = 110000
): Promise<{ response: any; modelUsed: string; apiKeyUsed: string }> {
  let lastError: any = null;

  for (const apiKey of apiKeys) {
    const ai = getGenAIClient(apiKey);
    let keyInvalid = false;

    for (let mIdx = 0; mIdx < candidateModels.length; mIdx++) {
      const candidateModel = candidateModels[mIdx];
      try {
        const response = await Promise.race([
          callFactory(ai, candidateModel),
          new Promise((_, reject) =>
            setTimeout(
              () => reject(new Error(`Model ${candidateModel} timed out after ${Math.round(timeoutMs / 1000)}s`)),
              timeoutMs
            )
          ),
        ]);
        return { response, modelUsed: candidateModel, apiKeyUsed: apiKey };
      } catch (err: any) {
        lastError = err;
        const msg = String(err?.message || err || '');
        if (
          msg.includes('API_KEY_INVALID') ||
          msg.includes('API key not valid') ||
          msg.includes('API key expired')
        ) {
          keyInvalid = true;
          break;
        }
        console.info(`Model ${candidateModel} fallback triggered:`, msg.slice(0, 220));
        if (
          mIdx < candidateModels.length - 1 &&
          (err?.status === 'RESOURCE_EXHAUSTED' ||
            msg.includes('429') ||
            msg.includes('RESOURCE_EXHAUSTED'))
        ) {
          await new Promise((r) => setTimeout(r, 1200));
        }
      }
    }

    if (!keyInvalid) {
      break;
    }
  }

  throw lastError || new Error('Gemini API call failed');
}

function sendGeminiErrorResponse(res: express.Response, err: any) {
  const errStr = String(err?.message || err || '');
  const isInvalidApiKey =
    errStr.includes('API_KEY_INVALID') ||
    errStr.includes('API key not valid') ||
    errStr.includes('API key expired');
  const isQuotaExceeded =
    err?.status === 'RESOURCE_EXHAUSTED' ||
    errStr.includes('429') ||
    errStr.includes('Quota exceeded') ||
    errStr.includes('RESOURCE_EXHAUSTED');

  if (isInvalidApiKey) {
    res.status(503).json({
      error:
        'The server GEMINI_API_KEY is not active yet. Visitors never need to enter an API key — the app owner can set a valid Free Tier GEMINI_API_KEY once in AI Studio Settings > Secrets. Meanwhile, PDF-to-PPTX conversion and Beautify Existing PPT work immediately without an API key.',
    });
    return;
  }

  if (isQuotaExceeded) {
    res.status(429).json({
      error:
        'The server AI service is temporarily rate-limited (429 Resource Exhausted). Please wait a moment and try again, or switch models in the selector above.',
    });
    return;
  }

  res.status(500).json({
    error:
      err?.message ||
      'Failed to generate presentation modifications from the AI service. Please try again.',
  });
}

function buildBuiltInBeautifyPlan(slideCount: number, beautifyTheme: string) {
  const themeId = beautifyTheme || 'auto-harmonize';
  return {
    transcription_summary: `Beautified ${slideCount} slide(s) using the "${themeId}" visual design system.`,
    explanation_of_changes:
      'Applied harmonious gradient backgrounds, slide accent bars, rounded card containers, bold lead-in typography hierarchy, styled tables, and non-overlapping spacing across all slides.',
    detected_intent: 'beautify-deck',
    beautify_presentation: true,
    beautify_theme: themeId,
    replace_entire_deck: false,
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
    slide_additions: [],
    speaker_note_mutations: [],
    table_structural_mutations: [],
    chart_mutations: [],
  };
}

function getOrdinalLabel(oneBasedIndex: number): string {
  const mod10 = oneBasedIndex % 10;
  const mod100 = oneBasedIndex % 100;
  if (mod10 === 1 && mod100 !== 11) return `${oneBasedIndex}st`;
  if (mod10 === 2 && mod100 !== 12) return `${oneBasedIndex}nd`;
  if (mod10 === 3 && mod100 !== 13) return `${oneBasedIndex}rd`;
  return `${oneBasedIndex}th`;
}

const SLIDE_ADDITION_SCHEMA = {
  type: Type.OBJECT,
  properties: {
    template_slide_number: {
      type: Type.INTEGER,
      description:
        '1-indexed slide number from the uploaded presentation whose exact layout, theme, and styling should be cloned. Rotate across different content slides (e.g. 2, 3, 4...) so added slides mirror the full visual variety of the uploaded presentation.',
    },
    insert_after_slide: {
      type: Type.INTEGER,
      description: '1-indexed slide number after which this slide should be placed.',
    },
    new_title: {
      type: Type.STRING,
      description:
        'Title for the slide, matching the exact capitalization style (e.g. ALL CAPS vs Title Case) and phrasing style of the uploaded presentation.',
    },
    new_bullets: {
      type: Type.ARRAY,
      items: { type: Type.STRING },
      description:
        'Array of bullet points / paragraphs for the primary body or left card/column. Supports inline markdown (**bold**, *italic*, ^sup^, ~sub~, [label](https://url)).',
    },
    secondary_title: {
      type: Type.STRING,
      description:
        'Optional subheading for the second card/column when the cloned template slide has a 2-column or multi-card layout.',
    },
    secondary_bullets: {
      type: Type.ARRAY,
      items: { type: Type.STRING },
      description:
        'Optional array of bullet points for the second card/column when the cloned template slide has a 2-column or multi-card layout.',
    },
    cards: {
      type: Type.ARRAY,
      description:
        'Optional array of 2 to 4 structured card/box objects for multi-card/box template layouts. Each entry has card_title (string) and bullets (array of strings).',
      items: {
        type: Type.OBJECT,
        properties: {
          card_title: { type: Type.STRING },
          bullets: {
            type: Type.ARRAY,
            items: { type: Type.STRING },
          },
        },
        required: ['bullets'],
      },
    },
    speaker_notes: {
      type: Type.STRING,
      description:
        'Optional concise presenter speaking notes (2-4 sentences) aligned to this slide.',
    },
    image_action: {
      type: Type.STRING,
      description:
        'Must be one of: "uploaded" (when user uploaded an image for this slide), "generate" (ONLY if user explicitly requested AI-generated visual/diagram), "web_search" (ONLY if user explicitly requested a web photo/visual), "remove" (default when no image is requested), or "keep_template".',
    },
    image_prompt_or_query: {
      type: Type.STRING,
      description:
        'Detailed visual prompt or search query when image_action is "generate" or "web_search".',
    },
    uploaded_image_index: {
      type: Type.INTEGER,
      description:
        '0-based index into uploaded images when image_action is "uploaded" (0 = 1st uploaded image, etc.).',
    },
    position_preset: {
      type: Type.STRING,
      description:
        'Optional placement preset if image_action is "uploaded", "generate", or "web_search": e.g. "bottom-left", "bottom-right", "top-right".',
    },
  },
  required: ['template_slide_number', 'insert_after_slide', 'new_title', 'new_bullets'],
};

const MUTATION_PLAN_SCHEMA = {
  type: Type.OBJECT,
  properties: {
    transcription_summary: {
      type: Type.STRING,
      description:
        'Concise summary of the user request (including transcription if voice audio was provided).',
    },
    explanation_of_changes: {
      type: Type.STRING,
      description:
        'Clear plain-English summary of the exact changes applied to the presentation.',
    },
    detected_intent: {
      type: Type.STRING,
      description:
        'Must be one of: "surgical-edit", "beautify-deck", or "clone-style-new-topic".',
    },
    requested_slide_count: {
      type: Type.INTEGER,
      description:
        'Optional integer if user explicitly asked for N slides (e.g. 20 slides, 30 slides).',
    },
    extracted_topic: {
      type: Type.STRING,
      description: 'Clean topic string extracted when creating or expanding a deck.',
    },
    beautify_presentation: {
      type: Type.BOOLEAN,
      description:
        'Set to true when the user requests to beautify/polish the existing presentation visually and structurally while keeping the exact same slide count and core slide content.',
    },
    beautify_theme: {
      type: Type.STRING,
      description:
        'Optional beautify theme ID: "auto-harmonize", "executive-navy", "modern-minimal", "academic-royal", or "warm-editorial".',
    },
    replace_entire_deck: {
      type: Type.BOOLEAN,
      description:
        'Set to true ONLY when the user wants to create a brand-new presentation on a different topic or from their provided text content using the uploaded PPT purely as a style/layout template.',
    },
    text_mutations: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          node_id: {
            type: Type.STRING,
            description:
              'Exact node_id (e.g. "s1_sp2_p0") or table cell_id (e.g. "s3_tbl1_r1_c1") from the PresentationAst.',
          },
          action: {
            type: Type.STRING,
            description:
              'Must be one of: "replace_text", "delete_paragraph", or "set_table_cell".',
          },
          new_text: {
            type: Type.STRING,
            description:
              'New text content when action is replace_text or set_table_cell. Supports inline **bold**, *italic*, ^sup^, ~sub~, and [label](https://url).',
          },
          bold: {
            type: Type.BOOLEAN,
            description: 'Optional boolean to force bold formatting on the updated text.',
          },
        },
        required: ['node_id', 'action'],
      },
    },
    paragraph_insertions: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          after_node_id: {
            type: Type.STRING,
            description:
              'Exact paragraph node_id (e.g. "s1_sp2_p1") after which the new paragraph/bullet should be cloned and inserted.',
          },
          text: {
            type: Type.STRING,
            description: 'Text content of the newly inserted paragraph.',
          },
          bold: {
            type: Type.BOOLEAN,
            description: 'Optional boolean to bold the new paragraph.',
          },
        },
        required: ['after_node_id', 'text'],
      },
    },
    image_deletions: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          pic_id: {
            type: Type.STRING,
            description: 'Exact pic_id (e.g. "s4_pic1") to remove from the slide.',
          },
          reason: {
            type: Type.STRING,
            description: 'Reason for deleting this image.',
          },
        },
        required: ['pic_id'],
      },
    },
    image_replacements: {
      type: Type.ARRAY,
      description:
        'Places/replaces user-uploaded images ("uploaded"), moves/resizes existing slide images ("existing"), or generates/searches an image ("generate" | "web_search" ONLY when explicitly asked by the user).',
      items: {
        type: Type.OBJECT,
        properties: {
          pic_id: {
            type: Type.STRING,
            description:
              'Exact pic_id (e.g. "s1_pic1") from the slide AST, or "s{N}_pic1" if inserting an image on Slide N.',
          },
          slide_number: {
            type: Type.INTEGER,
            description:
              '1-indexed slide number where the image should be placed, replaced, moved, or resized.',
          },
          source: {
            type: Type.STRING,
            description:
              'Must be one of: "uploaded", "existing", "generate", or "web_search". Use "generate"/"web_search" ONLY if user explicitly asked to generate or search for an image.',
          },
          uploaded_image_index: {
            type: Type.INTEGER,
            description:
              '0-based index into uploaded images when source is "uploaded".',
          },
          image_prompt: {
            type: Type.STRING,
            description: 'Prompt for AI image generation when source is "generate".',
          },
          web_query: {
            type: Type.STRING,
            description: 'Search query when source is "web_search".',
          },
          position_preset: {
            type: Type.STRING,
            description:
              'Target placement region on the slide: "bottom-left", "bottom-right", "top-left", "top-right", "center", "left", "right", "bottom-center", "top-center", or "custom".',
          },
          x_ratio: { type: Type.NUMBER },
          y_ratio: { type: Type.NUMBER },
          w_ratio: { type: Type.NUMBER },
          h_ratio: { type: Type.NUMBER },
          scale_factor: { type: Type.NUMBER },
          avoid_text_overlap: { type: Type.BOOLEAN },
        },
        required: ['pic_id', 'source'],
      },
    },
    slide_operations: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          action: {
            type: Type.STRING,
            description: 'Must be one of: "delete", "duplicate", or "move".',
          },
          slide_number: { type: Type.INTEGER },
          target_position: { type: Type.INTEGER },
        },
        required: ['action', 'slide_number'],
      },
    },
    slide_additions: {
      type: Type.ARRAY,
      items: SLIDE_ADDITION_SCHEMA,
    },
    speaker_note_mutations: {
      type: Type.ARRAY,
      description: 'Add or update presenter speaker notes (<p:notes>) on specific slides.',
      items: {
        type: Type.OBJECT,
        properties: {
          slide_number: { type: Type.INTEGER },
          notes_text: { type: Type.STRING },
        },
        required: ['slide_number', 'notes_text'],
      },
    },
    table_structural_mutations: {
      type: Type.ARRAY,
      description:
        'Add/delete rows or columns on existing <a:tbl> tables, or create a brand-new table on a slide.',
      items: {
        type: Type.OBJECT,
        properties: {
          action: {
            type: Type.STRING,
            description:
              'Must be "add_row", "delete_row", "add_col", "delete_col", or "create_table".',
          },
          slide_number: { type: Type.INTEGER },
          table_id: { type: Type.STRING },
          row_index: { type: Type.INTEGER },
          col_index: { type: Type.INTEGER },
          row_values: { type: Type.ARRAY, items: { type: Type.STRING } },
          col_header: { type: Type.STRING },
          col_values: { type: Type.ARRAY, items: { type: Type.STRING } },
          rows: {
            type: Type.ARRAY,
            items: { type: Type.ARRAY, items: { type: Type.STRING } },
          },
          position_preset: { type: Type.STRING },
        },
        required: ['action', 'slide_number'],
      },
    },
    chart_mutations: {
      type: Type.ARRAY,
      description: 'Update embedded native DrawingML chart titles, category labels, and data values.',
      items: {
        type: Type.OBJECT,
        properties: {
          chart_id: { type: Type.STRING },
          slide_number: { type: Type.INTEGER },
          chart_title: { type: Type.STRING },
          series: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                series_index: { type: Type.INTEGER },
                name: { type: Type.STRING },
                categories: { type: Type.ARRAY, items: { type: Type.STRING } },
                values: { type: Type.ARRAY, items: { type: Type.NUMBER } },
              },
              required: ['series_index', 'values'],
            },
          },
        },
        required: ['chart_id', 'slide_number', 'series'],
      },
    },
  },
  required: [
    'transcription_summary',
    'explanation_of_changes',
    'text_mutations',
    'paragraph_insertions',
    'image_deletions',
    'image_replacements',
    'slide_operations',
    'slide_additions',
  ],
};

function buildAuthorStyleFingerprint(ast: any, isNewTopicMode = false): string {
  const slides: any[] = ast?.slides || [];
  if (slides.length === 0) return 'Standard presentation style.';

  let upperCaseTitles = 0;
  let totalTitles = 0;
  let boldColonBullets = 0;
  let totalBullets = 0;
  let twoColumnSlidesCount = 0;
  const sampleTitles: string[] = [];
  const sampleBullets: string[] = [];

  for (const s of slides) {
    const tTitle = String(s.detected_title || '').trim();
    if (tTitle) {
      totalTitles++;
      if (sampleTitles.length < 4 && !isNewTopicMode) sampleTitles.push(tTitle);
      const letters = tTitle.replace(/[^a-zA-Z]/g, '');
      if (letters.length >= 4 && letters === letters.toUpperCase()) {
        upperCaseTitles++;
      }
    }
    const tNodes: any[] = s.text_nodes || [];
    const hasLeft = tNodes.some((n) => typeof n.x_ratio === 'number' && n.x_ratio < 0.42);
    const hasRight = tNodes.some((n) => typeof n.x_ratio === 'number' && n.x_ratio >= 0.46);
    if (hasLeft && hasRight) {
      twoColumnSlidesCount++;
    }
    for (const n of tNodes) {
      const txt = String(n.current_text || '').trim();
      if (!txt || txt === tTitle) continue;
      totalBullets++;
      if (sampleBullets.length < 6 && txt.length > 15 && !isNewTopicMode) {
        sampleBullets.push(txt.slice(0, 110));
      }
      if (/^(\*\*[^*]+\*\*|[A-Z][A-Za-z0-9 /()-]{2,28}:)/.test(txt)) {
        boldColonBullets++;
      }
    }
  }

  const isAllCapsTitleStyle = totalTitles > 0 && upperCaseTitles / totalTitles >= 0.5;
  const usesLeadInColonStyle = totalBullets > 0 && boldColonBullets / totalBullets >= 0.25;
  const avgBulletsPerSlide =
    slides.length > 0 ? Math.max(3, Math.round(totalBullets / slides.length)) : 4;
  const hasTwoColumnLayouts = twoColumnSlidesCount > 0;

  const rules = [
    `- Title Casing Style: ${
      isAllCapsTitleStyle
        ? 'ALL CAPS (UPPERCASE) titles — write every slide title in ALL CAPS'
        : 'Title Case / Sentence Case'
    }`,
    `- Bullet Writing Pattern: ${
      usesLeadInColonStyle
        ? 'Uses "**Bold Key Term:** concise technical explanation" lead-in style'
        : 'Uses direct, structured technical bullet points matching sample phrasing density'
    }`,
    `- Average Points per Slide: ~${avgBulletsPerSlide} points per slide`,
    `- Layout Architecture: ${
      hasTwoColumnLayouts
        ? `${twoColumnSlidesCount}/${slides.length} slides use a 2-Column / Dual-Card layout (populate BOTH "new_bullets" for the Left Card AND "secondary_title" + "secondary_bullets" for the Right Card!)`
        : 'Single-column / structured body card layout'
    }`,
  ];

  if (!isNewTopicMode && sampleTitles.length > 0) {
    rules.push(`- Sample Original Titles: ${sampleTitles.map((t) => `"${t}"`).join(' | ')}`);
  }
  if (!isNewTopicMode && sampleBullets.length > 0) {
    rules.push(
      `- Sample Original Bullet Phrasing: ${sampleBullets
        .slice(0, 3)
        .map((b) => `"${b}"`)
        .join(' ; ')}`
    );
  }

  return rules.join('\n');
}

function buildCompactAst(
  ast: any,
  uploadedImagesCount: number,
  options: { isCloneMode?: boolean; isBeautifyMode?: boolean } = {}
) {
  const { isCloneMode = false, isBeautifyMode = false } = options;
  const round2 = (n: any) =>
    typeof n === 'number' && Number.isFinite(n) ? Math.round(n * 100) / 100 : undefined;

  return {
    file_name: isCloneMode ? 'sample_presentation_template.pptx' : ast.file_name,
    source_format: ast.source_format || 'pptx',
    slide_count: ast.slide_count,
    slides: (ast.slides || []).map((s: any) => {
      const nonBgImages = (s.images || []).filter(
        (img: any) =>
          !String(img.descr || '').startsWith('PDF Page ') &&
          !String(img.descr || '').includes('Image Backdrop') &&
          !((img.w_ratio ?? 0) >= 0.85 && (img.h_ratio ?? 0) >= 0.85)
      );
      const textNodes: any[] = s.text_nodes || [];
      const uniqueShapeIds = new Set(textNodes.map((t: any) => t.shape_id).filter(Boolean));
      const hasLeftCol = textNodes.some(
        (t: any) => typeof t.x_ratio === 'number' && t.x_ratio < 0.42
      );
      const hasRightCol = textNodes.some(
        (t: any) => typeof t.x_ratio === 'number' && t.x_ratio >= 0.46
      );

      if (isCloneMode) {
        return {
          slide_number: s.slide_number,
          visual_box_count: uniqueShapeIds.size,
          layout_columns: hasLeftCol && hasRightCol ? 2 : 1,
          table_count: (s.tables || []).length,
          chart_count: (s.charts || []).length,
          image_slot_count: nonBgImages.length,
          detected_title: `[Slide ${s.slide_number} Layout Template (${uniqueShapeIds.size} box(es)${
            hasLeftCol && hasRightCol ? ', 2-column' : ''
          }${(s.tables || []).length ? `, ${(s.tables || []).length} table` : ''})]`,
        };
      }

      if (isBeautifyMode) {
        return {
          slide_number: s.slide_number,
          detected_title: s.detected_title,
          text_nodes: textNodes.map((t: any) => ({
            node_id: t.node_id,
            current_text: t.current_text,
            is_bold: t.is_bold,
          })),
          ...((s.tables || []).length > 0
            ? {
                tables: (s.tables || []).map((tbl: any) => ({
                  table_id: tbl.table_id,
                  cells: (tbl.cells || []).map((c: any) => ({
                    cell_id: c.cell_id,
                    current_text: c.current_text,
                  })),
                })),
              }
            : {}),
        };
      }

      return {
        slide_number: s.slide_number,
        visual_box_count: uniqueShapeIds.size,
        table_count: (s.tables || []).length,
        chart_count: (s.charts || []).length,
        detected_title: s.detected_title,
        ...(s.background_hex ? { background_hex: s.background_hex } : {}),
        ...(s.speaker_notes ? { speaker_notes: s.speaker_notes } : {}),
        text_nodes: textNodes.map((t: any) => ({
          node_id: t.node_id,
          shape_id: t.shape_id,
          placeholder_type: t.placeholder_type,
          current_text: t.current_text,
          bullet_level: t.bullet_level,
          is_bold: t.is_bold,
          x_ratio: round2(t.x_ratio),
          y_ratio: round2(t.y_ratio),
          w_ratio: round2(t.w_ratio),
          h_ratio: round2(t.h_ratio),
        })),
        images:
          nonBgImages.length > 0
            ? nonBgImages.map((img: any) => ({
                pic_id: img.pic_id,
                shape_name: img.shape_name,
                descr: img.descr,
                aspect_ratio: round2(img.aspect_ratio),
                x_ratio: round2(img.x_ratio),
                y_ratio: round2(img.y_ratio),
                w_ratio: round2(img.w_ratio),
                h_ratio: round2(img.h_ratio),
              }))
            : uploadedImagesCount > 0
              ? [
                  {
                    pic_id: `s${s.slide_number}_pic1`,
                    shape_name: `Available Image Slot on Slide ${s.slide_number}`,
                    descr:
                      'Empty image slot — target this pic_id in image_replacements ONLY if the user asks to insert an image on this slide',
                    aspect_ratio: 1.25,
                  },
                ]
              : [],
        ...((s.tables || []).length > 0
          ? {
              tables: (s.tables || []).map((tbl: any) => ({
                table_id: tbl.table_id,
                row_count: tbl.row_count,
                col_count: tbl.col_count,
                cells: (tbl.cells || []).map((c: any) => ({
                  cell_id: c.cell_id,
                  row_index: c.row_index,
                  col_index: c.col_index,
                  current_text: c.current_text,
                })),
              })),
            }
          : {}),
        ...((s.charts || []).length > 0
          ? {
              charts: (s.charts || []).map((ch: any) => ({
                chart_id: ch.chart_id,
                chart_title: ch.chart_title,
                chart_type: ch.chart_type,
                series: ch.series,
              })),
            }
          : {}),
      };
    }),
  };
}

/**
 * Step 1 Research Grounding Call:
 * Uses built-in tools (`googleSearch` and/or `urlContext`) WITHOUT `responseSchema` or `responseMimeType`
 * (per Gemini SDK rules), returning a concise technical research brief and verified source citations.
 */
async function runResearchGroundingStep(
  apiKeys: string[],
  candidateModels: string[],
  topicOrPrompt: string,
  referenceUrls: string[] = [],
  useGoogleSearch = false,
  referenceDocsText = ''
): Promise<{ briefText: string; citations: GroundingCitation[] }> {
  const cleanUrls = referenceUrls
    .map((u) => u.trim())
    .filter((u) => /^https?:\/\//i.test(u))
    .slice(0, 20);
  const trimmedDocs = (referenceDocsText || '').trim().slice(0, 40000);

  if (!useGoogleSearch && cleanUrls.length === 0 && !trimmedDocs) {
    return { briefText: '', citations: [] };
  }

  // If ONLY local uploaded reference text was provided (no web search, no URLs), return directly without an extra API hop
  if (!useGoogleSearch && cleanUrls.length === 0 && trimmedDocs) {
    return {
      briefText: `UPLOADED REFERENCE DOCUMENT FACTS:\n${trimmedDocs}`,
      citations: [],
    };
  }

  const tools: any[] = [];
  if (useGoogleSearch) {
    tools.push({ googleSearch: {} });
  }
  if (cleanUrls.length > 0) {
    tools.push({ urlContext: {} });
  }

  const researchPrompt = [
    `Gather accurate, up-to-date facts, quantitative metrics, guidelines, and key technical concepts for the following presentation topic/instruction:`,
    `TOPIC / PROMPT: ${topicOrPrompt}`,
    cleanUrls.length > 0
      ? `\nSOURCE URLS TO INSPECT:\n${cleanUrls.map((u) => `- ${u}`).join('\n')}`
      : '',
    trimmedDocs
      ? `\nUPLOADED REFERENCE MATERIAL EXCERPTS:\n${trimmedDocs.slice(0, 16000)}`
      : '',
    `\nReturn a concise, well-structured Markdown research brief organized by subtopic with concrete facts, figures, clinical/technical criteria, and terminology.`,
  ]
    .filter(Boolean)
    .join('\n');

  try {
    const { response } = await runGeminiCallWithFallback(
      apiKeys,
      candidateModels,
      (ai, candidateModel) =>
        ai.models.generateContent({
          model: candidateModel,
          contents: researchPrompt,
          config: {
            tools,
            maxOutputTokens: 8192,
          },
        }),
      75000
    );

    const briefParts: string[] = [];
    if (response?.text) {
      briefParts.push(response.text.trim());
    }
    if (trimmedDocs) {
      briefParts.push(`UPLOADED REFERENCE DOCUMENT FACTS:\n${trimmedDocs.slice(0, 20000)}`);
    }

    const citations: GroundingCitation[] = [];
    const seenUris = new Set<string>();
    const chunks = response?.candidates?.[0]?.groundingMetadata?.groundingChunks;
    if (Array.isArray(chunks)) {
      for (const ch of chunks) {
        const uri = ch?.web?.uri;
        const title = ch?.web?.title || uri;
        if (uri && !seenUris.has(uri)) {
          seenUris.add(uri);
          citations.push({ title: String(title), uri: String(uri) });
        }
      }
    }
    for (const u of cleanUrls) {
      if (!seenUris.has(u)) {
        seenUris.add(u);
        citations.push({ title: u, uri: u });
      }
    }

    return {
      briefText: briefParts.join('\n\n'),
      citations,
    };
  } catch (err) {
    console.warn('Research grounding step skipped due to error:', err);
    return {
      briefText: trimmedDocs ? `UPLOADED REFERENCE DOCUMENT FACTS:\n${trimmedDocs}` : '',
      citations: cleanUrls.map((u) => ({ title: u, uri: u })),
    };
  }
}

async function startServer() {
  const app = express();
  const PORT = 3000;

  app.use(express.json({ limit: '50mb' }));

  /**
   * 1. Main Surgical Mutation Plan Endpoint
   */
  app.post('/api/gemini/plan-mutations', async (req, res) => {
    const {
      ast,
      instructionText = '',
      audioData = null,
      uploadedImages = [],
      visualCompositeSnapshot = null,
      visualCompositeSnapshots = [],
      visualSlideSnapshots = [],
      operationMode = 'surgical-edit',
      beautifyTheme = 'auto-harmonize',
      targetSlideCount,
      referenceDocsText = '',
      referenceUrls = [],
      useGoogleSearch = false,
      model = 'gemini-3.8-flash',
    } = req.body || {};

    if (!ast) {
      res.status(400).json({ error: 'Missing PresentationAst payload' });
      return;
    }

    const cloneIntent = detectCloneNewTopicIntent(instructionText);
    let activeOperationMode = operationMode;
    if (activeOperationMode === 'surgical-edit' && cloneIntent.isClone) {
      activeOperationMode = 'clone-style-new-topic';
    }

    const isCloneMode = activeOperationMode === 'clone-style-new-topic';
    const isBeautifyMode = activeOperationMode === 'beautify-deck';

    const effectiveTargetSlideCount = cloneIntent.requestedSlideCount || targetSlideCount;
    const targetCount =
      effectiveTargetSlideCount && effectiveTargetSlideCount > 0
        ? effectiveTargetSlideCount
        : ast.slide_count || 15;

    const apiKeys = resolveServerApiKeys();
    if (apiKeys.length === 0) {
      if (isBeautifyMode) {
        res.json({
          plan: buildBuiltInBeautifyPlan(ast.slide_count || 0, beautifyTheme),
          modelUsed: 'built-in-beautify-engine',
        });
        return;
      }
      res.status(503).json({
        error:
          'Server AI key is not set yet. Visitors never need to enter an API key — the app owner can set a Free Tier GEMINI_API_KEY once in Settings > Secrets. Meanwhile, PDF-to-PPTX conversion and Beautify Existing PPT work immediately without an API key.',
      });
      return;
    }

    const candidateModels = getCandidateModels(model);
    const cleanedNewTopic = (cloneIntent.extractedTopic || instructionText || '').trim();

    // Optional Step 1 Grounding (Reference files / URLs / Google Search)
    const { briefText: researchBrief, citations } = await runResearchGroundingStep(
      apiKeys,
      candidateModels,
      cleanedNewTopic || instructionText,
      referenceUrls,
      Boolean(useGoogleSearch),
      referenceDocsText
    );

    const compactAst = buildCompactAst(ast, uploadedImages.length, {
      isCloneMode,
      isBeautifyMode,
    });

    const uploadedImageManifest =
      uploadedImages.length > 0
        ? uploadedImages
            .map(
              (img: any, idx: number) =>
                `- uploaded_image_index: ${idx} -> ${getOrdinalLabel(idx + 1)} uploaded image ("Image #${idx + 1}", filename: "${img.name || `image_${idx + 1}.png`}")`
            )
            .join('\n')
        : 'None currently in upload tray (0 newly uploaded images — however, you CAN move/resize existing slide images using source: "existing", OR generate/fetch new visuals using source: "generate" / "web_search" ONLY if the user explicitly asked for an AI-generated or web-searched image).';

    const authorStyleFingerprint = buildAuthorStyleFingerprint(ast, isCloneMode);

    const modeSpecificInstructions = isBeautifyMode
      ? `ACTIVE MODE: BEAUTIFY EXISTING PRESENTATION (beautify_presentation: true, beautify_theme: "${beautifyTheme}")
- You MUST set "beautify_presentation": true and "beautify_theme": "${beautifyTheme}".
- STRICT SLIDE COUNT & CONTENT PRESERVATION:
  * Total number of slides (${ast.slide_count}) MUST remain 100% unchanged ("slide_operations": [], "slide_additions": [], "replace_entire_deck": false, "image_deletions": []).
  * Keep all core facts, topics, and information within each slide intact.
- ACTIVE EDITORIAL & HIERARCHY BEAUTIFICATION ACROSS SLIDES ("text_mutations"):
  * Polish slide titles for consistent Title Case (or ALL CAPS if the deck uses ALL CAPS).
  * Transform plain, flat, or unformatted body paragraphs/bullets into structured "**Bold Lead-In Term:** Crisp, well-written explanation" format.
  * Fix any grammar errors, typos, awkward run-on sentences, or inconsistent punctuation across all slides and table cells.`
      : isCloneMode
        ? `ACTIVE MODE: CREATE NEW PRESENTATION IN UPLOADED PPT'S EXACT AUTHOR STYLE (replace_entire_deck: true)
USER'S SPECIFIED NEW TOPIC: "${cleanedNewTopic}"
TARGET NUMBER OF SLIDES TO GENERATE: ${targetCount}

*** MANDATORY 100% TOPIC PURITY & ZERO-TOPIC-BLEED DIRECTIVE ***
1. The uploaded presentation was provided SOLELY as a visual layout, card design, and typography style template.
2. The newly generated presentation must be 100% PURELY AND EXCLUSIVELY about the requested new topic: "${cleanedNewTopic}".
3. ABSOLUTELY ZERO CONTENT, TOPICS, OR VOCABULARY FROM THE TEMPLATE SAMPLE MAY APPEAR IN ANY SLIDE!
4. HIGH TEXT DENSITY & SUBSTANTIVE TECHNICAL DEPTH ON EVERY SLIDE:
   - NEVER output just a heading or only 1-2 brief bullets!
   - Every content slide (Slides 2..${targetCount}) MUST contain 4 to 6 comprehensive bullet points using "**Bold Key Term:** Detailed technical explanation" lead-in formatting.
   - Populate "new_bullets", AND for 2-column/multi-card slides ALSO populate "secondary_title" + "secondary_bullets" AND "cards" (2 to 4 cards).
   - Include concise presenter "speaker_notes" on slides.
5. SLIDE 1 (TITLE / COVER LAYOUT):
   - Set "template_slide_number": 1, clean main title for "${cleanedNewTopic}", and 2 subtitle overview lines in "new_bullets".
6. SLIDES 2..${targetCount} (CONTENT SLIDES):
   - Rotate "template_slide_number" across the sample presentation's rich content slides.
7. Generate all ${targetCount} slides in "slide_additions", set "replace_entire_deck": true, and keep "text_mutations": [], "paragraph_insertions": [], "image_deletions": [], "slide_operations": [].`
        : `ACTIVE MODE: SURGICAL EDIT, IMAGE PLACEMENT, SPEAKER NOTES, TABLES, CHARTS & AUTHOR-STYLE SLIDE EXPANSION`;

    const systemInstruction = `You are the Surgical OpenXML Presentation Planner & Author-Style Cloning Engine.
You receive a JSON representation of a presentation's slides (1..${ast.slide_count}), text nodes (with normalized x_ratio, y_ratio, w_ratio, h_ratio bounding coordinates from 0.0 to 1.0), table cells, native charts, speaker notes, and image slots.
When spatial/image tasks are requested, you also receive one or more VISUAL LAYOUT BOARD images showing slides with orange text bounding boxes, blue foreground image boxes, and a 0.0..1.0 coordinate grid alongside user-uploaded images.

${modeSpecificInstructions}

AUTHOR STYLE FINGERPRINT OF UPLOADED PRESENTATION:
${authorStyleFingerprint}

CRITICAL INSTRUCTIONS FOR ACCURATE MODIFICATIONS:
1. Modifying text & rich inline formatting ("text_mutations" & "paragraph_insertions"):
   - Use "text_mutations" with action: "replace_text" and the exact "node_id" to change titles, subtitles, bullets, or paragraphs.
   - Rich inline markdown supported in all text mutations: **bold**, *italic*, ^superscript^, ~subscript~, and [link text](https://example.com).
   - If replacing a list of bullets in a shape has fewer new points than old paragraph node_ids, emit action: "delete_paragraph" for leftover old node_ids. If more points are needed, emit "paragraph_insertions".
2. SMART VISUAL IMAGE PLACEMENT, SIZING & OPTIONAL AI IMAGE GENERATION ("image_replacements"):
   - Placing/replacing a user-uploaded image: set "source": "uploaded", "slide_number": N, "pic_id": "s{N}_pic1" (or "s{N}_pic2"), and "uploaded_image_index".
   - Moving/resizing an existing image already on Slide N: emit in "image_replacements" with "source": "existing", "slide_number": N, "pic_id".
   - AI Image Generation / Web Image Search: ONLY if the user EXPLICITLY asks to generate/create/draw an illustration or fetch/find an image on the web, set "source": "generate" (with detailed "image_prompt") or "source": "web_search" (with "web_query"). Never generate unrequested AI images!
   - Always set "avoid_text_overlap": true unless told otherwise. Inspect text_nodes and layout boards to pick open whitespace.
3. SPEAKER NOTES ("speaker_note_mutations"):
   - When the user asks to add, update, or generate presenter speaker notes for specific slides or the whole deck, populate "speaker_note_mutations" with { slide_number, notes_text }.
4. STRUCTURAL TABLE EDITS & CREATION ("table_structural_mutations"):
   - For cell text updates on existing tables, use "text_mutations" with action: "set_table_cell" and cell_id.
   - To add/delete rows or columns on an existing table, use "table_structural_mutations" with action "add_row" | "delete_row" | "add_col" | "delete_col", exact "table_id", and "slide_number".
   - To insert a brand-new table on a slide, use action: "create_table", "slide_number", and "rows" (2D array).
5. NATIVE CHART DATA EDITS ("chart_mutations"):
   - To update a chart's title, series names, category labels, or numeric values, emit "chart_mutations" with exact "chart_id" and "slide_number".
6. ADDING EXTRA SLIDES ("slide_additions"):
   - Rotate "template_slide_number" across existing content slides, strictly match the AUTHOR STYLE FINGERPRINT, populate "new_bullets" AND "cards" (for multi-card templates), and add concise "speaker_notes".
7. Set "detected_intent" accurately and output strictly valid JSON matching the schema.`;

    const parts: any[] = [];

    if (audioData && audioData.base64 && audioData.mimeType) {
      parts.push({
        inlineData: {
          mimeType: audioData.mimeType,
          data: audioData.base64,
        },
      });
    }

    const allBoards: any[] = Array.isArray(visualCompositeSnapshots) && visualCompositeSnapshots.length > 0
      ? visualCompositeSnapshots
      : visualCompositeSnapshot
        ? [visualCompositeSnapshot]
        : [];

    for (let bIdx = 0; bIdx < allBoards.length; bIdx++) {
      const board = allBoards[bIdx];
      if (!board?.base64 || !board?.mimeType) continue;
      parts.push({
        text: `[VISUAL LAYOUT BOARD ${bIdx + 1}/${allBoards.length} — Slides [${(
          board.slideNumbers || []
        ).join(', ')}] (Orange = existing text boxes to avoid; Blue = foreground images with pic_id) | ${
          board.uploadedImageCount || 0
        } uploaded image(s) at bottom]`,
      });
      parts.push({
        inlineData: {
          mimeType: board.mimeType,
          data: board.base64,
        },
      });
    }

    if (allBoards.length === 0 && Array.isArray(visualSlideSnapshots) && visualSlideSnapshots.length > 0) {
      const firstSnap = visualSlideSnapshots[0];
      if (firstSnap?.base64 && firstSnap?.mimeType) {
        parts.push({
          inlineData: {
            mimeType: firstSnap.mimeType,
            data: firstSnap.base64,
          },
        });
      }
    }

    parts.push({
      text: `${researchBrief ? `GROUNDED RESEARCH CONTEXT:\n${researchBrief}\n\n` : ''}PRESENTATION AST JSON:\n${JSON.stringify(
        compactAst
      )}\n\nATTACHED USER-UPLOADED IMAGES (${
        uploadedImages.length
      }):\n${uploadedImageManifest}\n\nOPERATION MODE: ${activeOperationMode}${
        targetSlideCount ? `\nTARGET SLIDE COUNT: ${targetSlideCount}` : ''
      }\n\nUSER PROMPT:\n${
        instructionText ||
        (isBeautifyMode
          ? `Beautify all ${ast.slide_count} slides visually and structurally while keeping the exact same ${ast.slide_count} slides and core content.`
          : '(Listen to the attached audio prompt and apply all spoken instructions to the presentation)')
      }`,
    });

    try {
      const { response, modelUsed } = await runGeminiCallWithFallback(
        apiKeys,
        candidateModels,
        (ai, candidateModel) => {
          const isGemini4 = candidateModel.startsWith('gemini-4');
          const isGemini3 = candidateModel.startsWith('gemini-3');
          return ai.models.generateContent({
            model: candidateModel,
            contents: { parts },
            config: {
              systemInstruction,
              responseMimeType: 'application/json',
              responseSchema: MUTATION_PLAN_SCHEMA,
              maxOutputTokens: 65536,
              ...(isGemini4 ? {} : { temperature: 0.15 }),
              ...(isGemini3 || isGemini4
                ? { thinkingConfig: { thinkingLevel: ThinkingLevel.LOW } }
                : {}),
            },
          });
        }
      );

      const rawText = response?.text;
      if (!rawText) {
        throw new Error('Empty response from Gemini planner');
      }

      const parsedPlan = JSON.parse(rawText.trim());
      if (citations.length > 0) {
        parsedPlan.grounding_citations = citations;
      }

      if (isBeautifyMode || parsedPlan.beautify_presentation) {
        parsedPlan.beautify_presentation = true;
        parsedPlan.beautify_theme =
          beautifyTheme || parsedPlan.beautify_theme || 'auto-harmonize';
        parsedPlan.replace_entire_deck = false;
        parsedPlan.slide_additions = [];
        parsedPlan.slide_operations = [];
        parsedPlan.image_deletions = [];
      } else if (isCloneMode || parsedPlan.replace_entire_deck) {
        parsedPlan.replace_entire_deck = true;
        parsedPlan.text_mutations = [];
        parsedPlan.paragraph_insertions = [];
        parsedPlan.image_deletions = [];
        parsedPlan.slide_operations = [];
        if (Array.isArray(parsedPlan.slide_additions)) {
          for (let saIdx = 0; saIdx < parsedPlan.slide_additions.length; saIdx++) {
            const sa = parsedPlan.slide_additions[saIdx];
            if (
              (!uploadedImages || uploadedImages.length === 0) &&
              sa.image_action !== 'generate' &&
              sa.image_action !== 'web_search'
            ) {
              sa.image_action = 'remove';
            }
            const primaryBullets: string[] = Array.isArray(sa.new_bullets)
              ? sa.new_bullets.filter((b: any) => typeof b === 'string' && b.trim())
              : [];
            const secBullets: string[] = Array.isArray(sa.secondary_bullets)
              ? sa.secondary_bullets.filter((b: any) => typeof b === 'string' && b.trim())
              : [];
            const cardBullets: string[] = [];
            if (Array.isArray(sa.cards)) {
              for (const c of sa.cards) {
                if (Array.isArray(c?.bullets)) {
                  for (const cb of c.bullets) {
                    if (typeof cb === 'string' && cb.trim()) cardBullets.push(cb.trim());
                  }
                }
              }
            }
            const combinedPool = Array.from(
              new Set([...primaryBullets, ...secBullets, ...cardBullets])
            );
            if (
              saIdx > 0 &&
              primaryBullets.length < 3 &&
              combinedPool.length > primaryBullets.length
            ) {
              sa.new_bullets = combinedPool.slice(0, 5);
            }
          }
        }
      }

      res.json({ plan: parsedPlan, modelUsed });
    } catch (err: any) {
      if (isBeautifyMode) {
        res.json({
          plan: buildBuiltInBeautifyPlan(ast.slide_count || 0, beautifyTheme),
          modelUsed: 'built-in-beautify-engine',
        });
        return;
      }
      sendGeminiErrorResponse(res, err);
    }
  });

  /**
   * 2. Stage 1 Large-Deck Syllabus Planner (>12 slides, up to 60+)
   */
  app.post('/api/gemini/generate-syllabus', async (req, res) => {
    const {
      ast,
      instructionText = '',
      targetSlideCount = 20,
      isExpandDeck = false,
      referenceDocsText = '',
      referenceUrls = [],
      useGoogleSearch = false,
      model = 'gemini-3.8-flash',
    } = req.body || {};

    if (!ast) {
      res.status(400).json({ error: 'Missing PresentationAst payload' });
      return;
    }

    const apiKeys = resolveServerApiKeys();
    if (apiKeys.length === 0) {
      res.status(503).json({
        error: 'Server GEMINI_API_KEY is not configured yet in Settings > Secrets.',
      });
      return;
    }

    const candidateModels = getCandidateModels(model);
    const cloneIntent = detectCloneNewTopicIntent(instructionText);
    const topic = (cloneIntent.extractedTopic || instructionText || 'Technical Presentation').trim();
    const clampedCount = Math.max(1, Math.min(60, Number(targetSlideCount) || 20));

    const { briefText: researchBrief, citations } = await runResearchGroundingStep(
      apiKeys,
      candidateModels,
      topic,
      referenceUrls,
      Boolean(useGoogleSearch),
      referenceDocsText
    );

    const compactTemplates = (ast.slides || []).map((s: any) => {
      const tNodes: any[] = s.text_nodes || [];
      const uniqueShapes = new Set(tNodes.map((t: any) => t.shape_id).filter(Boolean));
      const hasLeft = tNodes.some((t: any) => typeof t.x_ratio === 'number' && t.x_ratio < 0.42);
      const hasRight = tNodes.some((t: any) => typeof t.x_ratio === 'number' && t.x_ratio >= 0.46);
      return {
        slide_number: s.slide_number,
        visual_box_count: uniqueShapes.size,
        layout_columns: hasLeft && hasRight ? 2 : 1,
        has_table: (s.tables || []).length > 0,
      };
    });

    const syllabusSchema = {
      type: Type.OBJECT,
      properties: {
        deck_title: { type: Type.STRING },
        extracted_topic: { type: Type.STRING },
        slides: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              slide_number: { type: Type.INTEGER },
              template_slide_number: { type: Type.INTEGER },
              title: { type: Type.STRING },
              section: { type: Type.STRING },
              key_points_angle: { type: Type.STRING },
              speaker_note_focus: { type: Type.STRING },
            },
            required: ['slide_number', 'template_slide_number', 'title', 'key_points_angle'],
          },
        },
      },
      required: ['deck_title', 'extracted_topic', 'slides'],
    };

    const existingTitlesContext = isExpandDeck
      ? `\nEXISTING SLIDES IN DECK (do not repeat these exact titles; continue logically after slide ${ast.slide_count}):\n${(
          ast.slides || []
        )
          .map((s: any) => `- Slide ${s.slide_number}: ${s.detected_title}`)
          .join('\n')}`
      : '';

    const prompt = `Create a cohesive, non-repetitive ${clampedCount}-slide syllabus for: "${topic}".
${existingTitlesContext}
${researchBrief ? `\nGROUNDED RESEARCH BRIEF:\n${researchBrief.slice(0, 22000)}\n` : ''}
AVAILABLE TEMPLATE SLIDES FROM UPLOADED PPTX:
${JSON.stringify(compactTemplates)}

Rules:
- Output EXACTLY ${clampedCount} syllabus entries in "slides" numbered 1..${clampedCount}.
- ${isExpandDeck ? 'Every entry is a new content slide continuing the existing presentation.' : 'Slide 1 uses template_slide_number: 1 as the Cover/Title slide; Slides 2..N rotate across content template_slide_numbers with visual_box_count >= 2.'}
- Ensure every slide has a distinct technical angle and zero repetition.`;

    try {
      const { response, modelUsed } = await runGeminiCallWithFallback(
        apiKeys,
        candidateModels,
        (ai, candidateModel) => {
          const isGemini4 = candidateModel.startsWith('gemini-4');
          const isGemini3 = candidateModel.startsWith('gemini-3');
          return ai.models.generateContent({
            model: candidateModel,
            contents: prompt,
            config: {
              responseMimeType: 'application/json',
              responseSchema: syllabusSchema,
              maxOutputTokens: 32768,
              ...(isGemini4 ? {} : { temperature: 0.2 }),
              ...(isGemini3 || isGemini4
                ? { thinkingConfig: { thinkingLevel: ThinkingLevel.LOW } }
                : {}),
            },
          });
        }
      );

      const syllabus = JSON.parse((response?.text || '{}').trim());
      res.json({
        syllabus,
        researchBrief,
        citations,
        modelUsed,
      });
    } catch (err) {
      sendGeminiErrorResponse(res, err);
    }
  });

  /**
   * 3. Stage 2 Batched Slide Content Generator (8-12 slides per call)
   */
  app.post('/api/gemini/generate-slide-batch', async (req, res) => {
    const {
      ast,
      topic = '',
      syllabusSlice = [],
      researchBrief = '',
      authorStyleFingerprint = '',
      isCloneMode = true,
      baseInsertAfter = 0,
      userRequestsAiImages = false,
      model = 'gemini-3.8-flash',
    } = req.body || {};

    if (!ast || !Array.isArray(syllabusSlice) || syllabusSlice.length === 0) {
      res.status(400).json({ error: 'Missing AST or syllabusSlice' });
      return;
    }

    const apiKeys = resolveServerApiKeys();
    if (apiKeys.length === 0) {
      res.status(503).json({
        error: 'Server GEMINI_API_KEY is not configured yet in Settings > Secrets.',
      });
      return;
    }

    const candidateModels = getCandidateModels(model);
    const batchSchema = {
      type: Type.OBJECT,
      properties: {
        slide_additions: {
          type: Type.ARRAY,
          items: SLIDE_ADDITION_SCHEMA,
        },
      },
      required: ['slide_additions'],
    };

    const computedFingerprint =
      authorStyleFingerprint || buildAuthorStyleFingerprint(ast, isCloneMode);

    const prompt = `Generate rich, authoritative slide content for the following batch of ${syllabusSlice.length} slides on topic "${topic}".

AUTHOR STYLE FINGERPRINT (FOLLOW STRICTLY):
${computedFingerprint}

${researchBrief ? `GROUNDED RESEARCH FACTS:\n${researchBrief.slice(0, 20000)}\n` : ''}
SYLLABUS SLICE TO GENERATE (output EXACTLY ${syllabusSlice.length} slide_additions matching this order):
${JSON.stringify(syllabusSlice)}

RULES:
1. 100% Topic Purity: Every single slide must focus exclusively on "${topic}" and its assigned syllabus angle.
2. For cover slide (if syllabus slide_number === 1 and ${isCloneMode}): template_slide_number: 1, concise title + 2 overview lines.
3. For every content slide: write 4 to 6 dense, specific bullet points formatted as "**Bold Lead-In Term:** Precise technical explanation with metrics/mechanisms".
4. Populate BOTH "new_bullets" AND "cards" (2-3 cards, each with card_title + bullets) AND "secondary_title" + "secondary_bullets" for 2-column fidelity.
5. Include concise 2-sentence presenter "speaker_notes" on every slide.
6. Set "insert_after_slide": ${baseInsertAfter} + index (or sequential from ${baseInsertAfter}).
7. ${userRequestsAiImages ? 'Set image_action: "generate" with detailed "image_prompt_or_query" on appropriate visual slides.' : 'Set image_action: "remove" on all slides.'}`;

    try {
      const { response, modelUsed } = await runGeminiCallWithFallback(
        apiKeys,
        candidateModels,
        (ai, candidateModel) => {
          const isGemini4 = candidateModel.startsWith('gemini-4');
          const isGemini3 = candidateModel.startsWith('gemini-3');
          return ai.models.generateContent({
            model: candidateModel,
            contents: prompt,
            config: {
              responseMimeType: 'application/json',
              responseSchema: batchSchema,
              maxOutputTokens: 65536,
              ...(isGemini4 ? {} : { temperature: 0.2 }),
              ...(isGemini3 || isGemini4
                ? { thinkingConfig: { thinkingLevel: ThinkingLevel.LOW } }
                : {}),
            },
          });
        }
      );

      const parsed = JSON.parse((response?.text || '{}').trim());
      res.json({
        slide_additions: parsed.slide_additions || [],
        modelUsed,
      });
    } catch (err) {
      sendGeminiErrorResponse(res, err);
    }
  });

  /**
   * 4. Closed-Loop Post-Mutation Critic & Repair Endpoint
   */
  app.post('/api/gemini/repair-plan', async (req, res) => {
    const {
      ast,
      verificationReport,
      originalPrompt = '',
      model = 'gemini-3.8-flash',
    } = req.body || {};

    if (!ast || !verificationReport) {
      res.status(400).json({ error: 'Missing ast or verificationReport payload' });
      return;
    }

    const apiKeys = resolveServerApiKeys();
    if (apiKeys.length === 0) {
      res.status(503).json({ error: 'Server GEMINI_API_KEY is not configured.' });
      return;
    }

    const candidateModels = getCandidateModels(model);
    const compactAst = buildCompactAst(ast, 0);

    const repairPrompt = `You are the Post-Mutation Verification Repair Critic.
After executing the previous mutation plan, the deterministic OpenXML verifier detected the following discrepancies:
${JSON.stringify(verificationReport, null, 2)}

Original user instruction:
"${originalPrompt}"

Current Presentation AST state:
${JSON.stringify(compactAst)}

Generate a minimal, targeted repair MutationPlan JSON that fixes ONLY:
1. Any skipped_node_ids / skipped_pic_ids / skipped_table_ids by remapping them to the true existing node_id / pic_id / table_id in the Current Presentation AST.
2. Any missing slides if actual_slide_count < expected_slide_count by generating the missing slide_additions.
3. Any severe overflow_warnings (if still > 1.35 after autofit) by tightening verbose paragraph text in text_mutations without losing key facts.
Keep replace_entire_deck: false and beautify_presentation: false.`;

    try {
      const { response, modelUsed } = await runGeminiCallWithFallback(
        apiKeys,
        candidateModels,
        (ai, candidateModel) => {
          const isGemini4 = candidateModel.startsWith('gemini-4');
          const isGemini3 = candidateModel.startsWith('gemini-3');
          return ai.models.generateContent({
            model: candidateModel,
            contents: repairPrompt,
            config: {
              responseMimeType: 'application/json',
              responseSchema: MUTATION_PLAN_SCHEMA,
              maxOutputTokens: 32768,
              ...(isGemini4 ? {} : { temperature: 0.1 }),
              ...(isGemini3 || isGemini4
                ? { thinkingConfig: { thinkingLevel: ThinkingLevel.LOW } }
                : {}),
            },
          });
        },
        75000
      );

      const parsedPlan = JSON.parse((response?.text || '{}').trim());
      parsedPlan.replace_entire_deck = false;
      parsedPlan.beautify_presentation = false;
      res.json({ plan: parsedPlan, modelUsed });
    } catch (err) {
      sendGeminiErrorResponse(res, err);
    }
  });

  /**
   * 5. Gemini Vision OCR & Diagram Segmentation Endpoint (for scanned PDFs & image-only PPTX)
   */
  app.post('/api/gemini/ocr-slide', async (req, res) => {
    const {
      imageDataUrl = '',
      slideNumber = 1,
      model = 'gemini-3.8-flash',
    } = req.body || {};

    if (!imageDataUrl) {
      res.status(400).json({ error: 'Missing imageDataUrl for OCR' });
      return;
    }

    const apiKeys = resolveServerApiKeys();
    if (apiKeys.length === 0) {
      res.status(503).json({ error: 'Server GEMINI_API_KEY is required for Vision OCR.' });
      return;
    }

    const match = String(imageDataUrl).match(/^data:([^;]+);base64,(.+)$/);
    const mimeType = match ? match[1] : 'image/jpeg';
    const base64Data = match ? match[2] : imageDataUrl;

    const ocrSchema = {
      type: Type.OBJECT,
      properties: {
        text_blocks: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              text: { type: Type.STRING },
              x_ratio: { type: Type.NUMBER },
              y_ratio: { type: Type.NUMBER },
              w_ratio: { type: Type.NUMBER },
              h_ratio: { type: Type.NUMBER },
              is_title: { type: Type.BOOLEAN },
              is_bold: { type: Type.BOOLEAN },
              font_size_pt: { type: Type.NUMBER },
            },
            required: ['text', 'x_ratio', 'y_ratio', 'w_ratio', 'h_ratio'],
          },
        },
        diagram_regions: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              label: { type: Type.STRING },
              x_ratio: { type: Type.NUMBER },
              y_ratio: { type: Type.NUMBER },
              w_ratio: { type: Type.NUMBER },
              h_ratio: { type: Type.NUMBER },
            },
            required: ['label', 'x_ratio', 'y_ratio', 'w_ratio', 'h_ratio'],
          },
        },
      },
      required: ['text_blocks'],
    };

    const candidateModels = getCandidateModels(model);
    try {
      const { response, modelUsed } = await runGeminiCallWithFallback(
        apiKeys,
        candidateModels,
        (ai, candidateModel) => {
          const isGemini4 = candidateModel.startsWith('gemini-4');
          return ai.models.generateContent({
            model: candidateModel,
            contents: {
              parts: [
                {
                  inlineData: {
                    mimeType,
                    data: base64Data,
                  },
                },
                {
                  text: `Extract every visible text block on Slide ${slideNumber} with normalized bounding boxes (x_ratio, y_ratio, w_ratio, h_ratio in 0.0..1.0), exact text string, is_title, is_bold, and estimated font_size_pt. Also list any standalone non-text photos, illustrations, charts, or diagrams in diagram_regions with tight bounding boxes so they can be segmented as movable objects.`,
                },
              ],
            },
            config: {
              responseMimeType: 'application/json',
              responseSchema: ocrSchema,
              maxOutputTokens: 16384,
              ...(isGemini4 ? {} : { temperature: 0.1 }),
            },
          });
        },
        60000
      );

      const parsed = JSON.parse((response?.text || '{}').trim());
      res.json({
        text_blocks: parsed.text_blocks || [],
        diagram_regions: parsed.diagram_regions || [],
        modelUsed,
      });
    } catch (err) {
      sendGeminiErrorResponse(res, err);
    }
  });

  /**
   * 6. On-Demand AI Image Generation & Web Search Image Reference Endpoint
   * Uses `gemini-3.1-flash-lite-image` by default or `gemini-nano-banana-2.1` when web/image search grounding is requested.
   * Never sets responseMimeType or responseSchema per SDK rules.
   */
  app.post('/api/gemini/generate-image', async (req, res) => {
    const {
      prompt = '',
      aspectRatio = '16:9',
      useWebSearch = false,
      editBaseImageDataUrl = '',
    } = req.body || {};

    if (!prompt.trim()) {
      res.status(400).json({ error: 'Missing image generation prompt' });
      return;
    }

    const apiKeys = resolveServerApiKeys();
    if (apiKeys.length === 0) {
      res.status(503).json({
        error: 'Server GEMINI_API_KEY is required for AI image generation.',
      });
      return;
    }

    const chosenModel = useWebSearch ? 'gemini-nano-banana-2.1' : AI_IMAGE_GENERATION_MODEL;
    const candidateModels = useWebSearch
      ? ['gemini-nano-banana-2.1', AI_IMAGE_GENERATION_MODEL]
      : [AI_IMAGE_GENERATION_MODEL, 'gemini-nano-banana-2.1'];

    const allowedRatios = new Set(['1:1', '3:4', '4:3', '9:16', '16:9']);
    const normalizedRatio = allowedRatios.has(aspectRatio) ? aspectRatio : '16:9';

    const parts: any[] = [];
    if (editBaseImageDataUrl) {
      const m = String(editBaseImageDataUrl).match(/^data:([^;]+);base64,(.+)$/);
      if (m) {
        parts.push({
          inlineData: {
            mimeType: m[1],
            data: m[2],
          },
        });
      }
    }
    parts.push({ text: prompt.trim() });

    try {
      const { response, modelUsed } = await runGeminiCallWithFallback(
        apiKeys,
        candidateModels,
        (ai, candidateModel) => {
          const isNanoBanana = candidateModel === 'gemini-nano-banana-2.1';
          const config: any = {
            imageConfig: {
              aspectRatio: normalizedRatio,
              ...(isNanoBanana ? { imageSize: '1K' } : {}),
            },
          };
          if (useWebSearch && isNanoBanana) {
            config.tools = [
              {
                googleSearch: {
                  searchTypes: {
                    webSearch: {},
                    imageSearch: {},
                  },
                },
              },
            ];
          }
          return ai.models.generateContent({
            model: candidateModel,
            contents: { parts },
            config,
          });
        },
        90000
      );

      for (const part of response?.candidates?.[0]?.content?.parts ?? []) {
        if (part.inlineData?.data) {
          const mimeType = part.inlineData.mimeType || 'image/png';
          const dataUrl = `data:${mimeType};base64,${part.inlineData.data}`;
          res.json({
            dataUrl,
            mimeType,
            base64Data: part.inlineData.data,
            modelUsed: modelUsed || chosenModel,
          });
          return;
        }
      }

      res.status(502).json({
        error: 'The image model returned text only without an image payload.',
      });
    } catch (err) {
      sendGeminiErrorResponse(res, err);
    }
  });

  if (process.env.NODE_ENV !== 'production') {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(__dirname, 'dist');
    app.use(express.static(distPath));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Surgical PPTX Studio server running at http://localhost:${PORT}`);
  });
}

startServer();
