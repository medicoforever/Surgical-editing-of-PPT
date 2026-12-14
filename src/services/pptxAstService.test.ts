import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { DOMParser } from '@xmldom/xmldom';
import {
  buildPresentationAstFromPptx,
  applyMutationsToPptxAst,
  exportPptxSessionToUint8Array,
  allocateUniqueCnvPrId,
  deduplicateSlideCnvPrIds,
  getSlideTextBoundingBoxesEmu,
  verifyMutatedPresentationAst,
} from './pptxAstService';
import { generateSampleClinicalOscePptx } from '../utils/samplePptxGenerator';
import { MutationPlan, detectCloneNewTopicIntent } from '../types/pptxAst';

test('buildPresentationAstFromPptx resolves true slide order from <p:sldIdLst> and presentation.xml.rels', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'osce_deck.pptx');

  assert.equal(session.ast.slide_count, 4);
  // Slide 1 is mapped to ppt/slides/slide3.xml in our sample deck
  assert.equal(session.ast.slides[0].slide_number, 1);
  assert.equal(session.ast.slides[0].xml_path, 'ppt/slides/slide3.xml');
  assert.equal(
    session.ast.slides[0].detected_title,
    'OSCE 12: Acute Coronary Syndrome & ECG Triage'
  );

  // Slide 2 is mapped to ppt/slides/slide1.xml and contains a <p:grpSp> group shape
  assert.equal(session.ast.slides[1].slide_number, 2);
  assert.equal(session.ast.slides[1].xml_path, 'ppt/slides/slide1.xml');
  assert.equal(session.ast.slides[1].text_nodes[1].in_group, true);
  assert.equal(session.ast.slides[1].images[0].in_group, true);

  // Slide 3 is mapped to ppt/slides/slide2.xml and contains a table
  assert.equal(session.ast.slides[2].slide_number, 3);
  assert.equal(session.ast.slides[2].xml_path, 'ppt/slides/slide2.xml');
  assert.equal(session.ast.slides[2].tables.length, 1);
  assert.equal(session.ast.slides[2].tables[0].cells.length, 9);
  assert.equal(session.ast.slides[2].tables[0].cells[4].cell_id, 's3_tbl1_r1_c1');
  assert.equal(session.ast.slides[2].tables[0].cells[4].current_text, '34 ng/L');
});

test('applyMutationsToPptxAst performs surgical text replacement, bold markdown splitting, paragraph insertion, and table cell update', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'osce_deck.pptx');

  const plan: MutationPlan = {
    transcription_summary: 'Update presenter name, insert bullet, and update troponin cell',
    explanation_of_changes: 'Surgical text and table edits',
    text_mutations: [
      {
        node_id: 's1_sp2_p0',
        action: 'replace_text',
        new_text: '**Lead Presenter:** Dr. Thamaraikkannan',
      },
      {
        node_id: 's3_tbl1_r1_c1',
        action: 'set_table_cell',
        new_text: '14 ng/L (High-Sensitivity)',
        bold: true,
      },
    ],
    paragraph_insertions: [
      {
        after_node_id: 's1_sp2_p2',
        text: 'Immediate Cardiology Cath Lab activation for ST-segment elevation',
      },
    ],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
  };

  const { updatedSession, diffRecords } = await applyMutationsToPptxAst(session, plan);

  assert.equal(diffRecords.length, 3);
  const slide1Nodes = updatedSession.ast.slides[0].text_nodes;
  assert.equal(slide1Nodes[1].current_text, 'Lead Presenter: Dr. Thamaraikkannan');
  // Verify inserted paragraph appears right after s1_sp2_p2
  assert.equal(
    slide1Nodes[4].current_text,
    'Immediate Cardiology Cath Lab activation for ST-segment elevation'
  );
  // Verify inherited bullet level
  assert.equal(slide1Nodes[4].bullet_level, 1);

  // Verify table cell update
  const updatedCell = updatedSession.ast.slides[2].tables[0].cells.find(
    (c) => c.cell_id === 's3_tbl1_r1_c1'
  );
  assert.equal(updatedCell?.current_text, '14 ng/L (High-Sensitivity)');
});

test('applyMutationsToPptxAst performs image deletion, user-uploaded image replacement, and slide duplication/reordering', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'osce_deck.pptx');

  const fakeUploadedPng =
    'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAIAAABLbSncAAAADklEQVQI12NggAImBigAACEAAW4p2tUAAAAASUVORK5CYII=';

  const plan: MutationPlan = {
    transcription_summary: 'Delete image on Slide 4, replace image on Slide 1 with uploaded image, and duplicate Slide 2',
    explanation_of_changes: 'Media and slide structure updates',
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [
      {
        pic_id: 's4_pic1',
        reason: 'Remove legacy calibration artifact on OSCE 16',
      },
    ],
    image_replacements: [
      {
        pic_id: 's1_pic1',
        source: 'uploaded',
        uploaded_image_index: 0,
      },
    ],
    slide_operations: [
      {
        action: 'duplicate',
        slide_number: 2,
      },
    ],
  };

  const { updatedSession, diffRecords } = await applyMutationsToPptxAst(session, plan, {
    uploadedImages: [
      {
        id: 'u1',
        name: 'uploaded_ecg.png',
        mimeType: 'image/png',
        dataUrl: fakeUploadedPng,
        base64Data: fakeUploadedPng.split(',')[1],
      },
    ],
  });

  assert.equal(diffRecords.length, 3);
  // Slide count increased from 4 to 5 due to duplication of Slide 2
  assert.equal(updatedSession.ast.slide_count, 5);
  // Original Slide 4 is now Slide 5 and its image s5_pic1 was deleted
  assert.equal(updatedSession.ast.slides[4].images.length, 0);
  // Slide 1 image was replaced with custom_replace_s1_*.png
  assert.ok(
    updatedSession.ast.slides[0].images[0].media_path.startsWith(
      'ppt/media/custom_replace_s1_'
    )
  );

  // Verify repackaging produces non-empty binary that re-parses cleanly
  const outBytes = await exportPptxSessionToUint8Array(updatedSession);
  const reloaded = await buildPresentationAstFromPptx(outBytes, 'reloaded.pptx');
  assert.equal(reloaded.ast.slide_count, 5);
});

test('recreatePptxSessionFromPdf 100% recreates uploaded SlideShare PDF as an editable .pptx and supports surgical modifications separately from .pptx mode', async () => {
  const {
    generateSampleSlideSharePdfBytes,
    recreatePptxSessionFromPdf,
  } = await import('./pdfToPptxService');

  const pdfBytes = generateSampleSlideSharePdfBytes();
  const pdfSession = await recreatePptxSessionFromPdf(
    pdfBytes,
    'SlideShare_Acute_Stroke_Neurology_Deck.pdf'
  );

  assert.equal(pdfSession.ast.source_format, 'pdf');
  assert.equal(
    pdfSession.ast.original_pdf_name,
    'SlideShare_Acute_Stroke_Neurology_Deck.pdf'
  );
  assert.equal(
    pdfSession.fileName,
    'SlideShare_Acute_Stroke_Neurology_Deck_Recreated.pptx'
  );
  assert.equal(pdfSession.ast.slide_count, 3);
  assert.equal(
    pdfSession.ast.slides[0].detected_title,
    'Slide 1: Acute Ischemic Stroke & NIHSS Triage'
  );
  assert.ok(pdfSession.ast.slides[0].images.length >= 1);

  // Now apply user modifications on top of the recreated PPTX
  const plan: MutationPlan = {
    transcription_summary: 'Modify presenter name on recreated PDF slide 1',
    explanation_of_changes: 'Updated presenter name on Slide 1 of recreated SlideShare PDF',
    text_mutations: [
      {
        node_id: 's1_sp2_p0',
        action: 'replace_text',
        new_text: '**Lead Presenter:** Dr. Thamaraikkannan (Neurology)',
      },
    ],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
  };

  const { updatedSession, diffRecords } = await applyMutationsToPptxAst(pdfSession, plan);
  assert.equal(diffRecords.length, 1);
  assert.equal(updatedSession.ast.source_format, 'pdf');
  assert.equal(
    updatedSession.ast.slides[0].text_nodes[1].current_text,
    'Lead Presenter: Dr. Thamaraikkannan (Neurology)'
  );
});

test('applyMutationsToPptxAst adds extra slides with the exact same layout (slide_additions) and inserts images ONLY when user uploaded an image', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'osce_deck.pptx');

  const fakePng =
    'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAIAAABLbSncAAAADklEQVQI12NggAImBigAACEAAW4p2tUAAAAASUVORK5CYII=';

  const plan: MutationPlan = {
    transcription_summary: 'Add 2 extra slides using Slide 1 layout; only Slide 6 uses uploaded image',
    explanation_of_changes: 'Cloned Slide 1 layout for 2 extra slides',
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
    slide_additions: [
      {
        template_slide_number: 1,
        insert_after_slide: 4,
        new_title: 'OSCE 17: Post-PCI Dual Antiplatelet Therapy',
        new_bullets: [
          'Loading dose: Aspirin 300 mg + Ticagrelor 180 mg orally',
          'Radial artery access preferred over femoral access',
          'Echo LVEF assessment within 24 hours of admission',
        ],
        image_action: 'remove',
      },
      {
        template_slide_number: 1,
        insert_after_slide: 5,
        new_title: 'OSCE 18: Secondary Prevention & Cardiac Rehab',
        new_bullets: [
          'High-intensity Rosuvastatin 40 mg nightly target LDL < 55 mg/dL',
          'Structured outpatient cardiac rehabilitation enrollment at Week 2',
        ],
        image_action: 'uploaded',
        uploaded_image_index: 0,
      },
    ],
  };

  const { updatedSession, diffRecords } = await applyMutationsToPptxAst(session, plan, {
    uploadedImages: [
      {
        id: 'u1',
        name: 'rehab_chart.png',
        mimeType: 'image/png',
        dataUrl: fakePng,
        base64Data: fakePng.split(',')[1],
      },
    ],
  });

  // 2 slide_additions = 2 diff records
  assert.equal(diffRecords.length, 2);
  // Slide count increased from 4 to 6
  assert.equal(updatedSession.ast.slide_count, 6);
  assert.equal(
    updatedSession.ast.slides[4].detected_title,
    'OSCE 17: Post-PCI Dual Antiplatelet Therapy'
  );
  // Slide 5 (OSCE 17) had image_action: 'remove', so it has 0 images
  assert.equal(updatedSession.ast.slides[4].images.length, 0);
  // Slide 6 (OSCE 18) had image_action: 'uploaded', so it has 1 image from the user upload
  assert.equal(
    updatedSession.ast.slides[5].detected_title,
    'OSCE 18: Secondary Prevention & Cardiac Rehab'
  );
  assert.equal(updatedSession.ast.slides[5].images.length, 1);
});

test('applyMutationsToPptxAst supports 1st and 2nd uploaded images by index, inserts <p:pic> on slides without existing images, and ignores image_replacements when no user image is uploaded', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'osce_deck.pptx');

  // Remove Slide 4's image first so Slide 4 has 0 images
  const removeImgPlan: MutationPlan = {
    transcription_summary: 'Remove Slide 4 image',
    explanation_of_changes: 'Removed image on Slide 4',
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [{ pic_id: 's4_pic1' }],
    image_replacements: [],
    slide_operations: [],
    slide_additions: [],
  };
  const { updatedSession: sessionNoImgOnS4 } = await applyMutationsToPptxAst(
    session,
    removeImgPlan
  );
  assert.equal(sessionNoImgOnS4.ast.slides[3].images.length, 0);

  const img1 =
    'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAIAAABLbSncAAAADklEQVQI12NggAImBigAACEAAW4p2tUAAAAASUVORK5CYII=';
  const img2 =
    'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAAECAIAAAAmkwkpAAAADklEQVQI12NggAImBigAAAsAAW4p2tUAAAAASUVORK5CYII=';

  // Verify that if no uploadedImages are provided, image_replacements does NOT insert any image from anywhere
  const planWithoutUploads: MutationPlan = {
    transcription_summary: 'Attempt image replacement with 0 uploaded images',
    explanation_of_changes: 'No uploaded images provided',
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [
      {
        pic_id: 's4_pic1',
        slide_number: 4,
        source: 'uploaded',
        uploaded_image_index: 0,
      },
    ],
    slide_operations: [],
    slide_additions: [],
  };
  const { updatedSession: sessionStillNoImg, diffRecords: diffsEmpty } =
    await applyMutationsToPptxAst(sessionNoImgOnS4, planWithoutUploads, {
      uploadedImages: [],
    });
  assert.equal(diffsEmpty.length, 0);
  assert.equal(sessionStillNoImg.ast.slides[3].images.length, 0);

  // Edit #1: Insert 2nd uploaded image (index 1) onto Slide 4 (which currently has 0 images)
  const plan1: MutationPlan = {
    transcription_summary: 'Insert 2nd uploaded image on Slide 4',
    explanation_of_changes: 'Inserted 2nd uploaded image onto Slide 4',
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [
      {
        pic_id: 's4_pic1',
        slide_number: 4,
        source: 'uploaded',
        uploaded_image_index: 1,
      },
    ],
    slide_operations: [],
    slide_additions: [],
  };

  const { updatedSession: sessionAfterEdit1, diffRecords: diffs1 } =
    await applyMutationsToPptxAst(sessionStillNoImg, plan1, {
      uploadedImages: [
        {
          id: 'u1',
          name: 'first_image.png',
          mimeType: 'image/png',
          dataUrl: img1,
          base64Data: img1.split(',')[1],
        },
        {
          id: 'u2',
          name: 'second_image.png',
          mimeType: 'image/png',
          dataUrl: img2,
          base64Data: img2.split(',')[1],
        },
      ],
    });

  assert.equal(diffs1.length, 1);
  assert.ok(diffs1[0].summary.includes('Inserted image on Slide 4 via Uploaded Image #2 (second_image.png)'));
  assert.equal(sessionAfterEdit1.ast.slides[3].images.length, 1);
});

test('applyMutationsToPptxAst places uploaded images at requested position_preset without overlapping text and supports follow-up adjustments via source: existing', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'osce_deck.pptx');

  const img1 =
    'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAIAAABLbSncAAAADklEQVQI12NggAImBigAACEAAW4p2tUAAAAASUVORK5CYII=';

  // Step 1: Place uploaded image at bottom-left on Slide 1 with avoid_text_overlap
  const insertPlan: MutationPlan = {
    transcription_summary: 'Place uploaded image at bottom-left on Slide 1 without overlapping text',
    explanation_of_changes: 'Placed image at bottom-left',
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [
      {
        pic_id: 's1_pic99',
        slide_number: 1,
        source: 'uploaded',
        uploaded_image_index: 0,
        position_preset: 'bottom-left',
        scale_factor: 0.85,
        avoid_text_overlap: true,
      },
    ],
    slide_operations: [],
    slide_additions: [],
  };

  const { updatedSession: sessionStep1, diffRecords: diffsStep1 } =
    await applyMutationsToPptxAst(session, insertPlan, {
      uploadedImages: [
        {
          id: 'u1',
          name: 'badge_logo.png',
          mimeType: 'image/png',
          dataUrl: img1,
          base64Data: img1.split(',')[1],
        },
      ],
    });

  assert.equal(diffsStep1.length, 1);
  assert.ok(diffsStep1[0].summary.includes('bottom-left'));
  const slide1ImagesAfterStep1 = sessionStep1.ast.slides[0].images;
  assert.equal(slide1ImagesAfterStep1.length, 2);
  const newlyInsertedImg = slide1ImagesAfterStep1[1];
  assert.ok(newlyInsertedImg.x_ratio !== undefined && newlyInsertedImg.x_ratio < 0.4);
  assert.ok(newlyInsertedImg.y_ratio !== undefined && newlyInsertedImg.y_ratio > 0.45);
  const prevWidthRatio = newlyInsertedImg.w_ratio || 0.25;

  // Step 2: Follow-up prompt adjusts that existing image (source: 'existing') to make it smaller (scale_factor: 0.6) even with 0 uploadedImages passed
  const adjustPlan: MutationPlan = {
    transcription_summary: 'Make the second image on Slide 1 smaller (60%) at bottom-left',
    explanation_of_changes: 'Resized existing image s1_pic2 in place',
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [
      {
        pic_id: newlyInsertedImg.pic_id,
        slide_number: 1,
        source: 'existing',
        position_preset: 'bottom-left',
        scale_factor: 0.6,
        avoid_text_overlap: true,
      },
    ],
    slide_operations: [],
    slide_additions: [],
  };

  const { updatedSession: sessionStep2, diffRecords: diffsStep2 } =
    await applyMutationsToPptxAst(sessionStep1, adjustPlan, {
      uploadedImages: [],
    });

  assert.equal(diffsStep2.length, 1);
  assert.ok(diffsStep2[0].summary.includes('Adjusted image position/size on Slide 1'));
  const resizedImg = sessionStep2.ast.slides[0].images[1];
  assert.ok((resizedImg.w_ratio || 0) < prevWidthRatio);
});

test('applyMutationsToPptxAst supports Beautify mode (preserving exact slide count) and Clone-Style New Topic mode (replace_entire_deck)', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'osce_deck.pptx');

  // 1. Beautify mode: polishes all 4 slides while keeping slide_count === 4
  const beautifyPlan: MutationPlan = {
    transcription_summary: 'Beautify all 4 slides with Executive Navy & Cobalt theme',
    explanation_of_changes: 'Polished typography, spacing, and corrected grammar across all 4 slides',
    text_mutations: [
      {
        node_id: 's1_sp1_p0',
        action: 'replace_text',
        new_text: 'OSCE 12: Acute Coronary Syndrome & ECG Triage',
      },
    ],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
    slide_additions: [],
    beautify_presentation: true,
    beautify_theme: 'executive-navy',
  };

  const { updatedSession: beautifiedSession, diffRecords: beautifyDiffs } =
    await applyMutationsToPptxAst(session, beautifyPlan, {
      operationMode: 'beautify-deck',
      beautifyTheme: 'executive-navy',
    });

  assert.equal(beautifiedSession.ast.slide_count, 4);
  assert.ok(beautifyDiffs.some((d) => d.type === 'beautify_slide'));

  // 2. Clone-Style New Topic mode (replace_entire_deck: true): replaces the 4 sample slides with 5 brand-new slides in the same style
  const cloneTopicPlan: MutationPlan = {
    transcription_summary: 'Create 5-slide Pulmonary Embolism presentation in the exact sample style',
    explanation_of_changes: 'Cloned sample deck style for 5 new slides',
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
    replace_entire_deck: true,
    slide_additions: [
      {
        template_slide_number: 1,
        new_title: 'MODULE 1: ACUTE PULMONARY EMBOLISM TRIAGE',
        new_bullets: [
          '**Wells Criteria:** Clinical probability stratification prior to D-dimer',
          '**CTPA Gold Standard:** Filling defect in main or lobar pulmonary arteries',
        ],
        image_action: 'remove',
      },
      {
        template_slide_number: 2,
        new_title: 'MODULE 2: RIGHT VENTRICULAR STRAIN MARKERS',
        new_bullets: [
          '**RV/LV Ratio > 1.0:** Key CT and echocardiographic marker of pressure overload',
          '**Biomarkers:** Elevated high-sensitivity Troponin I and NT-proBNP',
        ],
        image_action: 'remove',
      },
      {
        template_slide_number: 4,
        new_title: 'MODULE 3: ANTICOAGULATION & THROMBOLYSIS',
        new_bullets: [
          '**Direct Oral Anticoagulants:** Apixaban or Rivaroxaban first-line for intermediate-low risk',
          '**Systemic Fibrinolysis:** Alteplase 100 mg IV over 2 hours for massive PE with hypotension',
        ],
        image_action: 'remove',
      },
    ],
  };

  const { updatedSession: newTopicSession } = await applyMutationsToPptxAst(
    session,
    cloneTopicPlan,
    {
      operationMode: 'clone-style-new-topic',
    }
  );

  assert.equal(newTopicSession.ast.slide_count, 3);
  assert.equal(
    newTopicSession.ast.slides[0].detected_title,
    'MODULE 1: ACUTE PULMONARY EMBOLISM TRIAGE'
  );
  assert.equal(
    newTopicSession.ast.slides[2].detected_title,
    'MODULE 3: ANTICOAGULATION & THROMBOLYSIS'
  );

  // Verify ZERO residual text from the old presentation survives in the new presentation
  for (const s of newTopicSession.ast.slides) {
    for (const t of s.text_nodes) {
      assert.ok(!t.current_text.toLowerCase().includes('coronary'));
      assert.ok(!t.current_text.toLowerCase().includes('osce 12'));
      assert.ok(!t.current_text.toLowerCase().includes('lead presenter'));
    }
  }
});

test('Slide 1 thoroughly purges all old author, presenter, department, and subtitle shapes when generating a new topic in sample style', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'cirrhosis_sample.pptx');

  // Inject multiple secondary text shapes into template Slide 1 (representing presenter, department, and old subtitle)
  const slide1Entry = session.slideDomMap.get(1);
  assert.ok(slide1Entry);
  const spTree = slide1Entry.slideDoc.getElementsByTagName('p:spTree')[0];
  assert.ok(spTree);

  // Add presenter shape
  const presenterXml = `
    <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <p:nvSpPr><p:cNvPr id="55" name="Presenter Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="500000" y="3200000"/><a:ext cx="4000000" cy="500000"/></a:xfrm></p:spPr>
      <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Presenter: Dr. Rajesh Venkataraman, MD</a:t></a:r></a:p></p:txBody>
    </p:sp>
  `.trim();
  // Add department footer shape
  const deptXml = `
    <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <p:nvSpPr><p:cNvPr id="56" name="Dept Footer"/><p:cNvSpPr/><p:nvPr><p:ph type="ftr"/></p:nvPr></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="500000" y="4200000"/><a:ext cx="4000000" cy="500000"/></a:xfrm></p:spPr>
      <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Department of Hepatology &amp; Liver Transplantation</a:t></a:r></a:p></p:txBody>
    </p:sp>
  `.trim();

  const DOMParser = slide1Entry.slideDoc.defaultView?.DOMParser || (await import('@xmldom/xmldom')).DOMParser;
  const pDoc1 = new DOMParser().parseFromString(presenterXml, 'application/xml');
  const pDoc2 = new DOMParser().parseFromString(deptXml, 'application/xml');
  spTree.appendChild(slide1Entry.slideDoc.importNode(pDoc1.documentElement as any, true));
  spTree.appendChild(slide1Entry.slideDoc.importNode(pDoc2.documentElement as any, true));

  // Now create a new presentation on "Ultrasound Gel" in the same style
  const newTopicPlan: MutationPlan = {
    transcription_summary: 'Generate Ultrasound Gel presentation in sample style',
    explanation_of_changes: 'Cloned presentation style for new topic',
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
    replace_entire_deck: true,
    slide_additions: [
      {
        template_slide_number: 1,
        new_title: 'ULTRASOUND GEL',
        new_bullets: ['Acoustic Impedance Matching & Diagnostic Coupling'],
        image_action: 'remove',
      },
      {
        template_slide_number: 2,
        new_title: 'POLYMER COMPOSITION & CARBOMER RHEOLOGY',
        new_bullets: [
          '**Viscosity Control:** 0.5% Carbopol 940 cross-linked polyacrylic acid',
          '**Air Pocket Elimination:** Acoustic reflection coefficient reduced to < 0.1%',
        ],
        image_action: 'remove',
      },
    ],
  };

  const { updatedSession } = await applyMutationsToPptxAst(session, newTopicPlan, {
    operationMode: 'clone-style-new-topic',
  });

  assert.equal(updatedSession.ast.slide_count, 2);
  const slide1 = updatedSession.ast.slides[0];
  assert.equal(slide1.detected_title, 'ULTRASOUND GEL');

  // Verify that Slide 1 has ZERO residual author, presenter, department, or liver text!
  for (const t of slide1.text_nodes) {
    assert.ok(!t.current_text.toLowerCase().includes('rajesh'));
    assert.ok(!t.current_text.toLowerCase().includes('venkataraman'));
    assert.ok(!t.current_text.toLowerCase().includes('hepatology'));
    assert.ok(!t.current_text.toLowerCase().includes('liver'));
    assert.ok(!t.current_text.toLowerCase().includes('transplantation'));
  }

  // Verify subtitle on Slide 1 received the new topic content
  assert.ok(
    slide1.text_nodes.some((t) =>
      t.current_text.includes('Acoustic Impedance Matching & Diagnostic Coupling')
    )
  );
});

test('buildPresentationAstFromPptx detects image-only decks and synthesizes editable text layers', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'deck.pptx');

  // Modify session to strip all text nodes and keep only images on each slide (simulating an image-only PPT)
  const JSZip = (await import('jszip')).default;
  const rawBytes = await exportPptxSessionToUint8Array(session);
  const zip = await JSZip.loadAsync(rawBytes);

  for (let sNum = 1; sNum <= 4; sNum++) {
    const xmlFile = zip.file(`ppt/slides/slide${sNum}.xml`);
    if (!xmlFile) continue;
    let xml = await xmlFile.async('string');
    // Remove all <p:sp> text shapes from the slide
    xml = xml.replace(/<p:sp>[\s\S]*?<\/p:sp>/g, '');
    zip.file(`ppt/slides/slide${sNum}.xml`, xml);
  }

  const imageDeckBytes = await zip.generateAsync({ type: 'uint8array' });
  const imageDeckSession = await buildPresentationAstFromPptx(
    imageDeckBytes,
    'scanned_lecture_slides.pptx'
  );

  // Verify it is flagged as image-only and source_format is 'image-pptx'
  assert.equal(imageDeckSession.ast.is_image_only, true);
  assert.equal(imageDeckSession.ast.source_format, 'image-pptx');
  assert.equal(imageDeckSession.ast.slide_count, 4);

  // Verify each slide now has synthesized editable title and body text nodes (just like a PDF!)
  for (const slide of imageDeckSession.ast.slides) {
    assert.ok(slide.text_nodes.length >= 2);
    assert.equal(slide.text_nodes[0].placeholder_type, 'title');
    assert.equal(slide.text_nodes[1].placeholder_type, 'body');
    assert.ok(slide.detected_title.startsWith('Slide '));
  }

  // Now test that slide_additions can clone from this image-only slide and populate new text cleanly!
  const addPlan: MutationPlan = {
    transcription_summary: 'Add slide to image deck',
    explanation_of_changes: 'Cloned image slide and added text',
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
    slide_additions: [
      {
        template_slide_number: 1,
        insert_after_slide: 4,
        new_title: 'ULTRASOUND SAFETY & BIOEFFECTS',
        new_bullets: [
          'Thermal Index (TI) maintained below 1.0 for obstetric scans',
          'Mechanical Index (MI) monitored to prevent cavitation effects',
        ],
        image_action: 'remove',
      },
    ],
  };

  const { updatedSession: expandedSession } = await applyMutationsToPptxAst(
    imageDeckSession,
    addPlan
  );

  assert.equal(expandedSession.ast.slide_count, 5);
  const newSlide = expandedSession.ast.slides[4];
  assert.equal(newSlide.detected_title, 'ULTRASOUND SAFETY & BIOEFFECTS');
  assert.ok(
    newSlide.text_nodes.some((t) => t.current_text.includes('Thermal Index (TI)'))
  );
});

test('detectCloneNewTopicIntent correctly parses user requests for new topic and requested slide counts', () => {
  // Test case 1: user exact prompt
  const res1 = detectCloneNewTopicIntent('create 15 slides of USG gel components and uses');
  assert.equal(res1.isClone, true);
  assert.equal(res1.requestedSlideCount, 15);
  assert.equal(res1.extractedTopic, 'USG gel components and uses');

  // Test case 2: another topic in same style
  const res2 = detectCloneNewTopicIntent('create another topic - new topic in same style (ultrasound gel)');
  assert.equal(res2.isClone, true);
  assert.equal(res2.extractedTopic, 'ultrasound gel');

  // Test case 3: make 10 slides on ...
  const res3 = detectCloneNewTopicIntent('make 10 slides on pediatric asthma management');
  assert.equal(res3.isClone, true);
  assert.equal(res3.requestedSlideCount, 10);
  assert.equal(res3.extractedTopic, 'pediatric asthma management');

  // Test case 4: "add 5 slides" must NOT be flagged as clone (it expands existing deck)
  const res4 = detectCloneNewTopicIntent('add 5 slides about liver cirrhosis complications');
  assert.equal(res4.isClone, false);
});

test('applyMutationsToPptxAst creates 15 slides of USG gel components and uses with 100% zero topic bleed, no old pictures, and clean readable formatting', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'cirrhosis_30_slides.pptx');

  // Simulate user prompt: "create 15 slides of USG gel components and uses"
  const plan: MutationPlan = {
    transcription_summary: 'Generate 15 slides on USG gel components and uses in sample style',
    explanation_of_changes: 'Full deck replacement for USG gel with zero topic bleed',
    replace_entire_deck: true,
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
    slide_additions: Array.from({ length: 15 }, (_, i) => ({
      template_slide_number: i === 0 ? 1 : ((i % 3) + 2),
      new_title: i === 0 ? 'ULTRASOUND GEL: COMPONENTS & USES' : `SLIDE ${i + 1}: ACOUSTIC COUPLING & POLYMERS`,
      new_bullets: [
        '**Carbopol 940 Polymer:** High molecular weight cross-linked polyacrylic acid providing high shear-thinning viscosity',
        '**Acoustic Impedance Matching:** Eliminates air boundary between transducer face and human skin layer',
        '**Propylene Glycol Humectant:** Prevents rapid drying and evaporation during extended diagnostic scans',
      ],
      image_action: 'remove',
    })),
  };

  const { updatedSession } = await applyMutationsToPptxAst(session, plan, {
    operationMode: 'clone-style-new-topic',
  });

  // Verify exactly 15 slides produced
  assert.equal(updatedSession.ast.slide_count, 15);

  // Verify Slide 1
  const slide1 = updatedSession.ast.slides[0];
  assert.equal(slide1.detected_title, 'ULTRASOUND GEL: COMPONENTS & USES');

  // Verify that all 15 slides have ZERO residual cirrhosis, ECG, or cardiology terms
  for (let sIdx = 0; sIdx < updatedSession.ast.slides.length; sIdx++) {
    const s = updatedSession.ast.slides[sIdx];
    // Check no legacy images remain on slides
    assert.equal(s.images.length, 0);

    for (const t of s.text_nodes) {
      const lower = t.current_text.toLowerCase();
      assert.ok(!lower.includes('cirrhosis'), `Slide ${sIdx + 1} contains cirrhosis!`);
      assert.ok(!lower.includes('coronary'), `Slide ${sIdx + 1} contains coronary!`);
      assert.ok(!lower.includes('troponin'), `Slide ${sIdx + 1} contains troponin!`);
      assert.ok(!lower.includes('osce'), `Slide ${sIdx + 1} contains osce!`);
    }
  }

  // Verify last slide
  const slide15 = updatedSession.ast.slides[14];
  assert.equal(slide15.detected_title, 'SLIDE 15: ACOUSTIC COUPLING & POLYMERS');
});

test('applyMutationsToPptxAst preserves multi-card/box geometries and synthesizes rich body containers for single-title slides', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'deck.pptx');

  // Test clone plan with structured cards and high-density bullets
  const clonePlan: MutationPlan = {
    transcription_summary: 'Clone style with multi-card layouts and high text density',
    explanation_of_changes: 'Multi-card preservation test',
    replace_entire_deck: true,
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
    slide_additions: [
      {
        template_slide_number: 1,
        new_title: 'ULTRASOUND TRANSMISSION MEDIA',
        new_bullets: [
          'Acoustic Coupling Formulations and Clinical Practice Standards',
          'Biocompatibility, Rheology, and Diagnostic Image Optimization'
        ],
        image_action: 'remove',
      },
      {
        template_slide_number: 2,
        new_title: 'ACOUSTIC PHYSICS & IMPEDANCE MATCHING',
        new_bullets: [
          '**Acoustic Impedance (Z):** Product of tissue density (ρ) and acoustic propagation velocity (c) equaling 1.54 × 10⁶ Rayls',
          '**Air Boundary Reflection:** Air-to-skin boundary reflects 99.9% of acoustic energy without aqueous coupling medium',
          '**Refractive Attenuation:** Eliminates lateral beam scattering and boundary layer reverberation artifacts',
          '**Dynamic Range Preservation:** Maximizes signal-to-noise ratio (SNR) for deep abdominal and vascular penetration',
          '**Shear Wave Transmission:** Enables accurate quantitative acoustic radiation force impulse (ARFI) elastography'
        ],
        image_action: 'remove',
      },
      {
        template_slide_number: 3,
        new_title: 'POLYMER MATRIX & PRESERVATIVE PROFILES',
        cards: [
          {
            card_title: 'Rheology Matrix',
            bullets: [
              '**Carbomer 940/980:** Cross-linked polyacrylate polymer providing non-drip thixotropic gel matrix',
              '**Neutralizing Bases:** Triethanolamine (TEA) or NaOH buffering to physiological pH 6.5–7.2'
            ]
          },
          {
            card_title: 'Preservative Profile',
            bullets: [
              '**Paraben-Free Systems:** Phenoxyethanol and ethylhexylglycerin broad-spectrum antimicrobial preservation',
              '**Humectant Propylene Glycol:** Retains aqueous hydration and retards surface crusting during 45-min exams'
            ]
          }
        ],
        new_bullets: [
          '**Carbomer 940/980 Matrix:** High molecular weight polymer providing thixotropic viscosity',
          '**Physiological Buffering:** Neutralized with triethanolamine to maintain neutral pH 6.5–7.2',
          '**Antimicrobial System:** Phenoxyethanol prevents bacterial proliferation in multidose dispensers',
          '**Humectant Stabilization:** Propylene glycol prevents drying and skin crusting during prolonged procedures'
        ],
        image_action: 'remove',
      }
    ]
  };

  const { updatedSession } = await applyMutationsToPptxAst(session, clonePlan, {
    operationMode: 'clone-style-new-topic',
  });

  assert.equal(updatedSession.ast.slide_count, 3);

  // Check Slide 2 has high text density (>= 4 detailed bullet points)
  const slide2 = updatedSession.ast.slides[1];
  assert.equal(slide2.detected_title, 'ACOUSTIC PHYSICS & IMPEDANCE MATCHING');
  const slide2Bullets = slide2.text_nodes.filter(
    (t) => t.current_text !== slide2.detected_title && t.current_text.length > 20
  );
  assert.ok(
    slide2Bullets.length >= 4,
    `Slide 2 should have at least 4 detailed bullets, found ${slide2Bullets.length}`
  );

  // Check Slide 3 has multi-card content preserved (either in text_nodes or table cells)
  const slide3 = updatedSession.ast.slides[2];
  assert.equal(slide3.detected_title, 'POLYMER MATRIX & PRESERVATIVE PROFILES');
  const slide3CombinedTexts = [
    ...slide3.text_nodes.map((t) => t.current_text),
    ...slide3.tables.flatMap((tbl) => tbl.cells.map((c) => c.current_text)),
  ];
  assert.ok(
    slide3CombinedTexts.some((t) => t.includes('Carbomer') || t.includes('Rheology')),
    'Slide 3 must contain Card 1 polymer points'
  );
  assert.ok(
    slide3CombinedTexts.some((t) => t.includes('Preservative') || t.includes('Antimicrobial')),
    'Slide 3 must contain Card 2 preservative points'
  );
});

test('applyMutationsToPptxAst pairs [CardHeader, CardBody] boxes, preserves empty decorative background boxes and badges, unwraps <mc:AlternateContent> SmartArt fallback boxes, and populates <a:tbl> tables with zero topic bleed', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'cirrhosis_complex_boxes.pptx');

  // Inject into Slide 2:
  // 1) An empty decorative colored rectangle <p:sp> (no text)
  // 2) A numeric badge <p:sp> ("01")
  // 3) Two separate Card Header <p:sp> boxes + Two separate Card Body <p:sp> boxes directly below them
  // 4) An <mc:AlternateContent> SmartArt block with <mc:Fallback> containing a <p:grpSp> box
  const slide2Entry = session.slideDomMap.get(2);
  assert.ok(slide2Entry);
  const spTree = slide2Entry.slideDoc.getElementsByTagName('p:spTree')[0];
  assert.ok(spTree);

  const DOMParser = (await import('@xmldom/xmldom')).DOMParser;
  const extraShapesXml = `
    <root xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
      <p:sp>
        <p:nvSpPr><p:cNvPr id="201" name="Decorative Card Border Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="400000" y="1400000"/><a:ext cx="3800000" cy="3200000"/></a:xfrm><a:solidFill><a:srgbClr val="1E293B"/></a:solidFill></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="202" name="Step Badge 01"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="420000" y="1420000"/><a:ext cx="350000" cy="350000"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>01</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="203" name="Left Card Header"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="450000" y="1500000"/><a:ext cx="3600000" cy="450000"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr b="1"/><a:t>Old Cirrhosis Etiology Header</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="204" name="Left Card Body"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="450000" y="2050000"/><a:ext cx="3600000" cy="2200000"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/>
          <a:p><a:r><a:t>Chronic hepatitis B and C viral infection</a:t></a:r></a:p>
          <a:p><a:r><a:t>Alcoholic steatohepatitis and portal fibrosis</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="205" name="Right Card Header"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="4600000" y="1500000"/><a:ext cx="3600000" cy="450000"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr b="1"/><a:t>Old Portal Hypertension Header</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="206" name="Right Card Body"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="4600000" y="2050000"/><a:ext cx="3600000" cy="2200000"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/>
          <a:p><a:r><a:t>Esophageal varices and splenomegaly</a:t></a:r></a:p>
          <a:p><a:r><a:t>Hepatorenal syndrome and ascites</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </root>
  `.trim();

  const parsedExtra = new DOMParser().parseFromString(extraShapesXml, 'application/xml');
  const rootEl = parsedExtra.documentElement;
  assert.ok(rootEl);
  const rootChildren = Array.from(rootEl.childNodes);
  for (const child of rootChildren) {
    if (child.nodeType === 1) {
      spTree.appendChild(slide2Entry.slideDoc.importNode(child as any, true));
    }
  }

  const clonePlan: MutationPlan = {
    transcription_summary: 'Clone complex multi-box and table slides for USG Gel',
    explanation_of_changes: 'Tests [CardHeader, CardBody] pairing and table repopulation',
    replace_entire_deck: true,
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
    slide_additions: [
      {
        template_slide_number: 1,
        new_title: 'ULTRASOUND GEL: FORMULATION & CLINICAL USES',
        new_bullets: ['Diagnostic Acoustic Coupling & Polymer Science'],
        image_action: 'remove',
      },
      {
        template_slide_number: 2,
        new_title: 'CHEMICAL COMPONENTS & RHEOLOGICAL PROPERTIES',
        cards: [
          {
            card_title: 'Aqueous Polymer Matrix',
            bullets: [
              '**Deionized Water (95–98%):** Primary acoustic propagation medium matching soft tissue velocity (1540 m/s)',
              '**Carbomer 940 Polymer:** Cross-linked polyacrylic acid network imparting non-drip thixotropic viscosity',
              '**Triethanolamine (TEA):** Neutralizing agent adjusting pH to 6.5–7.2 for skin biocompatibility',
            ],
          },
          {
            card_title: 'Humectants & Stabilizers',
            bullets: [
              '**Propylene Glycol (2–5%):** Retains moisture and prevents gel crusting during extended scans',
              '**Phenoxyethanol Preservative:** Broad-spectrum bacteriostatic protection in multi-patient bottles',
              '**Vacuum Deaeration:** Eliminates microbubbles that cause acoustic scattering and reverberation',
            ],
          },
        ],
        new_bullets: [
          '**Deionized Water (95–98%):** Primary acoustic propagation medium matching soft tissue velocity (1540 m/s)',
          '**Carbomer 940 Polymer:** Cross-linked polyacrylic acid network imparting non-drip thixotropic viscosity',
          '**Propylene Glycol (2–5%):** Retains moisture and prevents gel crusting during extended scans',
          '**Phenoxyethanol Preservative:** Broad-spectrum bacteriostatic protection in multi-patient bottles',
        ],
        image_action: 'remove',
      },
      {
        template_slide_number: 3,
        new_title: 'CLINICAL APPLICATIONS & STERILITY PROTOCOLS',
        new_bullets: [
          '**B-Mode Abdominal & Obstetric Imaging:** Non-sterile high-viscosity gel for routine transabdominal coupling',
          '**Invasive & Biopsy Procedures:** Single-use sterile packets mandatory for central line and needle guidance',
          '**Endocavitary & Mucosal Scans:** Sterile bacteriostatic gel required for transvaginal and transrectal probes',
          '**Therapeutic Phonophoresis:** Low-attenuation coupling medium for physical therapy ultrasound delivery',
        ],
        image_action: 'remove',
      },
    ],
  };

  const { updatedSession } = await applyMutationsToPptxAst(session, clonePlan, {
    operationMode: 'clone-style-new-topic',
  });

  assert.equal(updatedSession.ast.slide_count, 3);

  // Verify Slide 2 kept its empty decorative box, its "01" badge, and populated BOTH card headers and card bodies!
  const s2Doc = updatedSession.slideDomMap.get(2)!.slideDoc;
  const s2Shapes = Array.from(s2Doc.getElementsByTagName('p:sp'));
  const hasDecorativeBox = s2Shapes.some((sp) => {
    const cNvPr = sp.getElementsByTagName('p:cNvPr')[0];
    return cNvPr?.getAttribute('name') === 'Decorative Card Border Box';
  });
  assert.equal(hasDecorativeBox, true, 'Empty decorative visual box must be preserved');

  const s2Texts = updatedSession.ast.slides[1].text_nodes.map((t) => t.current_text);
  assert.ok(s2Texts.includes('01'), 'Step badge "01" must be preserved intact');
  assert.ok(
    s2Texts.some((t) => t.includes('Carbomer 940') || t.includes('Deionized Water')),
    'Left Card Body must be populated with detailed polymer bullets'
  );
  assert.ok(
    s2Texts.some((t) => t.includes('Propylene Glycol') || t.includes('Phenoxyethanol')),
    'Right Card Body must be populated with detailed stabilizer bullets'
  );

  // Verify Slide 3 preserved its <a:tbl> table box and repopulated cells with USG gel content (zero cirrhosis/troponin bleed)
  const slide3 = updatedSession.ast.slides[2];
  assert.equal(slide3.tables.length, 1, 'Table on Slide 3 must be preserved');
  const allTableText = slide3.tables[0].cells.map((c) => c.current_text).join(' ');
  assert.ok(
    !allTableText.toLowerCase().includes('troponin'),
    'Old troponin text in table must be replaced'
  );
  assert.ok(
    allTableText.includes('Imaging') || allTableText.includes('Sterile') || allTableText.includes('Procedures'),
    'Table cells must be populated with new USG gel topic content'
  );

  // Verify zero cirrhosis/hepatitis/varices bleed anywhere in the deck
  for (const s of updatedSession.ast.slides) {
    for (const t of s.text_nodes) {
      const lower = t.current_text.toLowerCase();
      assert.ok(!lower.includes('cirrhosis'));
      assert.ok(!lower.includes('hepatitis'));
      assert.ok(!lower.includes('varices'));
      assert.ok(!lower.includes('ascites'));
    }
  }
});

test('applyMutationsToPptxAst prevents <p:sp> + <a:tbl> double-population collision, aligns multi-column table headers/bodies 1-to-1, and prevents 10-line centered text dumps in single-box slides', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'cirrhosis_table_and_box.pptx');
  const DOMParser = (await import('@xmldom/xmldom')).DOMParser;

  // 1) Configure template Slide 3 to have BOTH a 5-column <a:tbl> AND two overlapping <p:sp> body shapes
  const slide3Entry = session.slideDomMap.get(3);
  assert.ok(slide3Entry);
  const spTree3 = slide3Entry.slideDoc.getElementsByTagName('p:spTree')[0];
  assert.ok(spTree3);

  // Remove existing graphicFrame on Slide 3 and inject a 5-column table + 2 extra <p:sp> shapes
  const existingGfs = Array.from(spTree3.getElementsByTagName('p:graphicFrame'));
  for (const gf of existingGfs) {
    if (gf.parentNode) gf.parentNode.removeChild(gf);
  }

  const fiveColTableAndShapesXml = `
    <root xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <p:sp>
        <p:nvSpPr><p:cNvPr id="301" name="Extra Overlapping Body Shape 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="400000" y="1300000"/><a:ext cx="8000000" cy="1500000"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Old Overlapping Callout Text 1</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="302" name="Extra Overlapping Body Shape 2"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="400000" y="2500000"/><a:ext cx="8000000" cy="2000000"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Old Overlapping Callout Text 2</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="303" name="5-Column Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="400000" y="1800000"/><a:ext cx="8200000" cy="2800000"/></p:xfrm>
        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
            <a:tbl>
              <a:tblPr firstRow="1"/>
              <a:tblGrid>
                <a:gridCol w="1640000"/><a:gridCol w="1640000"/><a:gridCol w="1640000"/><a:gridCol w="1640000"/><a:gridCol w="1640000"/>
              </a:tblGrid>
              <a:tr h="500000">
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Old Col 1</a:t></a:r></a:p></a:txBody></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Old Col 2</a:t></a:r></a:p></a:txBody></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Old Col 3</a:t></a:r></a:p></a:txBody></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Old Col 4</a:t></a:r></a:p></a:txBody></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Old Col 5</a:t></a:r></a:p></a:txBody></a:tc>
              </a:tr>
              <a:tr h="1800000">
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Old Body 1</a:t></a:r></a:p></a:txBody></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Old Body 2</a:t></a:r></a:p></a:txBody></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Old Body 3</a:t></a:r></a:p></a:txBody></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Old Body 4</a:t></a:r></a:p></a:txBody></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Old Body 5</a:t></a:r></a:p></a:txBody></a:tc>
              </a:tr>
            </a:tbl>
          </a:graphicData>
        </a:graphic>
      </p:graphicFrame>
    </root>
  `.trim();

  const parsed3 = new DOMParser().parseFromString(fiveColTableAndShapesXml, 'application/xml');
  for (const child of Array.from(parsed3.documentElement!.childNodes)) {
    if (child.nodeType === 1) {
      spTree3.appendChild(slide3Entry.slideDoc.importNode(child as any, true));
    }
  }

  // 2) Configure template Slide 4 to have a single centered white square box (algn="ctr", anchor="ctr")
  const slide4Entry = session.slideDomMap.get(4);
  assert.ok(slide4Entry);
  const spTree4 = slide4Entry.slideDoc.getElementsByTagName('p:spTree')[0];
  assert.ok(spTree4);
  const s4Shapes = Array.from(spTree4.getElementsByTagName('p:sp'));
  // Keep only the title shape on Slide 4 and add a single centered white box
  for (let i = 1; i < s4Shapes.length; i++) {
    spTree4.removeChild(s4Shapes[i]);
  }
  const centeredBoxXml = `
    <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <p:nvSpPr><p:cNvPr id="401" name="Centered White Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr>
        <a:xfrm><a:off x="1500000" y="1400000"/><a:ext cx="5500000" cy="3400000"/></a:xfrm>
        <a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
      </p:spPr>
      <p:txBody>
        <a:bodyPr anchor="ctr"/>
        <a:lstStyle/>
        <a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1100"/><a:t>Old Centered Caption Line 1</a:t></a:r></a:p>
        <a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1100"/><a:t>Old Centered Caption Line 2</a:t></a:r></a:p>
        <a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1100"/><a:t>Old Centered Caption Line 3</a:t></a:r></a:p>
      </p:txBody>
    </p:sp>
  `.trim();
  const parsed4 = new DOMParser().parseFromString(centeredBoxXml, 'application/xml');
  spTree4.appendChild(slide4Entry.slideDoc.importNode(parsed4.documentElement as any, true));

  const plan: MutationPlan = {
    transcription_summary: 'Reproduce user screenshot slides: Preservatives 5-col table + Sterile vs Non-Sterile single box',
    explanation_of_changes: 'Verifies no overlapping <p:sp> text over <a:tbl> and no 10-line centered dump',
    replace_entire_deck: true,
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
    slide_additions: [
      {
        template_slide_number: 1,
        new_title: 'ULTRASOUND GEL: COMPONENTS & USES',
        new_bullets: ['Diagnostic Acoustic Coupling & Clinical Standards'],
        image_action: 'remove',
      },
      {
        template_slide_number: 3,
        new_title: 'Preservatives, Biocides & Shelf-Life Stabilization',
        new_bullets: [
          '**Antimicrobial Preservation:** Parabens, phenoxyethanol, or EDTA are incorporated to prevent bacterial colonization inside multi-use bottles.',
          '**Corrosion Inhibitors:** Formulated without harsh chlorides or alcohols to protect delicate transducer piezoelectric crystals and rubber seals.',
          '**Shelf-Life Longevity:** Properly sealed gels maintain physical and acoustic integrity for 2 to 5 years from manufacture date.',
          '**Salt Resistance:** Formulated to withstand electrolytes from patient sweat without sudden viscosity collapse.',
        ],
        cards: [
          {
            card_title: 'Preservative Formulations',
            bullets: [
              '**Phenoxyethanol:** Broad-spectrum bactericide for multi-use bottles.',
              '**Disodium EDTA:** Chelating agent preventing oxidation and ionic degradation.',
            ],
          },
          {
            card_title: 'Corrosion Inhibitors',
            bullets: [
              '**Benzalkonium Chloride:** Quaternary ammonium biocide used in non-sterile lines.',
            ],
          },
        ],
        image_action: 'remove',
      },
      {
        template_slide_number: 4,
        new_title: 'Sterile vs. Non-Sterile Gel Formulations',
        new_bullets: [
          '**Sterile Single-Use Packets:** Gamma-irradiated or autoclaved foil pouches required for invasive, intraoperative, and biopsy procedures.',
          '**Non-Sterile Multi-Use Bottles:** Standard 250ml to 5L containers designated strictly for intact skin diagnostic scanning.',
          '**Infection Control Guidelines:** Multi-use bottles must never touch patient skin directly to avoid cross-contamination vectors.',
          '**FDA & CDC Classification:** Class II medical device regulation requiring strict batch sterility assurance levels (SAL 10^-6).',
        ],
        cards: [
          {
            card_title: 'Sterile Formulation',
            bullets: [
              '**Sterile Pouch:** Single-use 20g foil packets.',
              '**Sterilization Method:** Gamma Radiation (Co-60).',
              '**Indication:** Biopsies, surgery, endocavity.',
            ],
          },
          {
            card_title: 'Non-Sterile Formulation',
            bullets: [
              '**Multi-Use Bottle:** 250ml - 5000ml dispensers.',
              '**Preservative Level:** Standard antimicrobial system.',
              '**Indication:** Intact skin surface imaging.',
            ],
          },
        ],
        image_action: 'remove',
      },
    ],
  };

  const { updatedSession } = await applyMutationsToPptxAst(session, plan, {
    operationMode: 'clone-style-new-topic',
  });

  // Check Slide 2 ("Preservatives, Biocides & Shelf-Life Stabilization"):
  const preservativesSlide = updatedSession.ast.slides[1];
  assert.equal(preservativesSlide.detected_title, 'Preservatives, Biocides & Shelf-Life Stabilization');
  // 1) Must ONLY have the slide title in text_nodes — the extra <p:sp> shapes must NOT be populated on top of the 5-column table!
  assert.equal(
    preservativesSlide.text_nodes.length,
    1,
    `Table slide must only have 1 <p:sp> text node (the title), found: ${preservativesSlide.text_nodes.map((t) => t.current_text).join(' | ')}`
  );
  // 2) Every column in the 5-column table must have a unique, non-empty header and matching body (no duplicate Phenoxyethanol in Col 0 and Col 2!)
  assert.equal(preservativesSlide.tables.length, 1);
  const tbl = preservativesSlide.tables[0];
  const row0Headers = tbl.cells.filter((c) => c.row_index === 0).map((c) => c.current_text);
  const row1Bodies = tbl.cells.filter((c) => c.row_index === 1).map((c) => c.current_text);
  assert.equal(new Set(row0Headers).size, row0Headers.length, 'All table column headers must be unique');
  assert.ok(row1Bodies.every((b) => b.trim().length > 0), 'No table body column should be left empty');

  // Check Slide 3 ("Sterile vs. Non-Sterile Gel Formulations"):
  // Note: because Slide 4 in template was a centered single-box slide, our tiered template selector upgrades it or if a single-box slide is used, caps at <= 5 left-aligned lines.
  const sterileSlide = updatedSession.ast.slides[2];
  assert.equal(sterileSlide.detected_title, 'Sterile vs. Non-Sterile Gel Formulations');
  const sterileBodyNodes = sterileSlide.text_nodes.filter((t) => t.current_text !== sterileSlide.detected_title);
  assert.ok(
    sterileBodyNodes.length <= 6,
    `Single-box slide must never dump all 10 combined lines into one box (found ${sterileBodyNodes.length})`
  );
});

test('Beautify mode (operationMode: beautify-deck) visibly upgrades slide canvas gradient, injects header accent bars, wraps plain body boxes in rounded cards, splits lead-in terms into bold accent runs, and styles table cells', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'plain_deck.pptx');

  // Even if Gemini returns an empty plan without setting beautify_presentation: true,
  // passing operationMode: 'beautify-deck' (just like App.tsx does) must trigger full visual beautification!
  const minimalPlan: MutationPlan = {
    transcription_summary: 'Beautify uploaded presentation',
    explanation_of_changes: 'Upgraded visual design across all slides',
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
    slide_additions: [],
  };

  const { updatedSession, diffRecords } = await applyMutationsToPptxAst(session, minimalPlan, {
    operationMode: 'beautify-deck',
    beautifyTheme: 'auto-harmonize',
  });

  // Slide count remains 4
  assert.equal(updatedSession.ast.slide_count, 4);
  assert.equal(diffRecords.filter((d) => d.type === 'beautify_slide').length, 4);

  // Verify Slide 2 XML has:
  // 1) <p:bg> gradient background (<a:gradFill>)
  // 2) "Beautify Accent Bar" and "Beautify Header Divider" shapes
  // 3) Elevated rounded card (<a:prstGeom prst="roundRect">) with <a:solidFill>, <a:ln>, and <a:outerShdw> on the body shape
  const s2Doc = updatedSession.slideDomMap.get(2)!.slideDoc;
  const s2BgEls = s2Doc.getElementsByTagName('p:bg');
  assert.equal(s2BgEls.length, 1, 'Slide 2 must have a beautified <p:bg> element');
  assert.equal(s2Doc.getElementsByTagName('a:gradFill').length, 1, 'Slide 2 <p:bg> must have a gradient fill');

  const s2SpEls = Array.from(s2Doc.getElementsByTagName('p:sp'));
  const hasAccentBar = s2SpEls.some(
    (sp) => sp.getElementsByTagName('p:cNvPr')[0]?.getAttribute('name') === 'Beautify Accent Bar'
  );
  const hasHeaderDivider = s2SpEls.some(
    (sp) => sp.getElementsByTagName('p:cNvPr')[0]?.getAttribute('name') === 'Beautify Header Divider'
  );
  assert.equal(hasAccentBar, true, 'Slide 2 must have Beautify Accent Bar');
  assert.equal(hasHeaderDivider, true, 'Slide 2 must have Beautify Header Divider');

  const protocolBox = s2SpEls.find(
    (sp) => sp.getElementsByTagName('p:cNvPr')[0]?.getAttribute('name') === 'Grouped Protocol Box'
  );
  assert.ok(protocolBox, 'Grouped Protocol Box must exist on Slide 2');
  const prstGeom = protocolBox.getElementsByTagName('a:prstGeom')[0];
  assert.equal(prstGeom?.getAttribute('prst'), 'roundRect', 'Body shape must be upgraded to a rounded card (roundRect)');
  assert.ok(protocolBox.getElementsByTagName('a:outerShdw').length > 0, 'Body card must have a soft outer drop shadow');

  // Verify Slide 3 Table cells received <a:tcPr> with solidFill and borders
  const s3Doc = updatedSession.slideDomMap.get(3)!.slideDoc;
  const s3Table = s3Doc.getElementsByTagName('a:tbl')[0];
  assert.ok(s3Table, 'Slide 3 table must exist');
  const firstHeaderCell = s3Table.getElementsByTagName('a:tc')[0];
  const headerTcPr = firstHeaderCell.getElementsByTagName('a:tcPr')[0];
  assert.ok(headerTcPr, 'Table header cell must have <a:tcPr>');
  const headerFillHex = headerTcPr.getElementsByTagName('a:srgbClr')[4]?.getAttribute('val');
  assert.equal(headerFillHex, '1E3A8A', 'Table header row must be filled with theme tableHeaderFillHex');
});

test('ECMA-376 uniqueness: deduplicateSlideCnvPrIds & allocateUniqueCnvPrId eliminate all duplicate <p:cNvPr id> across mutations', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'osce_deck.pptx');

  const s1Doc = session.slideDomMap.get(1)!.slideDoc;
  // Inject a colliding ID intentionally
  const cNvPrs = Array.from(s1Doc.getElementsByTagName('p:cNvPr'));
  assert.ok(cNvPrs.length >= 2);
  const existingId = cNvPrs[1].getAttribute('id')!;
  cNvPrs[0].setAttribute('id', existingId);

  const fixedCount = deduplicateSlideCnvPrIds(s1Doc);
  assert.ok(fixedCount >= 1, 'Expected deduplicateSlideCnvPrIds to fix injected collision');

  const idsAfter = Array.from(s1Doc.getElementsByTagName('p:cNvPr')).map((el) =>
    el.getAttribute('id')
  );
  assert.equal(new Set(idsAfter).size, idsAfter.length, 'Every <p:cNvPr id> must be strictly unique');

  const allocated = allocateUniqueCnvPrId(s1Doc, 2);
  assert.ok(!idsAfter.includes(allocated), 'allocateUniqueCnvPrId must return an unused ID');
});

test('Recursive <p:grpSp> coordinate transform composes group chOff/chExt into slide coordinates', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'osce_deck.pptx');

  // Slide 2 has a <p:grpSp> containing "Grouped Protocol Box"
  const s2 = session.ast.slides[1];
  const groupedText = s2.text_nodes.find((t) => t.in_group);
  assert.ok(groupedText, 'Expected grouped text node on Slide 2');
  assert.ok(
    typeof groupedText.x_ratio === 'number' &&
      groupedText.x_ratio > 0 &&
      groupedText.x_ratio < 1,
    'Grouped node x_ratio must resolve inside slide bounds'
  );

  const s2Doc = session.slideDomMap.get(2)!.slideDoc;
  const boxes = getSlideTextBoundingBoxesEmu(
    s2Doc,
    session.ast.slide_width_emu || 9144000,
    session.ast.slide_height_emu || 5143500
  );
  assert.ok(boxes.length >= 2, 'getSlideTextBoundingBoxesEmu must return composed group boxes');
});

test('Rich inline formatting supports **bold**, *italic*, ^sup^, ~sub~, \\n breaks, and external hyperlinks in rels', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'osce_deck.pptx');

  const plan: MutationPlan = {
    transcription_summary: 'Apply rich inline formatting and hyperlink',
    explanation_of_changes: 'Updated paragraph with bold, italic, sup, sub, newline, and hyperlink',
    text_mutations: [
      {
        node_id: 's1_sp2_p0',
        action: 'replace_text',
        new_text: '**Dose:** 10 mg/m^2^ *daily* for CO~2~\nSee [ESC Guidelines](https://www.escardio.org)',
      },
    ],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
    slide_additions: [],
  };

  const { updatedSession } = await applyMutationsToPptxAst(session, plan);
  const s1Doc = updatedSession.slideDomMap.get(1)!.slideDoc;
  const pTarget = Array.from(s1Doc.getElementsByTagName('a:p')).find((p) =>
    (p.textContent || '').includes('ESC Guidelines')
  );
  assert.ok(pTarget, 'Updated rich paragraph must exist');
  assert.ok(pTarget.getElementsByTagName('a:br').length >= 1, 'Expected <a:br> for newline');
  assert.ok(pTarget.getElementsByTagName('a:hlinkClick').length >= 1, 'Expected <a:hlinkClick> hyperlink');

  const rPrEls = Array.from(pTarget.getElementsByTagName('a:rPr'));
  assert.ok(rPrEls.some((r) => r.getAttribute('i') === '1'), 'Expected italic run i="1"');
  assert.ok(rPrEls.some((r) => r.getAttribute('baseline') === '30000'), 'Expected superscript baseline');
  assert.ok(rPrEls.some((r) => r.getAttribute('baseline') === '-25000'), 'Expected subscript baseline');

  const relsXml = updatedSession.slideDomMap.get(1)!.relsDoc.toString();
  assert.ok(relsXml.includes('https://www.escardio.org'), 'External hyperlink URL must be written into slide rels');
});

test('Package garbage collection removes orphaned slide XMLs, rels, and Content_Types overrides on slide delete & deck replacement', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'osce_deck.pptx');

  const deletePlan: MutationPlan = {
    transcription_summary: 'Delete Slide 4',
    explanation_of_changes: 'Deleted Slide 4 and garbage-collected orphaned parts',
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [{ action: 'delete', slide_number: 4 }],
    slide_additions: [],
  };

  const deletedXmlPath = session.ast.slides[3].xml_path; // slide 4's XML path
  const { updatedSession } = await applyMutationsToPptxAst(session, deletePlan);
  assert.equal(updatedSession.ast.slide_count, 3);

  const exportedBytes = await exportPptxSessionToUint8Array(updatedSession);
  const reloadedZip = await JSZip.loadAsync(exportedBytes);
  assert.equal(
    reloadedZip.file(deletedXmlPath),
    null,
    `Orphaned slide file ${deletedXmlPath} must be garbage-collected from ZIP`
  );

  const ctXml = await reloadedZip.file('[Content_Types].xml')!.async('string');
  assert.equal(
    ctXml.includes(`/${deletedXmlPath}`),
    false,
    '[Content_Types].xml must not keep stale Override for deleted slide'
  );
});

test('Speaker notes upsert, structural table mutations (add_row/add_col/create_table), and verificationReport', async () => {
  const bytes = await generateSampleClinicalOscePptx();
  const session = await buildPresentationAstFromPptx(bytes, 'osce_deck.pptx');

  const plan: MutationPlan = {
    transcription_summary: 'Add speaker notes, add table row + col, and test skipped ID audit',
    explanation_of_changes: 'Speaker notes and structural table update',
    text_mutations: [
      {
        node_id: 's99_nonexistent_p0',
        action: 'replace_text',
        new_text: 'Hallucinated ID test',
      },
    ],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
    slide_additions: [],
    speaker_note_mutations: [
      {
        slide_number: 1,
        notes_text: 'Emphasize 10-minute door-to-ECG benchmark during OSCE handover.',
      },
    ],
    table_structural_mutations: [
      {
        action: 'add_row',
        slide_number: 3,
        table_id: 's3_tbl1',
        row_values: ['D-dimer', '320 ng/mL', 'Negative'],
      },
      {
        action: 'add_col',
        slide_number: 3,
        table_id: 's3_tbl1',
        col_header: 'Flag',
        col_values: ['High', 'Normal', 'Low'],
      },
    ],
  };

  const { updatedSession, diffRecords, verificationReport } = await applyMutationsToPptxAst(
    session,
    plan
  );

  assert.equal(
    updatedSession.ast.slides[0].speaker_notes,
    'Emphasize 10-minute door-to-ECG benchmark during OSCE handover.'
  );
  assert.ok(updatedSession.ast.slides[0].notes_xml_path, 'Notes XML path must be registered');

  const tbl = updatedSession.ast.slides[2].tables[0];
  assert.equal(tbl.row_count, 4, 'Table row count must increase from 3 to 4');
  assert.equal(tbl.col_count, 4, 'Table col count must increase from 3 to 4');

  assert.ok(
    diffRecords.some((d) => d.type === 'speaker_notes'),
    'Diff records must include speaker_notes'
  );
  assert.ok(
    diffRecords.some((d) => d.type === 'table_structure'),
    'Diff records must include table_structure'
  );

  // Verify skipped hallucinated ID was caught by closed-loop verificationReport!
  assert.equal(verificationReport.passed, false);
  assert.deepEqual(verificationReport.skipped_node_ids, ['s99_nonexistent_p0']);

  // Also test native chart XML indexing & chart mutation
  const chartXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Door to Balloon Time</a:t></a:r></a:p></c:rich></c:tx></c:title>
    <c:plotArea>
      <c:barChart>
        <c:ser>
          <c:idx val="0"/>
          <c:tx><c:strRef><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Minutes</c:v></c:pt></c:strCache></c:strRef></c:tx>
          <c:cat><c:strRef><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt></c:strCache></c:strRef></c:cat>
          <c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>64</c:v></c:pt><c:pt idx="1"><c:v>58</c:v></c:pt></c:numCache></c:numRef></c:val>
        </c:ser>
      </c:barChart>
    </c:plotArea>
  </c:chart>
</c:chartSpace>`;
  updatedSession.zip.file('ppt/charts/chart1.xml', chartXml);
  const s1Doc = updatedSession.slideDomMap.get(1)!.slideDoc;
  const relsDoc = updatedSession.slideDomMap.get(1)!.relsDoc;
  const relEl = relsDoc.createElementNS(
    'http://schemas.openxmlformats.org/package/2006/relationships',
    'Relationship'
  );
  relEl.setAttribute('Id', 'rIdChart1');
  relEl.setAttribute(
    'Type',
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart'
  );
  relEl.setAttribute('Target', '../charts/chart1.xml');
  relsDoc.documentElement.appendChild(relEl);

  const gfXml = `<p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
    <p:nvGraphicFramePr><p:cNvPr id="777" name="Metrics Chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
    <p:xfrm><a:off x="4500000" y="1500000"/><a:ext cx="4000000" cy="2800000"/></p:xfrm>
    <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart1"/></a:graphicData></a:graphic>
  </p:graphicFrame>`;
  const parsedGf = new DOMParser().parseFromString(gfXml, 'application/xml').documentElement;
  assert.ok(parsedGf);
  const gfNode = s1Doc.importNode(parsedGf as unknown as Node, true);
  s1Doc.getElementsByTagName('p:spTree')[0].appendChild(gfNode);
  updatedSession.zip.file(updatedSession.slideDomMap.get(1)!.xmlPath, s1Doc.toString());
  updatedSession.zip.file(updatedSession.slideDomMap.get(1)!.relsPath, relsDoc.toString());

  const chartBytes = await exportPptxSessionToUint8Array(updatedSession);
  const chartSession = await buildPresentationAstFromPptx(chartBytes, 'with_chart.pptx');
  assert.equal(chartSession.ast.slides[0].charts.length, 1);
  assert.equal(chartSession.ast.slides[0].charts[0].chart_title, 'Door to Balloon Time');
  assert.deepEqual(chartSession.ast.slides[0].charts[0].series[0].values, [64, 58]);

  const chartPlan: MutationPlan = {
    transcription_summary: 'Update chart metrics',
    explanation_of_changes: 'Updated chart title and series values',
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
    slide_additions: [],
    chart_mutations: [
      {
        chart_id: 's1_cht1',
        slide_number: 1,
        chart_title: 'Updated PCI Target (min)',
        series: [{ series_index: 0, values: [48, 41] }],
      },
    ],
  };

  const afterChart = await applyMutationsToPptxAst(chartSession, chartPlan);
  assert.equal(afterChart.updatedSession.ast.slides[0].charts[0].chart_title, 'Updated PCI Target (min)');
  assert.deepEqual(afterChart.updatedSession.ast.slides[0].charts[0].series[0].values, [48, 41]);
  assert.equal(afterChart.verificationReport.passed, true);

  const directVerify = verifyMutatedPresentationAst(afterChart.updatedSession, {
    skippedNodeIds: ['s99_nonexistent'],
  });
  assert.equal(directVerify.verificationReport.passed, false);
  assert.deepEqual(directVerify.verificationReport.skipped_node_ids, ['s99_nonexistent']);
});







