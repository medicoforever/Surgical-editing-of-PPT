import React, { useState, useEffect } from 'react';
import { FileUp } from 'lucide-react';
import {
  BeautifyThemeId,
  ChartMutation,
  DiffChangeRecord,
  EditHistoryBatch,
  ImageReplacementSource,
  MutationPlan,
  ReferenceDocumentItem,
  SlideAddition,
  StudioOperationMode,
  SupportedGeminiModel,
  TableStructuralMutation,
  UploadedReplacementImage,
  VerificationReport,
  detectCloneNewTopicIntent,
} from './types/pptxAst';
import {
  PptxAstSession,
  buildPresentationAstFromPptx,
  exportPptxSessionToBlob,
  exportPptxSessionToUint8Array,
  runImageOnlyDeckOcrAndCrop,
} from './services/pptxAstService';
import {
  generateSampleSlideSharePdfBytes,
  recreatePptxSessionFromPdf,
} from './services/pdfToPptxService';
import {
  AudioInstructionInput,
  executePlanWithAutonomousVerification,
  generateSurgicalMutationPlan,
  requestAiGeneratedImage,
  requestVisionOcrForSlideImage,
} from './services/geminiPptxService';
import { parseReferenceDocumentFile } from './services/referenceDocParser';
import {
  RevisionMetadata,
  clearAllRevisionSnapshots,
  enforceRevisionRingBuffer,
  loadRevisionSnapshotBytes,
  saveRevisionSnapshotBytes,
} from './services/revisionStorageService';
import { generateSampleClinicalOscePptx } from './utils/samplePptxGenerator';
import { StudioViewTab, TopNavHeader } from './components/TopNavHeader';
import {
  MultimodalCommandStudio,
  ResultSummaryInfo,
} from './components/MultimodalCommandStudio';
import { LiveSlideCanvas } from './components/LiveSlideCanvas';
import { SlideAstExplorer } from './components/SlideAstExplorer';
import { VisualDiffLog } from './components/VisualDiffLog';
import { AstArchitectureView } from './components/AstArchitectureView';

function formatHumanReadableChanges(diffRecords: DiffChangeRecord[]): string[] {
  return diffRecords.map((d) => {
    if (d.type === 'replace_text' || d.type === 'set_table_cell') {
      return `Slide ${d.slide_number}: Updated text to "${d.after_value}"`;
    }
    if (d.type === 'insert_paragraph') {
      return `Slide ${d.slide_number}: Added bullet "${d.after_value}"`;
    }
    if (d.type === 'delete_paragraph') {
      return `Slide ${d.slide_number}: Removed "${d.before_value}"`;
    }
    if (d.type === 'add_slide') {
      return `Slide ${d.slide_number}: Added new slide (${d.after_value})`;
    }
    if (d.type === 'replace_image' || d.type === 'ai_generate_image') {
      return `Slide ${d.slide_number}: ${d.summary}`;
    }
    if (d.type === 'delete_image') {
      return `Slide ${d.slide_number}: Removed slide image`;
    }
    if (d.type === 'speaker_notes') {
      return `Slide ${d.slide_number}: Updated speaker notes`;
    }
    if (d.type === 'table_structure') {
      return `Slide ${d.slide_number}: ${d.summary}`;
    }
    if (d.type === 'update_chart') {
      return `Slide ${d.slide_number}: Updated chart data (${d.target_id})`;
    }
    if (d.type === 'beautify_slide') {
      return `Slide ${d.slide_number}: ${d.summary}`;
    }
    return `Slide ${d.slide_number}: ${d.summary}`;
  });
}

function makeEmptyPlan(summary: string, explanation: string): MutationPlan {
  return {
    transcription_summary: summary,
    explanation_of_changes: explanation,
    text_mutations: [],
    paragraph_insertions: [],
    image_deletions: [],
    image_replacements: [],
    slide_operations: [],
    slide_additions: [],
  };
}

export default function App() {
  const [darkMode, setDarkMode] = useState(true);
  const [activeTab, setActiveTab] = useState<StudioViewTab>('studio');
  const [selectedSlideNumber, setSelectedSlideNumber] = useState<number>(1);

  const [session, setSession] = useState<PptxAstSession | null>(null);
  const [revisionHistory, setRevisionHistory] = useState<RevisionMetadata[]>([]);
  const [editHistoryBatches, setEditHistoryBatches] = useState<EditHistoryBatch[]>([]);
  const [lastVerificationReport, setLastVerificationReport] =
    useState<VerificationReport | null>(null);

  const [selectedModel, setSelectedModel] = useState<SupportedGeminiModel>('gemini-3.8-flash');
  const [operationMode, setOperationMode] = useState<StudioOperationMode>('surgical-edit');
  const [beautifyTheme, setBeautifyTheme] = useState<BeautifyThemeId>('auto-harmonize');
  const [targetSlideCount, setTargetSlideCount] = useState<number>(15);

  const [instructionText, setInstructionText] = useState<string>('');
  const [audioData, setAudioData] = useState<AudioInstructionInput | null>(null);
  const [uploadedImages, setUploadedImages] = useState<UploadedReplacementImage[]>([]);

  // Grounding Inputs
  const [referenceDocs, setReferenceDocs] = useState<ReferenceDocumentItem[]>([]);
  const [referenceUrlsText, setReferenceUrlsText] = useState<string>('');
  const [useGoogleSearch, setUseGoogleSearch] = useState<boolean>(false);

  const [isBusy, setIsBusy] = useState<boolean>(false);
  const [executionStep, setExecutionStep] = useState<string | null>(null);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [isDraggingOverGlobal, setIsDraggingOverGlobal] = useState<boolean>(false);

  const [lastResultSummary, setLastResultSummary] = useState<ResultSummaryInfo | null>(null);

  useEffect(() => {
    const rootEl = document.documentElement;
    if (darkMode) {
      rootEl.classList.add('dark');
    } else {
      rootEl.classList.remove('dark');
    }
  }, [darkMode]);

  useEffect(() => {
    if (session && selectedSlideNumber > session.ast.slide_count) {
      setSelectedSlideNumber(Math.max(1, session.ast.slide_count));
    }
  }, [session, selectedSlideNumber]);

  const parsedReferenceUrls = referenceUrlsText
    .split('\n')
    .map((u) => u.trim())
    .filter((u) => /^https?:\/\//i.test(u));

  const pushRevisionSnapshot = async (
    currentSession: PptxAstSession,
    currentSummary: ResultSummaryInfo | null,
    prevHistory: RevisionMetadata[]
  ): Promise<RevisionMetadata[]> => {
    const preEditBytes = await exportPptxSessionToUint8Array(currentSession);
    const id = `rev_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
    await saveRevisionSnapshotBytes(id, preEditBytes);
    const meta: RevisionMetadata = {
      id,
      revisionNumber: prevHistory.length + 1,
      fileName: currentSession.fileName,
      sourceFormat: currentSession.ast.source_format || 'pptx',
      originalPdfName: currentSession.ast.original_pdf_name,
      summary: currentSummary,
      byteLength: preEditBytes.byteLength,
      createdAt: Date.now(),
    };
    return enforceRevisionRingBuffer([...prevHistory, meta]);
  };

  const triggerBrowserDownload = async (targetSession: PptxAstSession, revNum?: number) => {
    try {
      const blob = await exportPptxSessionToBlob(targetSession);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      const rawName = targetSession.ast.original_pdf_name || targetSession.fileName;
      const baseName = rawName.replace(/\.(pptx|pdf)$/i, '');
      const suffix = revNum && revNum > 0 ? `_modified_v${revNum}` : '_modified';
      a.href = url;
      a.download = `${baseName}${suffix}.pptx`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (err: any) {
      setErrorMessage(err?.message || 'Failed to download .pptx file');
    }
  };

  const loadRawDeckBuffer = async (
    arrayBuffer: ArrayBuffer | Uint8Array,
    fileName: string,
    isPdf: boolean
  ) => {
    setIsBusy(true);
    setErrorMessage(null);
    setLastResultSummary(null);
    setLastVerificationReport(null);
    setEditHistoryBatches([]);
    await clearAllRevisionSnapshots(revisionHistory);
    setRevisionHistory([]);

    try {
      if (isPdf) {
        setExecutionStep(`Recreating "${fileName}" as an editable PowerPoint (.pptx)...`);
        const recreatedSession = await recreatePptxSessionFromPdf(
          arrayBuffer,
          fileName,
          selectedModel,
          (msg) => setExecutionStep(msg),
          {
            ocrSlideFn: (url, pageNum) =>
              requestVisionOcrForSlideImage(url, pageNum, selectedModel),
          }
        );
        setSession(recreatedSession);
        setSelectedSlideNumber(1);

        if (instructionText.trim() || audioData || operationMode === 'beautify-deck') {
          const cloneCheck = detectCloneNewTopicIntent(instructionText);
          const activeMode =
            operationMode === 'surgical-edit' && cloneCheck.isClone
              ? 'clone-style-new-topic'
              : operationMode;
          const effectiveTargetSlides =
            cloneCheck.requestedSlideCount || targetSlideCount;
          if (activeMode === 'clone-style-new-topic' && operationMode !== 'clone-style-new-topic') {
            setOperationMode('clone-style-new-topic');
          }
          if (cloneCheck.requestedSlideCount) {
            setTargetSlideCount(cloneCheck.requestedSlideCount);
          }

          const nextHistory = await pushRevisionSnapshot(recreatedSession, null, []);
          setExecutionStep(`Applying your prompt with ${selectedModel}...`);
          const { plan, modelUsed } = await generateSurgicalMutationPlan({
            ast: recreatedSession.ast,
            instructionText,
            audioData,
            uploadedImages,
            model: selectedModel,
            operationMode: activeMode,
            beautifyTheme,
            targetSlideCount: effectiveTargetSlides,
            referenceDocs,
            referenceUrls: parsedReferenceUrls,
            useGoogleSearch,
            onProgress: (msg) => setExecutionStep(msg),
          });
          const { updatedSession, diffRecords, verificationReport } =
            await executePlanWithAutonomousVerification(recreatedSession, plan, {
              uploadedImages,
              operationMode: activeMode,
              beautifyTheme,
              model: selectedModel,
              originalPrompt: instructionText,
              onProgress: (msg) => setExecutionStep(msg),
            });

          const summaryInfo: ResultSummaryInfo = {
            summary:
              plan.transcription_summary ||
              `Recreated PDF and applied ${diffRecords.length} modification(s).`,
            details: plan.explanation_of_changes || '',
            changesCount: diffRecords.length,
            changeList: formatHumanReadableChanges(diffRecords),
            revisionNumber: 1,
            verificationReport,
            groundingCitations: plan.grounding_citations,
          };

          setRevisionHistory(nextHistory);
          setSession(updatedSession);
          setLastVerificationReport(verificationReport);
          setLastResultSummary(summaryInfo);
          setEditHistoryBatches([
            {
              batch_id: `batch_${Date.now()}`,
              timestamp: new Date().toLocaleTimeString(),
              model_used: modelUsed,
              user_instruction: instructionText || activeMode,
              transcription_summary: plan.transcription_summary,
              explanation_of_changes: plan.explanation_of_changes,
              changes: diffRecords,
              verification_report: verificationReport,
              grounding_citations: plan.grounding_citations,
            },
          ]);
          setInstructionText('');
          setAudioData(null);
        } else {
          setLastResultSummary({
            summary: `Recreated "${fileName}" (${recreatedSession.ast.slide_count} slides) as an editable PowerPoint deck.`,
            details: recreatedSession.ast.ocr_applied
              ? 'Scanned pages were processed with Vision OCR and figure segmentation. Preview slides on the right or enter edits below.'
              : 'Preview all slides live on the right, enter edits below, or click Download Final .pptx.',
            changesCount: recreatedSession.ast.slide_count,
            changeList: [],
            revisionNumber: 0,
          });
        }
      } else {
        setExecutionStep(`Reading presentation "${fileName}"...`);
        let parsedSession = await buildPresentationAstFromPptx(arrayBuffer, fileName);
        if (parsedSession.ast.is_image_only) {
          setExecutionStep('Detected image-only .pptx — running Vision OCR & figure segmentation...');
          try {
            parsedSession = await runImageOnlyDeckOcrAndCrop(
              parsedSession,
              (url, slideNum) => requestVisionOcrForSlideImage(url, slideNum, selectedModel),
              (msg) => setExecutionStep(msg)
            );
          } catch {
            // Retain image-only fallback if server OCR key is unavailable
          }
        } else {
          parsedSession.ast.source_format = 'pptx';
        }
        setSession(parsedSession);
        setSelectedSlideNumber(1);
      }
    } catch (err: any) {
      setErrorMessage(
        err?.message || 'Unable to process file. Please upload a valid .pptx or .pdf file.'
      );
    } finally {
      setIsBusy(false);
      setExecutionStep(null);
    }
  };

  const handleUploadFile = async (file: File) => {
    const lowerName = file.name.toLowerCase();
    const isPdf = lowerName.endsWith('.pdf') || file.type === 'application/pdf';
    const buffer = await file.arrayBuffer();
    await loadRawDeckBuffer(buffer, file.name, isPdf);
  };

  const handleLoadSampleDeck = async () => {
    setIsBusy(true);
    setExecutionStep('Generating Sample Clinical OSCE Deck (16 Slides)...');
    try {
      const sampleBytes = await generateSampleClinicalOscePptx();
      await loadRawDeckBuffer(sampleBytes, 'OSCE_Cardiology_Sample_16Slides.pptx', false);
    } catch (err: any) {
      setErrorMessage(err?.message || 'Failed to load sample OSCE deck.');
      setIsBusy(false);
      setExecutionStep(null);
    }
  };

  const handleLoadSamplePdf = async () => {
    setIsBusy(true);
    setExecutionStep('Generating Sample SlideShare PDF...');
    try {
      const pdfBytes = generateSampleSlideSharePdfBytes();
      await loadRawDeckBuffer(pdfBytes, 'Acute_Stroke_Protocol_SlideShare.pdf', true);
    } catch (err: any) {
      setErrorMessage(err?.message || 'Failed to load sample PDF.');
      setIsBusy(false);
      setExecutionStep(null);
    }
  };

  const handleUndoLastRevision = async () => {
    if (revisionHistory.length === 0 || isBusy) return;
    setIsBusy(true);
    setErrorMessage(null);
    try {
      const prevMeta = revisionHistory[revisionHistory.length - 1];
      const bytes = await loadRevisionSnapshotBytes(prevMeta.id);
      if (!bytes) {
        throw new Error('Revision snapshot expired from storage.');
      }
      const restoredSession = await buildPresentationAstFromPptx(bytes, prevMeta.fileName);
      restoredSession.ast.source_format = prevMeta.sourceFormat;
      restoredSession.ast.original_pdf_name = prevMeta.originalPdfName;
      setSession(restoredSession);
      setRevisionHistory((prev) => prev.slice(0, -1));
      setLastResultSummary(prevMeta.summary);
    } catch (err: any) {
      setErrorMessage(err?.message || 'Failed to undo last modification.');
    } finally {
      setIsBusy(false);
    }
  };

  const handleResetToOriginalFile = async () => {
    if (revisionHistory.length === 0 || isBusy) return;
    setIsBusy(true);
    setErrorMessage(null);
    try {
      const originalMeta = revisionHistory[0];
      const bytes = await loadRevisionSnapshotBytes(originalMeta.id);
      if (!bytes) {
        throw new Error('Original snapshot unavailable.');
      }
      const restoredSession = await buildPresentationAstFromPptx(bytes, originalMeta.fileName);
      restoredSession.ast.source_format = originalMeta.sourceFormat;
      restoredSession.ast.original_pdf_name = originalMeta.originalPdfName;
      setSession(restoredSession);
      await clearAllRevisionSnapshots(revisionHistory);
      setRevisionHistory([]);
      setEditHistoryBatches([]);
      setLastVerificationReport(null);
      setLastResultSummary(originalMeta.summary);
    } catch (err: any) {
      setErrorMessage(err?.message || 'Failed to reset to original presentation.');
    } finally {
      setIsBusy(false);
    }
  };

  const handleClearFile = async () => {
    await clearAllRevisionSnapshots(revisionHistory);
    setSession(null);
    setRevisionHistory([]);
    setEditHistoryBatches([]);
    setLastVerificationReport(null);
    setLastResultSummary(null);
    setErrorMessage(null);
  };

  const handleResetAll = async () => {
    await clearAllRevisionSnapshots(revisionHistory);
    setSession(null);
    setRevisionHistory([]);
    setEditHistoryBatches([]);
    setLastVerificationReport(null);
    setInstructionText('');
    setAudioData(null);
    setUploadedImages([]);
    setReferenceDocs([]);
    setReferenceUrlsText('');
    setUseGoogleSearch(false);
    setLastResultSummary(null);
    setErrorMessage(null);
  };

  const handleAddUploadedImages = (files: FileList | File[]) => {
    Array.from(files).forEach((file) => {
      const reader = new FileReader();
      reader.onloadend = () => {
        const dataUrl = String(reader.result || '');
        const base64Data = dataUrl.includes(',') ? dataUrl.split(',')[1] : dataUrl;
        setUploadedImages((prev) => [
          ...prev,
          {
            id: `uimg_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
            name: file.name,
            mimeType: file.type || 'image/png',
            dataUrl,
            base64Data,
          },
        ]);
      };
      reader.readAsDataURL(file);
    });
  };

  const handleGenerateAiImage = async (prompt: string, webSearch: boolean) => {
    setErrorMessage(null);
    try {
      const res = await requestAiGeneratedImage({
        kind: webSearch ? 'web_search' : 'generate',
        prompt,
        aspectRatio: '16:9',
      });
      setUploadedImages((prev) => [
        ...prev,
        {
          id: `uimg_ai_${Date.now()}`,
          name: `${prompt.slice(0, 24).replace(/\s+/g, '_')}.png`,
          mimeType: res.mimeType,
          dataUrl: res.dataUrl,
          base64Data: res.base64Data,
        },
      ]);
    } catch (err: any) {
      setErrorMessage(err?.message || 'AI image generation failed.');
    }
  };

  const handleAddReferenceDocs = async (files: FileList | File[]) => {
    setErrorMessage(null);
    for (const f of Array.from(files)) {
      try {
        const parsed = await parseReferenceDocumentFile(f);
        setReferenceDocs((prev) => [...prev, parsed]);
      } catch (err: any) {
        setErrorMessage(`Could not parse "${f.name}": ${err?.message || 'Unsupported format'}`);
      }
    }
  };

  const handleExecuteSurgicalEdits = async () => {
    if (!session) return;

    setIsBusy(true);
    setErrorMessage(null);
    const nextRevisionNumber = revisionHistory.length + 1;
    setExecutionStep(
      `Step 1/3: Planning modification #${nextRevisionNumber} across ${session.ast.slide_count} slides with ${selectedModel}...`
    );

    try {
      const nextHistory = await pushRevisionSnapshot(
        session,
        lastResultSummary,
        revisionHistory
      );

      const cloneIntent = detectCloneNewTopicIntent(instructionText);
      const effectiveOperationMode =
        operationMode === 'surgical-edit' && cloneIntent.isClone
          ? 'clone-style-new-topic'
          : operationMode;
      const effectiveTargetSlideCount = cloneIntent.requestedSlideCount || targetSlideCount;

      if (cloneIntent.isClone && operationMode !== 'clone-style-new-topic') {
        setOperationMode('clone-style-new-topic');
      }
      if (cloneIntent.requestedSlideCount && targetSlideCount !== cloneIntent.requestedSlideCount) {
        setTargetSlideCount(cloneIntent.requestedSlideCount);
      }

      const { plan, modelUsed } = await generateSurgicalMutationPlan({
        ast: session.ast,
        instructionText,
        audioData,
        uploadedImages,
        model: selectedModel,
        operationMode: effectiveOperationMode,
        beautifyTheme,
        targetSlideCount: effectiveTargetSlideCount,
        referenceDocs,
        referenceUrls: parsedReferenceUrls,
        useGoogleSearch,
        onProgress: (msg) => setExecutionStep(`Step 1/3: ${msg}`),
      });

      setExecutionStep('Step 2/3: Patching OpenXML DOM & verifying spatial integrity...');
      const { updatedSession, diffRecords, verificationReport } =
        await executePlanWithAutonomousVerification(session, plan, {
          uploadedImages,
          operationMode: effectiveOperationMode,
          beautifyTheme,
          model: selectedModel,
          originalPrompt: instructionText,
          onProgress: (msg) => setExecutionStep(`Step 2/3: ${msg}`),
        });

      const newSummary: ResultSummaryInfo = {
        summary:
          plan.transcription_summary ||
          `Modification #${nextRevisionNumber} complete (${diffRecords.length} update(s) applied).`,
        details: plan.explanation_of_changes || '',
        changesCount: diffRecords.length,
        changeList: formatHumanReadableChanges(diffRecords),
        revisionNumber: nextRevisionNumber,
        verificationReport,
        groundingCitations: plan.grounding_citations,
      };

      setRevisionHistory(nextHistory);
      setSession(updatedSession);
      setLastVerificationReport(verificationReport);
      setLastResultSummary(newSummary);
      setEditHistoryBatches((prev) => [
        {
          batch_id: `batch_${Date.now()}`,
          timestamp: new Date().toLocaleTimeString(),
          model_used: modelUsed,
          user_instruction: instructionText || effectiveOperationMode,
          transcription_summary: plan.transcription_summary,
          explanation_of_changes: plan.explanation_of_changes,
          changes: diffRecords,
          verification_report: verificationReport,
          grounding_citations: plan.grounding_citations,
        },
        ...prev,
      ]);

      setInstructionText('');
      setAudioData(null);
    } catch (err: any) {
      setErrorMessage(err?.message || 'Failed to modify presentation.');
    } finally {
      setIsBusy(false);
      setExecutionStep(null);
    }
  };

  /**
   * Shared manual AST/Canvas mutation executor (zero auto-download; updates live preview + diff log)
   */
  const executeManualPlan = async (plan: MutationPlan, label: string) => {
    if (!session || isBusy) return;
    setIsBusy(true);
    setErrorMessage(null);
    setExecutionStep(`Applying manual edit: ${label}...`);
    try {
      const nextHistory = await pushRevisionSnapshot(
        session,
        lastResultSummary,
        revisionHistory
      );
      const { updatedSession, diffRecords, verificationReport } =
        await executePlanWithAutonomousVerification(session, plan, {
          uploadedImages,
          enableAiRepairPass: false,
          onProgress: (msg) => setExecutionStep(msg),
        });

      const nextRev = nextHistory.length;
      setRevisionHistory(nextHistory);
      setSession(updatedSession);
      setLastVerificationReport(verificationReport);
      setLastResultSummary({
        summary: plan.transcription_summary,
        details: plan.explanation_of_changes,
        changesCount: diffRecords.length,
        changeList: formatHumanReadableChanges(diffRecords),
        revisionNumber: nextRev,
        verificationReport,
      });
      setEditHistoryBatches((prev) => [
        {
          batch_id: `manual_${Date.now()}`,
          timestamp: new Date().toLocaleTimeString(),
          model_used: 'manual-ast-editor',
          user_instruction: label,
          transcription_summary: plan.transcription_summary,
          explanation_of_changes: plan.explanation_of_changes,
          changes: diffRecords,
          verification_report: verificationReport,
        },
        ...prev,
      ]);
    } catch (err: any) {
      setErrorMessage(err?.message || 'Manual OpenXML mutation failed.');
    } finally {
      setIsBusy(false);
      setExecutionStep(null);
    }
  };

  const handleDownloadModifiedPptx = async () => {
    if (!session) return;
    await triggerBrowserDownload(session, revisionHistory.length);
  };

  return (
    <div
      id="top"
      onDragOver={(e) => {
        e.preventDefault();
        setIsDraggingOverGlobal(true);
      }}
      onDragLeave={(e) => {
        if (e.currentTarget === e.target) {
          setIsDraggingOverGlobal(false);
        }
      }}
      onDrop={(e) => {
        e.preventDefault();
        setIsDraggingOverGlobal(false);
        const file = Array.from(e.dataTransfer.files).find((f) => {
          const lower = f.name.toLowerCase();
          return lower.endsWith('.pptx') || lower.endsWith('.pdf');
        });
        if (file) {
          handleUploadFile(file);
        }
      }}
      className="min-h-screen flex flex-col bg-slate-100 dark:bg-slate-950 text-slate-900 dark:text-slate-100"
    >
      <TopNavHeader
        activeTab={activeTab}
        onSelectTab={setActiveTab}
        hasPresentation={Boolean(session)}
        diffPassesCount={editHistoryBatches.length}
        darkMode={darkMode}
        onToggleDarkMode={() => setDarkMode((d) => !d)}
        onDownloadPptx={handleDownloadModifiedPptx}
      />

      {isDraggingOverGlobal && (
        <div className="fixed inset-0 z-50 bg-blue-950/80 backdrop-blur-xs flex items-center justify-center p-8 pointer-events-none">
          <div className="max-w-md w-full p-8 rounded-2xl border-2 border-dashed border-blue-400 bg-slate-900 text-center space-y-3">
            <FileUp className="w-10 h-10 text-blue-400 mx-auto" />
            <h2 className="text-lg font-bold text-white">Drop your .pptx or .pdf file here</h2>
          </div>
        </div>
      )}

      <main className="flex-1 flex flex-col">
        {activeTab === 'architecture' ? (
          <AstArchitectureView onBackToWorkspace={() => setActiveTab('studio')} />
        ) : !session ? (
          activeTab === 'studio' ? (
            <MultimodalCommandStudio
              hasFile={false}
              fileName=""
              sourceFormat="pptx"
              slideCount={0}
              revisionCount={0}
              canUndoRevision={false}
              onUndoLastRevision={handleUndoLastRevision}
              onResetToOriginalFile={handleResetToOriginalFile}
              onResetAll={handleResetAll}
              onSelectFile={handleUploadFile}
              onLoadSampleDeck={handleLoadSampleDeck}
              onLoadSamplePdf={handleLoadSamplePdf}
              onClearFile={handleClearFile}
              selectedModel={selectedModel}
              onSelectModel={setSelectedModel}
              operationMode={operationMode}
              onSelectOperationMode={setOperationMode}
              beautifyTheme={beautifyTheme}
              onSelectBeautifyTheme={setBeautifyTheme}
              targetSlideCount={targetSlideCount}
              onChangeTargetSlideCount={setTargetSlideCount}
              instructionText={instructionText}
              onChangeInstructionText={setInstructionText}
              audioData={audioData}
              onChangeAudioData={setAudioData}
              uploadedImages={uploadedImages}
              onAddUploadedImages={handleAddUploadedImages}
              onRemoveUploadedImage={(id) =>
                setUploadedImages((prev) => prev.filter((img) => img.id !== id))
              }
              onGenerateAiImage={handleGenerateAiImage}
              referenceDocs={referenceDocs}
              onAddReferenceDocs={handleAddReferenceDocs}
              onRemoveReferenceDoc={(id) =>
                setReferenceDocs((prev) => prev.filter((d) => d.id !== id))
              }
              referenceUrlsText={referenceUrlsText}
              onChangeReferenceUrlsText={setReferenceUrlsText}
              useGoogleSearch={useGoogleSearch}
              onToggleGoogleSearch={setUseGoogleSearch}
              onExecuteSurgicalEdits={handleExecuteSurgicalEdits}
              onDownloadPptx={handleDownloadModifiedPptx}
              isExecuting={isBusy}
              executionStep={executionStep}
              errorMessage={errorMessage}
              lastResultSummary={lastResultSummary}
            />
          ) : (
            <div className="max-w-xl mx-auto my-12 p-8 rounded-2xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 text-center space-y-4">
              <h2 className="text-base font-bold text-slate-900 dark:text-slate-100">
                No Active Presentation Loaded
              </h2>
              <p className="text-xs text-slate-500 dark:text-slate-400">
                Load a PowerPoint (.pptx) or PDF (.pdf) deck in Studio, or open a sample deck to inspect live AST nodes and diff logs.
              </p>
              <div className="flex flex-wrap justify-center gap-2">
                <button
                  type="button"
                  onClick={() => setActiveTab('studio')}
                  className="px-4 py-2 text-xs font-semibold text-white bg-blue-600 hover:bg-blue-500 rounded-lg cursor-pointer"
                >
                  Open Studio Upload
                </button>
                <button
                  type="button"
                  onClick={handleLoadSampleDeck}
                  className="px-4 py-2 text-xs font-medium text-slate-700 dark:text-slate-200 bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 rounded-lg cursor-pointer"
                >
                  Load Sample OSCE Deck
                </button>
              </div>
            </div>
          )
        ) : (
          <div className="max-w-[1600px] w-full mx-auto px-4 sm:px-6 py-5 grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
            {/* Left Workspace Panel */}
            <div className="lg:col-span-6 min-w-0">
              {activeTab === 'studio' && (
                <MultimodalCommandStudio
                  hasFile={true}
                  fileName={session.ast.original_pdf_name || session.fileName}
                  sourceFormat={session.ast.source_format || 'pptx'}
                  slideCount={session.ast.slide_count}
                  revisionCount={revisionHistory.length}
                  canUndoRevision={revisionHistory.length > 0}
                  onUndoLastRevision={handleUndoLastRevision}
                  onResetToOriginalFile={handleResetToOriginalFile}
                  onResetAll={handleResetAll}
                  onSelectFile={handleUploadFile}
                  onLoadSampleDeck={handleLoadSampleDeck}
                  onLoadSamplePdf={handleLoadSamplePdf}
                  onClearFile={handleClearFile}
                  selectedModel={selectedModel}
                  onSelectModel={setSelectedModel}
                  operationMode={operationMode}
                  onSelectOperationMode={setOperationMode}
                  beautifyTheme={beautifyTheme}
                  onSelectBeautifyTheme={setBeautifyTheme}
                  targetSlideCount={targetSlideCount}
                  onChangeTargetSlideCount={setTargetSlideCount}
                  instructionText={instructionText}
                  onChangeInstructionText={setInstructionText}
                  audioData={audioData}
                  onChangeAudioData={setAudioData}
                  uploadedImages={uploadedImages}
                  onAddUploadedImages={handleAddUploadedImages}
                  onRemoveUploadedImage={(id) =>
                    setUploadedImages((prev) => prev.filter((img) => img.id !== id))
                  }
                  onGenerateAiImage={handleGenerateAiImage}
                  referenceDocs={referenceDocs}
                  onAddReferenceDocs={handleAddReferenceDocs}
                  onRemoveReferenceDoc={(id) =>
                    setReferenceDocs((prev) => prev.filter((d) => d.id !== id))
                  }
                  referenceUrlsText={referenceUrlsText}
                  onChangeReferenceUrlsText={setReferenceUrlsText}
                  useGoogleSearch={useGoogleSearch}
                  onToggleGoogleSearch={setUseGoogleSearch}
                  onExecuteSurgicalEdits={handleExecuteSurgicalEdits}
                  onDownloadPptx={handleDownloadModifiedPptx}
                  isExecuting={isBusy}
                  executionStep={executionStep}
                  errorMessage={errorMessage}
                  lastResultSummary={lastResultSummary}
                />
              )}

              {activeTab === 'explorer' && (
                <div className="rounded-2xl border border-slate-200 dark:border-slate-800 overflow-hidden h-[calc(100vh-6.5rem)]">
                  <SlideAstExplorer
                    ast={session.ast}
                    selectedSlideNumber={selectedSlideNumber}
                    onSelectSlide={setSelectedSlideNumber}
                    onUploadFile={handleUploadFile}
                    onLoadSampleDeck={handleLoadSampleDeck}
                    onLoadSamplePdf={handleLoadSamplePdf}
                    onManualReplaceText={async (nodeId, newText, bold) => {
                      const plan = makeEmptyPlan(
                        `Updated ${nodeId}`,
                        `Manually edited paragraph ${nodeId}.`
                      );
                      plan.text_mutations = [
                        { node_id: nodeId, action: 'replace_text', new_text: newText, bold },
                      ];
                      await executeManualPlan(plan, `Edit ${nodeId}`);
                    }}
                    onManualDeleteParagraph={async (nodeId) => {
                      const plan = makeEmptyPlan(
                        `Deleted ${nodeId}`,
                        `Deleted paragraph ${nodeId}.`
                      );
                      plan.text_mutations = [{ node_id: nodeId, action: 'delete_paragraph' }];
                      await executeManualPlan(plan, `Delete ${nodeId}`);
                    }}
                    onManualInsertParagraph={async (afterNodeId, text, bold) => {
                      const plan = makeEmptyPlan(
                        `Inserted paragraph after ${afterNodeId}`,
                        `Cloned and inserted bullet after ${afterNodeId}.`
                      );
                      plan.paragraph_insertions = [{ after_node_id: afterNodeId, text, bold }];
                      await executeManualPlan(plan, `Insert after ${afterNodeId}`);
                    }}
                    onManualUpdateTableCell={async (cellId, newText, bold) => {
                      const plan = makeEmptyPlan(
                        `Updated table cell ${cellId}`,
                        `Edited cell ${cellId}.`
                      );
                      plan.text_mutations = [
                        { node_id: cellId, action: 'set_table_cell', new_text: newText, bold },
                      ];
                      await executeManualPlan(plan, `Update ${cellId}`);
                    }}
                    onManualTableStructure={async (mutation: TableStructuralMutation) => {
                      const plan = makeEmptyPlan(
                        `Table ${mutation.action} on Slide ${mutation.slide_number}`,
                        `Applied structural table operation ${mutation.action}.`
                      );
                      plan.table_structural_mutations = [mutation];
                      await executeManualPlan(plan, `Table ${mutation.action}`);
                    }}
                    onManualUpdateChart={async (mutation: ChartMutation) => {
                      const plan = makeEmptyPlan(
                        `Updated Chart ${mutation.chart_id}`,
                        `Modified chart series values on Slide ${mutation.slide_number}.`
                      );
                      plan.chart_mutations = [mutation];
                      await executeManualPlan(plan, `Update Chart ${mutation.chart_id}`);
                    }}
                    onManualSaveSpeakerNotes={async (slideNumber, notesText) => {
                      const plan = makeEmptyPlan(
                        `Updated Slide ${slideNumber} Speaker Notes`,
                        `Saved speaker notes XML on Slide ${slideNumber}.`
                      );
                      plan.speaker_note_mutations = [
                        { slide_number: slideNumber, notes_text: notesText },
                      ];
                      await executeManualPlan(plan, `Notes Slide ${slideNumber}`);
                    }}
                    onManualDeleteImage={async (picId) => {
                      const plan = makeEmptyPlan(
                        `Deleted image ${picId}`,
                        `Removed <p:pic> ${picId} from slide DOM.`
                      );
                      plan.image_deletions = [{ pic_id: picId }];
                      await executeManualPlan(plan, `Delete ${picId}`);
                    }}
                    onManualReplaceImage={async (
                      picId: string,
                      source: ImageReplacementSource,
                      promptOrIndex?: string | number
                    ) => {
                      const plan = makeEmptyPlan(
                        `Replaced image ${picId}`,
                        `Replaced ${picId} via ${source}.`
                      );
                      plan.image_replacements = [
                        {
                          pic_id: picId,
                          slide_number: selectedSlideNumber,
                          source,
                          ...(typeof promptOrIndex === 'number'
                            ? { uploaded_image_index: promptOrIndex }
                            : source === 'web_search'
                              ? { web_query: String(promptOrIndex || '') }
                              : source === 'generate'
                                ? { image_prompt: String(promptOrIndex || '') }
                                : {}),
                        },
                      ];
                      await executeManualPlan(plan, `Replace ${picId}`);
                    }}
                    onManualSlideOperation={async (action, slideNumber, targetPosition) => {
                      const plan = makeEmptyPlan(
                        `Slide ${action} on Slide ${slideNumber}`,
                        `Executed slide ${action}.`
                      );
                      plan.slide_operations = [
                        { action, slide_number: slideNumber, target_position: targetPosition },
                      ];
                      await executeManualPlan(plan, `Slide ${action} ${slideNumber}`);
                    }}
                    onManualAddSlideSameLayout={async (addition: SlideAddition) => {
                      const plan = makeEmptyPlan(
                        `Added Slide "${addition.new_title}"`,
                        `Cloned template Slide ${addition.template_slide_number}.`
                      );
                      plan.slide_additions = [addition];
                      await executeManualPlan(plan, `Add Slide ${addition.new_title}`);
                    }}
                    uploadedImages={uploadedImages}
                    isBusy={isBusy}
                  />
                </div>
              )}

              {activeTab === 'diff' && (
                <div className="rounded-2xl border border-slate-200 dark:border-slate-800 overflow-hidden h-[calc(100vh-6.5rem)]">
                  <VisualDiffLog
                    historyBatches={editHistoryBatches}
                    activeSlide={
                      session.ast.slides.find((s) => s.slide_number === selectedSlideNumber) ||
                      session.ast.slides[0]
                    }
                    onSelectSlide={setSelectedSlideNumber}
                    onDownloadPptx={handleDownloadModifiedPptx}
                    onResetToInitial={handleResetToOriginalFile}
                  />
                </div>
              )}
            </div>

            {/* Right Sticky Live 16:9 Workspace Preview */}
            <div className="lg:col-span-6 lg:sticky lg:top-[4.5rem]">
              <LiveSlideCanvas
                ast={session.ast}
                selectedSlideNumber={selectedSlideNumber}
                onSelectSlide={setSelectedSlideNumber}
                onSaveSpeakerNotes={async (slideNumber, notesText) => {
                  const plan = makeEmptyPlan(
                    `Updated Slide ${slideNumber} Speaker Notes`,
                    `Updated <p:notes> XML on Slide ${slideNumber}.`
                  );
                  plan.speaker_note_mutations = [
                    { slide_number: slideNumber, notes_text: notesText },
                  ];
                  await executeManualPlan(plan, `Notes Slide ${slideNumber}`);
                }}
                lastVerificationReport={lastVerificationReport}
                isBusy={isBusy}
              />
            </div>
          </div>
        )}
      </main>
    </div>
  );
}
