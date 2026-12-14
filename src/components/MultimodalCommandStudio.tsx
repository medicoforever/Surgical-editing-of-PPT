import React, { useState, useRef, useEffect } from 'react';
import {
  Mic,
  Square,
  Upload,
  ImagePlus,
  Trash2,
  Wand2,
  Volume2,
  Loader2,
  AlertCircle,
  FileUp,
  CheckCircle2,
  Download,
  RefreshCw,
  Undo2,
  RotateCcw,
  PlusCircle,
  ArrowUpRight,
  ExternalLink,
  Sparkles,
  CopyPlus,
  Layers,
  FileText,
  Globe,
  BookOpen,
  ChevronDown,
  ChevronUp,
} from 'lucide-react';
import {
  AI_IMAGE_GENERATION_MODEL,
  AI_MODELS,
  BEAUTIFY_THEMES,
  BeautifyThemeId,
  GroundingCitation,
  ReferenceDocumentItem,
  StudioOperationMode,
  SupportedGeminiModel,
  UploadedReplacementImage,
  VerificationReport,
} from '../types/pptxAst';
import { AudioInstructionInput } from '../services/geminiPptxService';

export interface ResultSummaryInfo {
  summary: string;
  details: string;
  changesCount: number;
  changeList: string[];
  revisionNumber: number;
  verificationReport?: VerificationReport;
  groundingCitations?: GroundingCitation[];
}

function getOrdinalLabel(oneBasedIndex: number): string {
  const mod10 = oneBasedIndex % 10;
  const mod100 = oneBasedIndex % 100;
  if (mod10 === 1 && mod100 !== 11) return `${oneBasedIndex}st`;
  if (mod10 === 2 && mod100 !== 12) return `${oneBasedIndex}nd`;
  if (mod10 === 3 && mod100 !== 13) return `${oneBasedIndex}rd`;
  return `${oneBasedIndex}th`;
}

interface MultimodalCommandStudioProps {
  hasFile: boolean;
  fileName: string;
  sourceFormat: 'pptx' | 'pdf' | 'image-pptx';
  slideCount: number;
  revisionCount: number;
  canUndoRevision: boolean;
  onUndoLastRevision: () => void;
  onResetToOriginalFile: () => void;
  onResetAll: () => void;
  onSelectFile: (file: File) => void;
  onLoadSampleDeck: () => void;
  onLoadSamplePdf: () => void;
  onClearFile: () => void;
  selectedModel: SupportedGeminiModel;
  onSelectModel: (model: SupportedGeminiModel) => void;
  operationMode: StudioOperationMode;
  onSelectOperationMode: (mode: StudioOperationMode) => void;
  beautifyTheme: BeautifyThemeId;
  onSelectBeautifyTheme: (theme: BeautifyThemeId) => void;
  targetSlideCount: number;
  onChangeTargetSlideCount: (count: number) => void;
  instructionText: string;
  onChangeInstructionText: (text: string) => void;
  audioData: AudioInstructionInput | null;
  onChangeAudioData: (audio: AudioInstructionInput | null) => void;
  uploadedImages: UploadedReplacementImage[];
  onAddUploadedImages: (files: FileList | File[]) => void;
  onRemoveUploadedImage: (id: string) => void;
  onGenerateAiImage: (prompt: string, useWebSearch: boolean) => Promise<void>;
  referenceDocs: ReferenceDocumentItem[];
  onAddReferenceDocs: (files: FileList | File[]) => Promise<void>;
  onRemoveReferenceDoc: (id: string) => void;
  referenceUrlsText: string;
  onChangeReferenceUrlsText: (text: string) => void;
  useGoogleSearch: boolean;
  onToggleGoogleSearch: (enabled: boolean) => void;
  onExecuteSurgicalEdits: () => Promise<void>;
  onDownloadPptx: () => void;
  isExecuting: boolean;
  executionStep: string | null;
  errorMessage: string | null;
  lastResultSummary: ResultSummaryInfo | null;
}

export const MultimodalCommandStudio: React.FC<MultimodalCommandStudioProps> = ({
  hasFile,
  fileName,
  sourceFormat,
  slideCount,
  revisionCount,
  canUndoRevision,
  onUndoLastRevision,
  onResetToOriginalFile,
  onResetAll,
  onSelectFile,
  onLoadSampleDeck,
  onLoadSamplePdf,
  onClearFile,
  selectedModel,
  onSelectModel,
  operationMode,
  onSelectOperationMode,
  beautifyTheme,
  onSelectBeautifyTheme,
  targetSlideCount,
  onChangeTargetSlideCount,
  instructionText,
  onChangeInstructionText,
  audioData,
  onChangeAudioData,
  uploadedImages,
  onAddUploadedImages,
  onRemoveUploadedImage,
  onGenerateAiImage,
  referenceDocs,
  onAddReferenceDocs,
  onRemoveReferenceDoc,
  referenceUrlsText,
  onChangeReferenceUrlsText,
  useGoogleSearch,
  onToggleGoogleSearch,
  onExecuteSurgicalEdits,
  onDownloadPptx,
  isExecuting,
  executionStep,
  errorMessage,
  lastResultSummary,
}) => {
  const [isRecording, setIsRecording] = useState(false);
  const [recordingSeconds, setRecordingSeconds] = useState(0);
  const [elapsedBusySeconds, setElapsedBusySeconds] = useState(0);
  const [waveformBars, setWaveformBars] = useState<number[]>(
    Array.from({ length: 24 }, () => 15)
  );
  const [micError, setMicError] = useState<string | null>(null);
  const [audioPreviewUrl, setAudioPreviewUrl] = useState<string | null>(null);

  const [showGroundingPanel, setShowGroundingPanel] = useState(false);
  const [showAiImagePanel, setShowAiImagePanel] = useState(false);
  const [aiImagePrompt, setAiImagePrompt] = useState('');
  const [aiImageWebSearch, setAiImageWebSearch] = useState(false);
  const [isGeneratingAiImage, setIsGeneratingAiImage] = useState(false);

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const promptTextareaRef = useRef<HTMLTextAreaElement | null>(null);
  const promptSectionRef = useRef<HTMLElement | null>(null);
  const mediaRecorderRef = useRef<MediaRecorder | null>(null);
  const audioChunksRef = useRef<Blob[]>([]);
  const timerIntervalRef = useRef<number | null>(null);
  const animFrameRef = useRef<number | null>(null);
  const audioCtxRef = useRef<AudioContext | null>(null);

  useEffect(() => {
    return () => {
      if (timerIntervalRef.current) window.clearInterval(timerIntervalRef.current);
      if (animFrameRef.current) window.cancelAnimationFrame(animFrameRef.current);
      if (audioCtxRef.current) audioCtxRef.current.close().catch(() => {});
    };
  }, []);

  useEffect(() => {
    if (!isExecuting) {
      setElapsedBusySeconds(0);
      return;
    }
    setElapsedBusySeconds(0);
    const id = window.setInterval(() => {
      setElapsedBusySeconds((s) => s + 1);
    }, 1000);
    return () => window.clearInterval(id);
  }, [isExecuting]);

  useEffect(() => {
    if (!audioData && audioPreviewUrl) {
      URL.revokeObjectURL(audioPreviewUrl);
      setAudioPreviewUrl(null);
    }
  }, [audioData, audioPreviewUrl]);

  const formatTimer = (secs: number) => {
    const mins = Math.floor(secs / 60);
    const rem = secs % 60;
    return `${String(mins).padStart(2, '0')}:${String(rem).padStart(2, '0')}`;
  };

  const startMicrophoneRecording = async () => {
    setMicError(null);
    try {
      const stream = await navigator.mediaDevices.getUserMedia({ audio: true });
      const mimeType = MediaRecorder.isTypeSupported('audio/webm;codecs=opus')
        ? 'audio/webm'
        : MediaRecorder.isTypeSupported('audio/mp4')
          ? 'audio/mp4'
          : '';

      const recorder = mimeType
        ? new MediaRecorder(stream, { mimeType })
        : new MediaRecorder(stream);

      audioChunksRef.current = [];

      const audioCtx = new AudioContext();
      audioCtxRef.current = audioCtx;
      const source = audioCtx.createMediaStreamSource(stream);
      const analyser = audioCtx.createAnalyser();
      analyser.fftSize = 64;
      source.connect(analyser);
      const dataArray = new Uint8Array(analyser.frequencyBinCount);

      const updateWaveform = () => {
        analyser.getByteFrequencyData(dataArray);
        const bars = Array.from({ length: 24 }, (_, idx) => {
          const val = dataArray[idx % dataArray.length] || 0;
          return Math.max(12, Math.min(100, Math.round((val / 255) * 100)));
        });
        setWaveformBars(bars);
        animFrameRef.current = window.requestAnimationFrame(updateWaveform);
      };
      animFrameRef.current = window.requestAnimationFrame(updateWaveform);

      recorder.ondataavailable = (e) => {
        if (e.data && e.data.size > 0) {
          audioChunksRef.current.push(e.data);
        }
      };

      recorder.onstop = () => {
        stream.getTracks().forEach((t) => t.stop());
        if (animFrameRef.current) window.cancelAnimationFrame(animFrameRef.current);
        if (audioCtxRef.current) {
          audioCtxRef.current.close().catch(() => {});
          audioCtxRef.current = null;
        }

        const finalMime = recorder.mimeType || 'audio/webm';
        const blob = new Blob(audioChunksRef.current, { type: finalMime });
        const url = URL.createObjectURL(blob);
        setAudioPreviewUrl(url);

        const reader = new FileReader();
        reader.onloadend = () => {
          const resultStr = String(reader.result || '');
          const base64 = resultStr.includes(',') ? resultStr.split(',')[1] : resultStr;
          onChangeAudioData({
            base64,
            mimeType: finalMime.split(';')[0] || 'audio/webm',
            fileName: `Voice_Instruction_${new Date().toLocaleTimeString()}.webm`,
          });
        };
        reader.readAsDataURL(blob);
      };

      recorder.start();
      mediaRecorderRef.current = recorder;
      setIsRecording(true);
      setRecordingSeconds(0);
      timerIntervalRef.current = window.setInterval(() => {
        setRecordingSeconds((prev) => prev + 1);
      }, 1000);
    } catch (err: any) {
      setMicError(
        err?.message ||
          'Microphone access unavailable in this browser context. You can upload an audio file or type your prompt below.'
      );
    }
  };

  const stopMicrophoneRecording = () => {
    if (timerIntervalRef.current) {
      window.clearInterval(timerIntervalRef.current);
      timerIntervalRef.current = null;
    }
    if (mediaRecorderRef.current && mediaRecorderRef.current.state !== 'inactive') {
      mediaRecorderRef.current.stop();
    }
    setIsRecording(false);
  };

  const handleAudioFileUpload = (file: File) => {
    setMicError(null);
    const url = URL.createObjectURL(file);
    setAudioPreviewUrl(url);

    const reader = new FileReader();
    reader.onloadend = () => {
      const resultStr = String(reader.result || '');
      const base64 = resultStr.includes(',') ? resultStr.split(',')[1] : resultStr;
      onChangeAudioData({
        base64,
        mimeType: file.type || 'audio/mp3',
        fileName: file.name,
      });
    };
    reader.readAsDataURL(file);
  };

  const handleClearAudio = () => {
    if (audioPreviewUrl) URL.revokeObjectURL(audioPreviewUrl);
    setAudioPreviewUrl(null);
    onChangeAudioData(null);
  };

  const handleInsertImageReference = (oneBasedIndex: number) => {
    const ordinal = `${getOrdinalLabel(oneBasedIndex)} uploaded image`;
    const current = instructionText.trim();
    const updated = current ? `${current} ${ordinal}` : `Use the ${ordinal} on Slide `;
    onChangeInstructionText(updated);
    window.setTimeout(() => {
      promptTextareaRef.current?.focus();
    }, 20);
  };

  const handleFocusForSubsequentEdit = () => {
    promptSectionRef.current?.scrollIntoView({ behavior: 'smooth', block: 'center' });
    window.setTimeout(() => {
      promptTextareaRef.current?.focus();
    }, 200);
  };

  const handleTriggerAiImageGen = async () => {
    if (!aiImagePrompt.trim() || isGeneratingAiImage) return;
    setIsGeneratingAiImage(true);
    try {
      await onGenerateAiImage(aiImagePrompt.trim(), aiImageWebSearch);
      setAiImagePrompt('');
      setShowAiImagePanel(false);
    } finally {
      setIsGeneratingAiImage(false);
    }
  };

  const canExecute =
    !isExecuting &&
    hasFile &&
    (operationMode === 'beautify-deck' ||
      Boolean(instructionText.trim()) ||
      Boolean(audioData));

  const groundingCount =
    referenceDocs.length +
    referenceUrlsText
      .split('\n')
      .map((u) => u.trim())
      .filter((u) => /^https?:\/\//i.test(u)).length +
    (useGoogleSearch ? 1 : 0);

  return (
    <div className={`w-full space-y-5 ${hasFile ? '' : 'max-w-3xl mx-auto py-8 px-4 sm:px-6'}`}>
      <input
        ref={fileInputRef}
        data-testid="file-upload-input"
        type="file"
        accept=".pptx,.pdf,application/pdf,application/vnd.openxmlformats-officedocument.presentationml.presentation"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) onSelectFile(f);
          e.target.value = '';
        }}
      />

      {/* Step 1: Active Presentation File */}
      <section className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-5 sm:p-6 space-y-4 shadow-2xs">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h1 className="text-base font-bold text-slate-900 dark:text-slate-100">
              1. Active Presentation File
            </h1>
            <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">
              Upload a PowerPoint (.pptx) or PDF (.pdf). All edits update the live workspace preview before you download.
            </p>
          </div>
          {hasFile && (
            <div className="flex flex-wrap items-center gap-2">
              {canUndoRevision && (
                <button
                  type="button"
                  disabled={isExecuting}
                  onClick={onUndoLastRevision}
                  data-testid="undo-revision-btn"
                  className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-amber-700 dark:text-amber-300 bg-amber-50 dark:bg-amber-950/60 hover:bg-amber-100 dark:hover:bg-amber-900/60 border border-amber-200 dark:border-amber-800/70 rounded-lg transition-colors cursor-pointer shrink-0 disabled:opacity-50"
                >
                  <Undo2 className="w-3.5 h-3.5" />
                  <span>Undo Last Edit</span>
                </button>
              )}
              {revisionCount > 0 && (
                <button
                  type="button"
                  disabled={isExecuting}
                  onClick={onResetToOriginalFile}
                  data-testid="reset-original-btn"
                  className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 dark:text-slate-200 bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 rounded-lg transition-colors cursor-pointer shrink-0 disabled:opacity-50"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  <span>Reset to Original</span>
                </button>
              )}
              <button
                type="button"
                disabled={isExecuting}
                onClick={() => fileInputRef.current?.click()}
                data-testid="upload-new-file-btn"
                className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-blue-700 dark:text-blue-300 bg-blue-50 dark:bg-blue-950/60 hover:bg-blue-100 dark:hover:bg-blue-900/60 border border-blue-200 dark:border-blue-800/70 rounded-lg transition-colors cursor-pointer shrink-0 disabled:opacity-50"
              >
                <RefreshCw className="w-3.5 h-3.5" />
                <span>Upload Fresh File</span>
              </button>
              <button
                type="button"
                disabled={isExecuting}
                onClick={onResetAll}
                className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-white border border-slate-200 dark:border-slate-800 rounded-lg transition-colors cursor-pointer shrink-0 disabled:opacity-50"
              >
                <span>Start Over</span>
              </button>
            </div>
          )}
        </div>

        {!hasFile ? (
          <div className="space-y-3">
            <div
              onClick={() => !isExecuting && fileInputRef.current?.click()}
              onDragOver={(e) => e.preventDefault()}
              onDrop={(e) => {
                e.preventDefault();
                if (isExecuting) return;
                const f = Array.from(e.dataTransfer.files).find((file) => {
                  const lower = file.name.toLowerCase();
                  return lower.endsWith('.pptx') || lower.endsWith('.pdf');
                });
                if (f) onSelectFile(f);
              }}
              data-testid="upload-dropzone"
              className="border-2 border-dashed border-slate-300 dark:border-slate-700 hover:border-blue-500 dark:hover:border-blue-500 rounded-xl p-8 text-center cursor-pointer transition-colors bg-slate-50/60 dark:bg-slate-950/50 space-y-3"
            >
              <FileUp className="w-9 h-9 text-blue-500 mx-auto" />
              <div className="space-y-1">
                <p className="text-sm font-semibold text-slate-800 dark:text-slate-200">
                  Click to select or drag and drop your file here
                </p>
                <p className="text-xs text-slate-500 dark:text-slate-400">
                  Supports Microsoft PowerPoint (.pptx) and standard or scanned PDF (.pdf)
                </p>
              </div>
            </div>

            <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
              <span className="text-xs text-slate-500 dark:text-slate-400">
                Or explore immediately with a sample presentation:
              </span>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  disabled={isExecuting}
                  onClick={onLoadSampleDeck}
                  data-testid="load-sample-pptx-btn"
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 dark:text-slate-200 bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 rounded-lg transition-colors cursor-pointer disabled:opacity-50"
                >
                  <Layers className="w-3.5 h-3.5 text-blue-500" />
                  <span>Load Sample OSCE .pptx</span>
                </button>
                <button
                  type="button"
                  disabled={isExecuting}
                  onClick={onLoadSamplePdf}
                  data-testid="load-sample-pdf-btn"
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 dark:text-slate-200 bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 rounded-lg transition-colors cursor-pointer disabled:opacity-50"
                >
                  <FileText className="w-3.5 h-3.5 text-emerald-500" />
                  <span>Load Sample SlideShare .pdf</span>
                </button>
              </div>
            </div>
          </div>
        ) : (
          <div
            data-testid="uploaded-file-banner"
            className="flex items-center justify-between gap-4 p-4 rounded-xl bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800"
          >
            <div className="flex items-center gap-3 min-w-0">
              <div className="p-2 rounded-lg bg-blue-600/10 text-blue-600 dark:text-blue-400 shrink-0">
                <CheckCircle2 className="w-5 h-5" />
              </div>
              <div className="min-w-0 space-y-0.5">
                <p className="text-sm font-semibold text-slate-900 dark:text-slate-100 truncate">
                  {fileName}
                </p>
                <p className="text-xs font-mono text-slate-500 dark:text-slate-400 tabular-nums">
                  {slideCount} Slides
                  {revisionCount > 0 && (
                    <span data-testid="active-revision-badge" className="text-emerald-600 dark:text-emerald-400 font-semibold">
                      {' '}· Modified Version #{revisionCount} Active
                    </span>
                  )}
                  {sourceFormat === 'pdf' && ' · PDF Recreated Editable Deck'}
                  {sourceFormat === 'image-pptx' && ' · Image Slides with OCR Text Layer'}
                </p>
              </div>
            </div>

            <button
              type="button"
              disabled={isExecuting}
              onClick={onClearFile}
              aria-label="Remove uploaded file"
              className="p-2 text-slate-400 hover:text-red-500 rounded-lg transition-colors cursor-pointer disabled:opacity-50"
            >
              <Trash2 className="w-4 h-4" />
            </button>
          </div>
        )}
      </section>

      {/* Step 2: Prompt, Grounding, Voice & Image Inputs */}
      <section
        ref={promptSectionRef}
        className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl p-5 sm:p-6 space-y-5 shadow-2xs"
      >
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="text-base font-bold text-slate-900 dark:text-slate-100">
              {revisionCount > 0
                ? `2. Subsequent Modification Prompt (Edit #${revisionCount + 1})`
                : '2. Your Modification Prompt'}
            </h2>
            <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5">
              {revisionCount > 0
                ? `Apply text, table, chart, speaker-note, image, or multi-slide additions to this ${slideCount}-slide deck.`
                : 'Type instructions, record voice, ground with reference files/URLs, or attach/generate images.'}
            </p>
          </div>

          <div
            role="group"
            aria-label="Select AI Model"
            className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 rounded-lg"
          >
            {AI_MODELS.map((m) => {
              const active = selectedModel === m.id;
              return (
                <button
                  key={m.id}
                  type="button"
                  onClick={() => onSelectModel(m.id)}
                  className={`px-2.5 py-1 text-xs font-mono rounded-md transition-colors cursor-pointer ${
                    active
                      ? 'bg-white dark:bg-slate-800 text-blue-600 dark:text-blue-400 font-semibold shadow-2xs'
                      : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-200'
                  }`}
                >
                  {m.label}
                </button>
              );
            })}
          </div>
        </div>

        {/* Operation Mode Selector */}
        <div
          role="group"
          aria-label="Presentation Operation Mode"
          className="grid grid-cols-1 sm:grid-cols-3 gap-2.5 pt-1"
        >
          <button
            type="button"
            onClick={() => onSelectOperationMode('surgical-edit')}
            data-testid="mode-surgical-edit"
            className={`text-left p-3.5 rounded-xl border transition-all cursor-pointer space-y-1 ${
              operationMode === 'surgical-edit'
                ? 'border-blue-500 bg-blue-50/70 dark:bg-blue-950/50 text-slate-900 dark:text-white shadow-2xs'
                : 'border-slate-200 dark:border-slate-800 bg-slate-50/60 dark:bg-slate-950/60 text-slate-700 dark:text-slate-300 hover:border-slate-300 dark:hover:border-slate-700'
            }`}
          >
            <div className="flex items-center gap-2 font-bold text-xs">
              <Wand2
                className={`w-4 h-4 shrink-0 ${
                  operationMode === 'surgical-edit'
                    ? 'text-blue-600 dark:text-blue-400'
                    : 'text-slate-400'
                }`}
              />
              <span>Modify &amp; Add Slides</span>
            </div>
            <p className="text-[11px] text-slate-500 dark:text-slate-400 leading-snug">
              Edit text, tables, charts &amp; notes, place images safely, or add 1–60 slides in same style.
            </p>
          </button>

          <button
            type="button"
            onClick={() => onSelectOperationMode('beautify-deck')}
            data-testid="mode-beautify-deck"
            className={`text-left p-3.5 rounded-xl border transition-all cursor-pointer space-y-1 ${
              operationMode === 'beautify-deck'
                ? 'border-indigo-500 bg-indigo-50/70 dark:bg-indigo-950/50 text-slate-900 dark:text-white shadow-2xs'
                : 'border-slate-200 dark:border-slate-800 bg-slate-50/60 dark:bg-slate-950/60 text-slate-700 dark:text-slate-300 hover:border-slate-300 dark:hover:border-slate-700'
            }`}
          >
            <div className="flex items-center gap-2 font-bold text-xs">
              <Sparkles
                className={`w-4 h-4 shrink-0 ${
                  operationMode === 'beautify-deck'
                    ? 'text-indigo-600 dark:text-indigo-400'
                    : 'text-slate-400'
                }`}
              />
              <span>Beautify Existing PPT</span>
            </div>
            <p className="text-[11px] text-slate-500 dark:text-slate-400 leading-snug">
              Polishes fonts, visual cards, hierarchy, spacing &amp; grammar while preserving slide count.
            </p>
          </button>

          <button
            type="button"
            onClick={() => onSelectOperationMode('clone-style-new-topic')}
            data-testid="mode-clone-style-new-topic"
            className={`text-left p-3.5 rounded-xl border transition-all cursor-pointer space-y-1 ${
              operationMode === 'clone-style-new-topic'
                ? 'border-emerald-500 bg-emerald-50/70 dark:bg-emerald-950/50 text-slate-900 dark:text-white shadow-2xs'
                : 'border-slate-200 dark:border-slate-800 bg-slate-50/60 dark:bg-slate-950/60 text-slate-700 dark:text-slate-300 hover:border-slate-300 dark:hover:border-slate-700'
            }`}
          >
            <div className="flex items-center gap-2 font-bold text-xs">
              <CopyPlus
                className={`w-4 h-4 shrink-0 ${
                  operationMode === 'clone-style-new-topic'
                    ? 'text-emerald-600 dark:text-emerald-400'
                    : 'text-slate-400'
                }`}
              />
              <span>New Topic in Same Style</span>
            </div>
            <p className="text-[11px] text-slate-500 dark:text-slate-400 leading-snug">
              Create up to 60 slides on any new topic cloning 100% of your sample template&apos;s layout.
            </p>
          </button>
        </div>

        {/* Beautify Theme Panel */}
        {operationMode === 'beautify-deck' && (
          <div
            data-testid="beautify-options-panel"
            className="p-4 rounded-xl border border-indigo-200 dark:border-indigo-900/70 bg-indigo-50/50 dark:bg-indigo-950/30 space-y-3"
          >
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div>
                <h3 className="text-xs font-bold text-indigo-950 dark:text-indigo-200">
                  Beautify Typography, Layout, Order &amp; Grammar
                </h3>
                <p className="text-[11px] text-indigo-800/80 dark:text-indigo-300/80">
                  Preserves all {slideCount || ''} slides and core facts · Zero layout distortion
                </p>
              </div>
              <span className="text-[11px] font-mono font-semibold text-indigo-700 dark:text-indigo-300">
                Same Slide Count Guaranteed
              </span>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
              {BEAUTIFY_THEMES.map((theme) => {
                const isSelected = beautifyTheme === theme.id;
                return (
                  <button
                    key={theme.id}
                    type="button"
                    onClick={() => onSelectBeautifyTheme(theme.id)}
                    data-testid={`beautify-theme-${theme.id}`}
                    className={`text-left p-2.5 rounded-lg border transition-colors cursor-pointer ${
                      isSelected
                        ? 'border-indigo-500 bg-white dark:bg-slate-900 shadow-2xs'
                        : 'border-slate-200/80 dark:border-slate-800 bg-white/60 dark:bg-slate-950/60 hover:border-indigo-400'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                        {theme.label}
                      </span>
                      <div className="flex items-center gap-1 shrink-0">
                        <span
                          className="w-2.5 h-2.5 rounded-full border border-slate-300 dark:border-slate-700"
                          style={{ backgroundColor: `#${theme.titleColorHex}` }}
                        />
                        <span
                          className="w-2.5 h-2.5 rounded-full border border-slate-300 dark:border-slate-700"
                          style={{ backgroundColor: `#${theme.accentColorHex}` }}
                        />
                      </div>
                    </div>
                    <p className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                      {theme.description}
                    </p>
                  </button>
                );
              })}
            </div>
          </div>
        )}

        {/* New Topic Slide Count Panel */}
        {operationMode === 'clone-style-new-topic' && (
          <div
            data-testid="clone-style-options-panel"
            className="p-4 rounded-xl border border-emerald-200 dark:border-emerald-900/70 bg-emerald-50/50 dark:bg-emerald-950/30 space-y-3"
          >
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div>
                <h3 className="text-xs font-bold text-emerald-950 dark:text-emerald-200 flex items-center gap-1.5">
                  <Layers className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400" />
                  <span>Author-Style Cloning for New Topic (&gt;12 slides auto-batched)</span>
                </h3>
                <p className="text-[11px] text-emerald-800/80 dark:text-emerald-300/80">
                  Decks over 12 slides run through Stage 1 Syllabus + Stage 2 Batched Generation with zero topic bleed.
                </p>
              </div>

              <div className="flex items-center gap-2">
                <label
                  htmlFor="target-slide-count-input"
                  className="text-xs font-semibold text-emerald-950 dark:text-emerald-200"
                >
                  Total Slides:
                </label>
                <input
                  id="target-slide-count-input"
                  data-testid="target-slide-count-input"
                  type="number"
                  min={1}
                  max={60}
                  value={targetSlideCount}
                  onChange={(e) =>
                    onChangeTargetSlideCount(
                      Math.max(1, Math.min(60, parseInt(e.target.value || '10', 10) || 10))
                    )
                  }
                  className="w-20 px-2.5 py-1 text-xs font-mono font-bold bg-white dark:bg-slate-900 border border-emerald-300 dark:border-emerald-700 rounded-lg text-slate-900 dark:text-slate-100 tabular-nums"
                />
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-1.5">
              <span className="text-[11px] text-emerald-800 dark:text-emerald-300 mr-1">
                Presets:
              </span>
              {[
                ...(slideCount > 0 ? [{ label: `Match (${slideCount})`, count: slideCount }] : []),
                { label: '10 Slides', count: 10 },
                { label: '20 Slides', count: 20 },
                { label: '30 Slides', count: 30 },
                { label: '50 Slides', count: 50 },
              ].map((preset) => (
                <button
                  key={preset.label}
                  type="button"
                  onClick={() => onChangeTargetSlideCount(preset.count)}
                  className={`px-2.5 py-1 text-[11px] font-medium rounded-md border transition-colors cursor-pointer tabular-nums ${
                    targetSlideCount === preset.count
                      ? 'bg-emerald-600 text-white border-emerald-600'
                      : 'bg-white dark:bg-slate-900 text-slate-700 dark:text-slate-300 border-slate-200 dark:border-slate-800 hover:border-emerald-500'
                  }`}
                >
                  {preset.label}
                </button>
              ))}
            </div>
          </div>
        )}

        {/* Text Prompt */}
        <div className="space-y-2">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <label
              htmlFor="surgical-command-textarea"
              className="text-xs font-semibold text-slate-700 dark:text-slate-300 block"
            >
              {operationMode === 'beautify-deck'
                ? 'Additional Beautify Instructions (Optional — Leave blank for automatic full-deck polish)'
                : operationMode === 'clone-style-new-topic'
                  ? 'New Topic Name OR Paste Your Custom Slide Content / Notes'
                  : 'Written Instructions'}
            </label>

            {operationMode === 'surgical-edit' && (
              <button
                type="button"
                onClick={() =>
                  onChangeInstructionText(
                    `Add 30 more slides continuing in the exact same layout, card style, and author tone on the topic: `
                  )
                }
                data-testid="quick-add-30-slides-btn"
                className="px-2 py-0.5 text-[11px] font-medium text-blue-600 dark:text-blue-400 bg-blue-50 dark:bg-blue-950/60 hover:bg-blue-100 dark:hover:bg-blue-900/60 border border-blue-200 dark:border-blue-800/70 rounded-md transition-colors cursor-pointer"
              >
                + Add 30 Slides in Same Style
              </button>
            )}
          </div>
          <textarea
            ref={promptTextareaRef}
            id="surgical-command-textarea"
            data-testid="prompt-textarea"
            rows={4}
            value={instructionText}
            onChange={(e) => onChangeInstructionText(e.target.value)}
            placeholder={
              operationMode === 'beautify-deck'
                ? 'Optional: Add specific instructions (e.g., "Make all bullet lead-ins bold and add speaker notes to each slide") or click Beautify below...'
                : operationMode === 'clone-style-new-topic'
                  ? 'Enter a topic name (e.g., "Industrial Robotics & Autonomous Actuators") or paste an outline...'
                  : 'Describe your changes (e.g., "Update Slide 1 title, generate concise speaker notes for all slides, or add a column to the table on Slide 3")...'
            }
            className="w-full p-3.5 text-sm bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 rounded-xl text-slate-900 dark:text-slate-100 placeholder:text-slate-400 focus:outline-none focus:border-blue-500 transition-colors"
          />
        </div>

        {/* Source Grounding Drawer (Reference Files, URLs, Optional Google Search) */}
        <div className="border border-slate-200 dark:border-slate-800 rounded-xl overflow-hidden bg-slate-50/50 dark:bg-slate-950/50">
          <button
            type="button"
            onClick={() => setShowGroundingPanel((v) => !v)}
            data-testid="toggle-grounding-panel-btn"
            className="w-full px-4 py-2.5 flex items-center justify-between gap-2 text-xs font-semibold text-slate-700 dark:text-slate-300 hover:bg-slate-100/70 dark:hover:bg-slate-900/70 transition-colors cursor-pointer"
          >
            <span className="flex items-center gap-2">
              <BookOpen className="w-3.5 h-3.5 text-blue-500" />
              <span>Source Grounding: Reference Files, URLs &amp; Google Search</span>
              {groundingCount > 0 && (
                <span className="font-mono text-[11px] text-blue-600 dark:text-blue-400 tabular-nums">
                  · {groundingCount} active
                </span>
              )}
            </span>
            {showGroundingPanel ? (
              <ChevronUp className="w-4 h-4 text-slate-400" />
            ) : (
              <ChevronDown className="w-4 h-4 text-slate-400" />
            )}
          </button>

          {showGroundingPanel && (
            <div className="p-4 border-t border-slate-200 dark:border-slate-800 space-y-3 bg-white dark:bg-slate-900">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <label className="inline-flex items-center gap-2 text-xs text-slate-700 dark:text-slate-300 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={useGoogleSearch}
                    onChange={(e) => onToggleGoogleSearch(e.target.checked)}
                    data-testid="google-search-grounding-checkbox"
                    className="rounded border-slate-300 dark:border-slate-700"
                  />
                  <Globe className="w-3.5 h-3.5 text-emerald-500" />
                  <span>Enable live Google Search grounding &amp; verifiable web citations</span>
                </label>

                <label className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 dark:text-slate-200 bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 rounded-lg cursor-pointer transition-colors">
                  <Upload className="w-3.5 h-3.5" />
                  <span>Upload Reference File (.pdf, .docx, .csv, .xlsx, .txt)</span>
                  <input
                    type="file"
                    accept=".pdf,.docx,.csv,.xlsx,.xls,.txt,.md"
                    multiple
                    className="hidden"
                    onChange={async (e) => {
                      if (e.target.files && e.target.files.length > 0) {
                        await onAddReferenceDocs(e.target.files);
                      }
                      e.target.value = '';
                    }}
                  />
                </label>
              </div>

              {referenceDocs.length > 0 && (
                <div className="space-y-1.5">
                  {referenceDocs.map((doc) => (
                    <div
                      key={doc.id}
                      className="flex items-center justify-between gap-2 px-3 py-1.5 rounded-lg bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 text-xs"
                    >
                      <div className="truncate">
                        <span className="font-medium text-slate-800 dark:text-slate-200">
                          {doc.name}
                        </span>
                        <span className="font-mono text-[11px] text-slate-400 ml-2 tabular-nums">
                          {doc.type.toUpperCase()} · {doc.charCount.toLocaleString()} chars
                        </span>
                      </div>
                      <button
                        type="button"
                        onClick={() => onRemoveReferenceDoc(doc.id)}
                        className="text-slate-400 hover:text-red-500 cursor-pointer p-0.5"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  ))}
                </div>
              )}

              <div className="space-y-1">
                <label
                  htmlFor="reference-urls-textarea"
                  className="text-[11px] font-medium text-slate-600 dark:text-slate-400 block"
                >
                  Source URLs (one https:// URL per line, up to 20 URLs):
                </label>
                <textarea
                  id="reference-urls-textarea"
                  rows={2}
                  value={referenceUrlsText}
                  onChange={(e) => onChangeReferenceUrlsText(e.target.value)}
                  placeholder="https://example.com/clinical-guideline"
                  className="w-full p-2 text-xs font-mono bg-slate-50 dark:bg-slate-950 border border-slate-200 dark:border-slate-800 rounded-lg text-slate-800 dark:text-slate-200 placeholder:text-slate-400 focus:outline-none focus:border-blue-500"
                />
              </div>
            </div>
          )}
        </div>

        {/* Voice Instructions */}
        <div className="space-y-2.5 pt-1">
          <span className="text-xs font-semibold text-slate-700 dark:text-slate-300 block">
            Voice Instructions (Optional)
          </span>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div className="p-3.5 rounded-xl border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950/60 flex flex-col justify-between gap-3">
              <div className="flex items-center justify-between">
                <span className="text-xs font-medium text-slate-700 dark:text-slate-300">
                  Microphone Recording
                </span>
                <span className="text-xs font-mono tabular-nums text-slate-500">
                  {formatTimer(recordingSeconds)}
                </span>
              </div>

              <div
                aria-hidden="true"
                className="h-8 flex items-center justify-between gap-1 px-2 bg-slate-900/90 rounded-md overflow-hidden"
              >
                {waveformBars.map((heightPct, i) => (
                  <div
                    key={i}
                    style={{
                      height: `${isRecording ? heightPct : 16}%`,
                    }}
                    className={`w-1 rounded-full transition-transform duration-100 ${
                      isRecording ? 'bg-red-500' : 'bg-slate-600'
                    }`}
                  />
                ))}
              </div>

              {!isRecording ? (
                <button
                  type="button"
                  onClick={startMicrophoneRecording}
                  className="flex items-center justify-center gap-2 w-full py-2 px-3 text-xs font-semibold text-white bg-slate-900 dark:bg-slate-800 hover:bg-blue-600 dark:hover:bg-blue-600 rounded-lg transition-colors cursor-pointer"
                >
                  <Mic className="w-3.5 h-3.5" />
                  <span>Record Voice Prompt</span>
                </button>
              ) : (
                <button
                  type="button"
                  onClick={stopMicrophoneRecording}
                  className="flex items-center justify-center gap-2 w-full py-2 px-3 text-xs font-semibold text-white bg-red-600 hover:bg-red-500 rounded-lg transition-colors cursor-pointer"
                >
                  <Square className="w-3.5 h-3.5" />
                  <span>Stop Recording ({formatTimer(recordingSeconds)})</span>
                </button>
              )}
            </div>

            <div className="p-3.5 rounded-xl border border-slate-200 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-950/60 flex flex-col justify-between gap-3">
              <div>
                <span className="text-xs font-medium text-slate-700 dark:text-slate-300 block">
                  Upload Audio File
                </span>
                <span className="text-[11px] text-slate-500 dark:text-slate-400">
                  .mp3, .wav, .m4a, .webm, .ogg
                </span>
              </div>

              <label className="flex items-center justify-center gap-2 w-full py-4 px-3 border border-dashed border-slate-300 dark:border-slate-700 hover:border-blue-500 rounded-lg text-xs font-medium text-slate-600 dark:text-slate-300 hover:text-blue-600 dark:hover:text-blue-400 cursor-pointer transition-colors">
                <Upload className="w-4 h-4" />
                <span>Select Audio File</span>
                <input
                  type="file"
                  accept="audio/*,.mp3,.wav,.m4a,.webm,.ogg"
                  className="hidden"
                  onChange={(e) => {
                    const f = e.target.files?.[0];
                    if (f) handleAudioFileUpload(f);
                    e.target.value = '';
                  }}
                />
              </label>
            </div>
          </div>

          {micError && (
            <div className="flex items-center gap-2 text-xs text-amber-600 dark:text-amber-400 bg-amber-50 dark:bg-amber-950/40 px-3 py-2 rounded-lg border border-amber-200 dark:border-amber-900/60">
              <AlertCircle className="w-4 h-4 shrink-0" />
              <span>{micError}</span>
            </div>
          )}

          {audioData && (
            <div className="flex items-center justify-between gap-3 p-3 rounded-xl bg-blue-50/80 dark:bg-blue-950/40 border border-blue-200 dark:border-blue-900">
              <div className="flex items-center gap-2 min-w-0">
                <Volume2 className="w-4 h-4 text-blue-600 dark:text-blue-400 shrink-0" />
                <p className="text-xs font-medium text-slate-900 dark:text-slate-100 truncate">
                  {audioData.fileName || 'Attached Audio Prompt'}
                </p>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                {audioPreviewUrl && (
                  <audio controls src={audioPreviewUrl} className="h-7 max-w-[180px]" />
                )}
                <button
                  type="button"
                  onClick={handleClearAudio}
                  aria-label="Remove attached audio"
                  className="p-1.5 text-slate-500 hover:text-red-600 rounded cursor-pointer"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>
          )}
        </div>

        {/* Reference / Replacement / AI Generated Images */}
        <div className="space-y-2.5 pt-1">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <span className="text-xs font-semibold text-slate-700 dark:text-slate-300 block">
                Images Tray (Upload or Generate On Demand)
              </span>
              <span className="text-[11px] text-slate-500 dark:text-slate-400">
                Reference in your prompt as &quot;1st uploaded image&quot;, &quot;2nd uploaded image&quot;, etc.
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => setShowAiImagePanel((v) => !v)}
                data-testid="toggle-ai-image-panel-btn"
                className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-indigo-700 dark:text-indigo-300 bg-indigo-50 dark:bg-indigo-950/60 hover:bg-indigo-100 dark:hover:bg-indigo-900/60 border border-indigo-200 dark:border-indigo-800/70 rounded-lg cursor-pointer transition-colors shrink-0"
              >
                <Sparkles className="w-3.5 h-3.5" />
                <span>Generate AI Image</span>
              </button>

              <label
                data-testid="attach-images-label"
                className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 dark:text-slate-200 bg-slate-100 dark:bg-slate-800 hover:bg-slate-200 dark:hover:bg-slate-700 rounded-lg cursor-pointer transition-colors shrink-0"
              >
                <ImagePlus className="w-3.5 h-3.5" />
                <span>Attach Images</span>
                <input
                  data-testid="attach-images-input"
                  type="file"
                  accept="image/*"
                  multiple
                  className="hidden"
                  onChange={(e) => {
                    if (e.target.files && e.target.files.length > 0) {
                      onAddUploadedImages(e.target.files);
                    }
                    e.target.value = '';
                  }}
                />
              </label>
            </div>
          </div>

          {showAiImagePanel && (
            <div className="p-3.5 rounded-xl border border-indigo-200 dark:border-indigo-900/70 bg-indigo-50/40 dark:bg-indigo-950/30 space-y-2.5">
              <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
                <span className="font-semibold text-indigo-950 dark:text-indigo-200">
                  Generate Custom Visual ({AI_IMAGE_GENERATION_MODEL})
                </span>
                <label className="inline-flex items-center gap-1.5 text-[11px] text-slate-600 dark:text-slate-300 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={aiImageWebSearch}
                    onChange={(e) => setAiImageWebSearch(e.target.checked)}
                    className="rounded border-slate-300"
                  />
                  <span>Use web/image reference search (nano-banana-2.1)</span>
                </label>
              </div>
              <div className="flex gap-2">
                <input
                  type="text"
                  value={aiImagePrompt}
                  onChange={(e) => setAiImagePrompt(e.target.value)}
                  placeholder="Describe clean diagram or illustration to add to the image tray..."
                  className="flex-1 px-3 py-1.5 text-xs bg-white dark:bg-slate-900 border border-slate-300 dark:border-slate-700 rounded-lg text-slate-900 dark:text-slate-100 focus:outline-none focus:border-indigo-500"
                />
                <button
                  type="button"
                  disabled={isGeneratingAiImage || !aiImagePrompt.trim()}
                  onClick={handleTriggerAiImageGen}
                  className="flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-indigo-600 hover:bg-indigo-500 rounded-lg cursor-pointer disabled:opacity-50 shrink-0"
                >
                  {isGeneratingAiImage ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <Wand2 className="w-3.5 h-3.5" />
                  )}
                  <span>{isGeneratingAiImage ? 'Generating...' : 'Generate'}</span>
                </button>
              </div>
            </div>
          )}

          {uploadedImages.length > 0 && (
            <div className="grid grid-cols-2 sm:grid-cols-3 gap-3 pt-1">
              {uploadedImages.map((img, idx) => {
                const ord = getOrdinalLabel(idx + 1);
                return (
                  <div
                    key={img.id}
                    data-testid={`attached-image-card-${idx + 1}`}
                    className="relative rounded-xl border border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950 p-2.5 space-y-2"
                  >
                    <div className="flex items-center justify-between gap-1">
                      <span className="text-[11px] font-mono font-semibold text-blue-600 dark:text-blue-400 tabular-nums">
                        {ord} Image · #{idx + 1}
                      </span>
                      <button
                        type="button"
                        onClick={() => onRemoveUploadedImage(img.id)}
                        aria-label={`Remove image ${img.name}`}
                        className="text-slate-400 hover:text-red-500 cursor-pointer p-0.5"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                    <img
                      src={img.dataUrl}
                      alt={img.name}
                      referrerPolicy="no-referrer"
                      className="w-full h-20 object-contain rounded bg-white dark:bg-slate-900 border border-slate-200/60 dark:border-slate-800"
                    />
                    <p className="text-[11px] text-slate-600 dark:text-slate-400 truncate">
                      {img.name}
                    </p>
                    <button
                      type="button"
                      onClick={() => handleInsertImageReference(idx + 1)}
                      data-testid={`insert-image-ref-${idx + 1}`}
                      className="flex items-center justify-center gap-1 w-full py-1 px-2 text-[11px] font-medium text-blue-600 dark:text-blue-400 bg-blue-50 dark:bg-blue-950/60 hover:bg-blue-100 dark:hover:bg-blue-900/60 rounded-md transition-colors cursor-pointer"
                    >
                      <PlusCircle className="w-3 h-3 shrink-0" />
                      <span>Use &quot;{ord} uploaded image&quot;</span>
                    </button>
                  </div>
                );
              })}
            </div>
          )}
        </div>

        {errorMessage && (
          <div className="p-3.5 rounded-xl bg-red-50 dark:bg-red-950/50 border border-red-200 dark:border-red-900 text-xs text-red-700 dark:text-red-300 flex items-center gap-2">
            <AlertCircle className="w-4 h-4 shrink-0" />
            <span>{errorMessage}</span>
          </div>
        )}

        {isExecuting && (
          <div className="p-4 rounded-xl bg-blue-50 dark:bg-blue-950/60 border border-blue-200 dark:border-blue-800/80 space-y-2">
            <div className="flex items-center justify-between gap-3 text-xs text-blue-800 dark:text-blue-200">
              <div className="flex items-center gap-2.5 min-w-0">
                <Loader2 className="w-4 h-4 animate-spin text-blue-600 dark:text-blue-400 shrink-0" />
                <span className="font-semibold truncate">
                  {executionStep || 'Processing presentation...'}
                </span>
              </div>
              <span className="font-mono tabular-nums text-blue-600 dark:text-blue-400 shrink-0">
                {formatTimer(elapsedBusySeconds)}
              </span>
            </div>
          </div>
        )}

        <div className="flex items-center justify-end pt-2">
          <button
            type="button"
            disabled={!canExecute}
            onClick={onExecuteSurgicalEdits}
            data-testid="submit-prompt-btn"
            className="flex items-center justify-center gap-2 w-full sm:w-auto px-6 py-3 text-sm font-semibold text-white bg-blue-600 hover:bg-blue-500 disabled:opacity-40 rounded-xl transition-colors cursor-pointer shadow-xs"
          >
            {isExecuting ? (
              <>
                <Loader2 className="w-4 h-4 animate-spin" />
                <span>Processing ({formatTimer(elapsedBusySeconds)})...</span>
              </>
            ) : (
              <>
                <Wand2 className="w-4 h-4" />
                <span>
                  {operationMode === 'beautify-deck'
                    ? 'Beautify Existing PPT & Preview'
                    : operationMode === 'clone-style-new-topic'
                      ? `Create ${targetSlideCount || 15}-Slide PPT in Sample Style`
                      : revisionCount > 0
                        ? `Apply Subsequent Modification (#${revisionCount + 1})`
                        : 'Apply Edits & Preview Live'}
                </span>
              </>
            )}
          </button>
        </div>
      </section>

      {/* Step 3: Live Verification Summary & Manual Download Card */}
      {lastResultSummary && (
        <section
          data-testid="result-download-card"
          className="bg-emerald-50/90 dark:bg-emerald-950/40 border border-emerald-200 dark:border-emerald-800/80 rounded-2xl p-5 sm:p-6 space-y-4"
        >
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
            <div className="space-y-1">
              <div className="flex items-center gap-2 text-emerald-800 dark:text-emerald-300 font-bold text-sm">
                <CheckCircle2 className="w-4 h-4 shrink-0" />
                <span>{lastResultSummary.summary}</span>
              </div>
              {lastResultSummary.details && (
                <p className="text-xs text-emerald-700 dark:text-emerald-300/90">
                  {lastResultSummary.details}
                </p>
              )}
              <p className="text-[11px] font-medium text-emerald-800/80 dark:text-emerald-300/80">
                Inspect all slides in the Live Workspace Preview, then click Download Final .pptx when ready.
              </p>
            </div>

            <button
              type="button"
              onClick={onDownloadPptx}
              data-testid="result-download-btn"
              className="flex items-center justify-center gap-2 px-5 py-2.5 text-xs font-semibold text-white bg-emerald-600 hover:bg-emerald-500 rounded-xl transition-colors cursor-pointer shrink-0 shadow-xs"
            >
              <Download className="w-4 h-4" />
              <span>Download Final .pptx</span>
            </button>
          </div>

          {lastResultSummary.changeList.length > 0 && (
            <ul className="pt-2 border-t border-emerald-200/70 dark:border-emerald-800/60 space-y-1 text-xs text-emerald-800 dark:text-emerald-200/90">
              {lastResultSummary.changeList.slice(0, 10).map((item, i) => (
                <li key={i} className="flex items-start gap-2">
                  <span className="text-emerald-500 font-bold">•</span>
                  <span>{item}</span>
                </li>
              ))}
              {lastResultSummary.changeList.length > 10 && (
                <li className="text-[11px] text-emerald-600 dark:text-emerald-400 pl-3">
                  + {lastResultSummary.changeList.length - 10} more updates applied
                </li>
              )}
            </ul>
          )}

          {lastResultSummary.groundingCitations && lastResultSummary.groundingCitations.length > 0 && (
            <div className="pt-2 border-t border-emerald-200/70 dark:border-emerald-800/60 space-y-1">
              <span className="text-[11px] font-semibold text-emerald-800 dark:text-emerald-300 block">
                Verified Grounding Sources:
              </span>
              <div className="flex flex-wrap gap-x-4 gap-y-1">
                {lastResultSummary.groundingCitations.slice(0, 6).map((c, idx) => (
                  <a
                    key={idx}
                    href={c.uri}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="inline-flex items-center gap-1 text-[11px] font-mono text-blue-700 dark:text-blue-400 hover:underline truncate max-w-[240px]"
                  >
                    <ExternalLink className="w-3 h-3 shrink-0" />
                    <span className="truncate">{c.title}</span>
                  </a>
                ))}
              </div>
            </div>
          )}

          <div className="pt-3 border-t border-emerald-200/70 dark:border-emerald-800/60 flex flex-wrap items-center justify-between gap-2">
            <span className="text-xs font-medium text-emerald-800 dark:text-emerald-300">
              Want to make more edits to this updated presentation?
            </span>
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={handleFocusForSubsequentEdit}
                data-testid="subsequent-edit-btn"
                className="flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-blue-600 hover:bg-blue-500 rounded-lg transition-colors cursor-pointer"
              >
                <ArrowUpRight className="w-3.5 h-3.5" />
                <span>Do Subsequent Modification</span>
              </button>
              {canUndoRevision && (
                <button
                  type="button"
                  onClick={onUndoLastRevision}
                  className="flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-amber-800 dark:text-amber-200 bg-amber-100/80 dark:bg-amber-950/70 hover:bg-amber-200/80 rounded-lg transition-colors cursor-pointer"
                >
                  <Undo2 className="w-3.5 h-3.5" />
                  <span>Undo This Edit</span>
                </button>
              )}
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                className="flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-emerald-900 dark:text-emerald-200 bg-emerald-200/60 dark:bg-emerald-900/60 hover:bg-emerald-200 rounded-lg transition-colors cursor-pointer"
              >
                <RefreshCw className="w-3.5 h-3.5" />
                <span>Upload Fresh PPTX / PDF</span>
              </button>
            </div>
          </div>
        </section>
      )}

      {/* Community Channels Footer */}
      <section
        data-testid="channels-footer-section"
        className="bg-white dark:bg-[#161c28] border border-slate-200 dark:border-slate-800/90 rounded-2xl p-6 space-y-4 shadow-2xs"
      >
        <h2 className="text-center text-sm sm:text-base font-bold text-slate-900 dark:text-slate-100">
          Subscribe to our channels for updates &amp; tools:
        </h2>

        <div className="space-y-3">
          {[
            {
              label: 'WhatsApp Channel:',
              url: 'https://whatsapp.com/channel/0029Vb2S2bW0G0Xq94mR721T',
              displayUrl: 'https://whatsapp.com/channel/0029Vb2S2bW0G0Xq94mR721T',
              dotClass: 'bg-emerald-500',
            },
            {
              label: 'Telegram Group:',
              url: 'https://t.me/raddocs',
              displayUrl: 'https://t.me/raddocs',
              dotClass: 'bg-sky-400',
            },
            {
              label: 'Telegram Channel:',
              url: 'https://t.me/radiology_chatgpt',
              displayUrl: 'https://t.me/radiology_chatgpt',
              dotClass: 'bg-sky-400',
            },
            {
              label: 'YouTube:',
              url: 'https://youtube.com/@raddoc96',
              displayUrl: 'https://youtube.com/@raddoc96',
              dotClass: 'bg-red-500',
            },
          ].map((item) => (
            <div
              key={item.label}
              className="rounded-xl border border-slate-200 dark:border-slate-700/70 bg-slate-50/70 dark:bg-[#1b2230] px-4 py-3.5 space-y-1.5 transition-colors hover:border-blue-500/60 dark:hover:border-blue-400/50"
            >
              <div className="flex items-center gap-2.5">
                <span className={`w-1.5 h-1.5 rounded-full shrink-0 ${item.dotClass}`} />
                <span className="text-sm font-bold text-slate-900 dark:text-slate-100">
                  {item.label}
                </span>
              </div>
              <a
                href={item.url}
                target="_blank"
                rel="noopener noreferrer"
                className="inline-flex items-center gap-1.5 text-sm font-mono text-blue-600 dark:text-[#58a6ff] hover:underline break-all"
              >
                <span className="truncate max-w-[260px] sm:max-w-none">{item.displayUrl}</span>
                <ExternalLink className="w-3.5 h-3.5 shrink-0" />
              </a>
            </div>
          ))}
        </div>
      </section>
    </div>
  );
};
