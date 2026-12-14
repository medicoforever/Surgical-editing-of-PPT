import React from 'react';
import { ArrowLeft, FileCode, Layers, Cpu, CheckCircle2 } from 'lucide-react';

interface AstArchitectureViewProps {
  onBackToWorkspace: () => void;
}

export const AstArchitectureView: React.FC<AstArchitectureViewProps> = ({
  onBackToWorkspace,
}) => {
  const stages = [
    {
      step: '01. True Slide Order Resolution (<p:sldIdLst>)',
      detail:
        'Parses ppt/presentation.xml and resolves each <p:sldId r:id="..."/> via ppt/_rels/presentation.xml.rels so reordered slides are indexed in their true 1-indexed presentation sequence rather than raw slideX.xml filenames.',
      xmlSnippet: `<p:sldIdLst>\n  <p:sldId id="256" r:id="rIdSlideFirst"/> <!-- Resolves to slides/slide3.xml -->\n</p:sldIdLst>`,
    },
    {
      step: '02. Recursive Group & Run Indexing (<p:spTree> & <p:grpSp>)',
      detail:
        'Recursively traverses <p:spTree> and nested <p:grpSp> containers. Concatenates fragmented <a:r>/<a:t> runs into deterministic node_ids (s1_sp2_p0), table cell_ids (s3_tbl1_r1_c1), and image pic_ids (s4_pic1) while keeping live DOM references in memory.',
      xmlSnippet: `pMap.set("s1_sp2_p0", pElement);\npicMap.set("s1_pic1", picElement);\ncellMap.set("s3_tbl1_r1_c1", tcElement);`,
    },
    {
      step: '03. Multimodal Gemini Structured Mutation Plan',
      detail:
        'Sends the compact PresentationAst JSON alongside typed instructions, native inlineData microphone/audio recordings, and optional replacement images to Gemini (gemini-4-hydrogen, gemini-3.8-flash, gemini-3.6-flash, or gemini-3.5-flash-lite) with a strict JSON responseSchema.',
      xmlSnippet: `{\n  "text_mutations": [{ "node_id": "s1_sp2_p0", "action": "replace_text", "new_text": "**Lead Presenter:** Dr. Thamaraikkannan" }],\n  "image_deletions": [{ "pic_id": "s4_pic1" }]\n}`,
    },
    {
      step: '04. Zero-Corruption OpenXML DOM & Canvas Aspect-Fit Patching',
      detail:
        'Updates <a:t> runs while preserving <a:pPr>, <a:rPr>, <p:spPr>, and <a:xfrm>. Fits replacement images onto an HTML5 Canvas matched to the exact EMU aspect ratio (cx / cy), writes PNG bytes to ppt/media/, registers relationships in slideX.xml.rels, and repackages the .pptx ZIP.',
      xmlSnippet: `<Relationship Id="rIdCustom_s1_pic1" Type=".../image" Target="../media/custom_replace_s1_pic1.png"/>\n<a:blip r:embed="rIdCustom_s1_pic1"/>`,
    },
  ];

  return (
    <div className="max-w-5xl mx-auto p-6 space-y-6">
      <div className="flex items-center justify-between border-b border-slate-200 dark:border-slate-800 pb-4">
        <div>
          <h1 className="text-xl font-bold text-slate-900 dark:text-slate-100">
            Surgical .pptx OpenXML AST Bridge Architecture
          </h1>
          <p className="text-xs text-slate-500 dark:text-slate-400 mt-1">
            Deterministic two-way ZIP + XML Abstract Syntax Tree pipeline ensuring zero layout, font, animation, or theme corruption.
          </p>
        </div>
        <button
          type="button"
          onClick={onBackToWorkspace}
          className="flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-blue-600 hover:bg-blue-500 rounded-lg cursor-pointer transition-colors"
        >
          <ArrowLeft className="w-3.5 h-3.5" />
          <span>Return to Studio</span>
        </button>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
        {stages.map((st) => (
          <div
            key={st.step}
            className="p-4 rounded-xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 space-y-3"
          >
            <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
              {st.step}
            </h2>
            <p className="text-xs text-slate-600 dark:text-slate-300 leading-relaxed">
              {st.detail}
            </p>
            <pre className="p-3 rounded-lg bg-slate-950 text-slate-200 text-[11px] font-mono overflow-x-auto border border-slate-800">
              <code>{st.xmlSnippet}</code>
            </pre>
          </div>
        ))}
      </div>
    </div>
  );
};
