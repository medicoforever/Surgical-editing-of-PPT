import JSZip from 'jszip';

/**
 * Generates a valid, self-contained PNG image buffer (works in both Browser and Node.js)
 * For browser, draws a rich medical/OSCE diagnostic slide graphic on HTML5 Canvas;
 * for Node.js, uses a pre-encoded valid PNG binary.
 */
const FALLBACK_PNG_BASE64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAIAAABLbSncAAAADklEQVQI12NggAImBigAACEAAW4p2tUAAAAASUVORK5CYII=';

export function createSamplePngBytes(
  title: string,
  subtitle: string,
  accentHex: string
): Uint8Array {
  if (typeof document !== 'undefined') {
    try {
      const canvas = document.createElement('canvas');
      canvas.width = 640;
      canvas.height = 420;
      const ctx = canvas.getContext('2d');
      if (ctx) {
        // Dark clinical slate background
        ctx.fillStyle = '#0f172a';
        ctx.fillRect(0, 0, 640, 420);

        // Subtle diagnostic grid lines
        ctx.strokeStyle = 'rgba(148, 163, 184, 0.12)';
        ctx.lineWidth = 1;
        for (let x = 0; x <= 640; x += 40) {
          ctx.beginPath();
          ctx.moveTo(x, 0);
          ctx.lineTo(x, 420);
          ctx.stroke();
        }
        for (let y = 0; y <= 420; y += 40) {
          ctx.beginPath();
          ctx.moveTo(0, y);
          ctx.lineTo(640, y);
          ctx.stroke();
        }

        // Accent bar & waveform / clinical diagram graphic
        ctx.strokeStyle = accentHex;
        ctx.lineWidth = 3;
        ctx.beginPath();
        ctx.moveTo(40, 230);
        ctx.lineTo(140, 230);
        ctx.lineTo(165, 200);
        ctx.lineTo(190, 250);
        ctx.lineTo(215, 110);
        ctx.lineTo(240, 290);
        ctx.lineTo(265, 215);
        ctx.lineTo(310, 185);
        ctx.lineTo(350, 230);
        ctx.lineTo(600, 230);
        ctx.stroke();

        // Border frame
        ctx.strokeStyle = 'rgba(255,255,255,0.18)';
        ctx.lineWidth = 2;
        ctx.strokeRect(16, 16, 608, 388);

        // Title & Subtitle
        ctx.fillStyle = '#f8fafc';
        ctx.font = 'bold 26px "Plus Jakarta Sans", sans-serif';
        ctx.fillText(title, 40, 72);

        ctx.fillStyle = '#94a3b8';
        ctx.font = '17px "JetBrains Mono", monospace';
        ctx.fillText(subtitle, 40, 106);

        ctx.fillStyle = accentHex;
        ctx.font = '14px "JetBrains Mono", monospace';
        ctx.fillText('OPENXML EMBEDDED MEDIA ASSET · 640x420 EMU-ALIGNED', 40, 368);

        const dataUrl = canvas.toDataURL('image/png');
        const b64 = dataUrl.split(',')[1];
        const bin = atob(b64);
        const bytes = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i++) {
          bytes[i] = bin.charCodeAt(i);
        }
        return bytes;
      }
    } catch {
      // Fallback below
    }
  }

  // Node.js fallback for fast unit tests
  if (typeof Buffer !== 'undefined') {
    return new Uint8Array(Buffer.from(FALLBACK_PNG_BASE64, 'base64'));
  }
  const bin = atob(FALLBACK_PNG_BASE64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    bytes[i] = bin.charCodeAt(i);
  }
  return bytes;
}

/**
 * Generates a realistic, standards-compliant Microsoft PowerPoint (.pptx) binary archive in memory.
 * Includes:
 * - Out-of-order slide XML filenames (`slide3.xml` -> Slide 1, `slide1.xml` -> Slide 2, `slide2.xml` -> Slide 3, `slide4.xml` -> Slide 4)
 *   to verify true `<p:sldIdLst>` sequential slide order resolution.
 * - Fragmented `<a:r>` and `<a:t>` runs inside `<a:p>` paragraphs.
 * - Nested `<p:grpSp>` group shapes containing text and `<p:pic>` images.
 * - A `<a:tbl>` diagnostic table inside `<p:graphicFrame>`.
 */
export async function generateSampleClinicalOscePptx(): Promise<Uint8Array> {
  const zip = new JSZip();

  // 1. [Content_Types].xml
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide4.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
</Types>`
  );

  // 2. _rels/.rels
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`
  );

  // 3. ppt/presentation.xml
  // Notice: Slide 1 is rIdSlideFirst (slide3.xml), Slide 2 is rIdSlideSecond (slide1.xml),
  // Slide 3 is rIdSlideThird (slide2.xml), Slide 4 is rIdSlideFourth (slide4.xml)
  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldIdLst>
    <p:sldId id="256" r:id="rIdSlideFirst"/>
    <p:sldId id="257" r:id="rIdSlideSecond"/>
    <p:sldId id="258" r:id="rIdSlideThird"/>
    <p:sldId id="259" r:id="rIdSlideFourth"/>
  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`
  );

  // 4. ppt/_rels/presentation.xml.rels
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdSlideFirst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide3.xml"/>
  <Relationship Id="rIdSlideSecond" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rIdSlideThird" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
  <Relationship Id="rIdSlideFourth" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide4.xml"/>
</Relationships>`
  );

  // 5. True Slide 1 -> stored at ppt/slides/slide3.xml (Title & Presenter Deck Overview)
  // Uses fragmented <a:r> and <a:t> runs to prove surgical concatenation and replacement
  zip.file(
    'ppt/slides/slide3.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Title 1"/>
          <p:cNvSpPr/>
          <p:nvPr><p:ph type="ctrTitle"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="914400" y="685800"/><a:ext cx="10363200" cy="1371600"/></a:xfrm>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p>
            <a:pPr algn="l"/>
            <a:r><a:rPr lang="en-US" sz="3600" b="1"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill><a:latin typeface="Calibri"/></a:rPr><a:t>OSCE 12: Acute Coronary </a:t></a:r>
            <a:r><a:rPr lang="en-US" sz="3600" b="1"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill><a:latin typeface="Calibri"/></a:rPr><a:t>Syndrome &amp; ECG Triage</a:t></a:r>
            <a:endParaRPr lang="en-US" sz="3600"/>
          </a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="3" name="Subtitle 2"/>
          <p:cNvSpPr/>
          <p:nvPr><p:ph type="subTitle"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="914400" y="2286000"/><a:ext cx="5486400" cy="3657600"/></a:xfrm>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p>
            <a:pPr lvl="0"/>
            <a:r><a:rPr lang="en-US" sz="2000" b="1"><a:latin typeface="Calibri"/></a:rPr><a:t>Lead Presenter: </a:t></a:r>
            <a:r><a:rPr lang="en-US" sz="2000"><a:latin typeface="Calibri"/></a:rPr><a:t>Dr. Arvind Swaminathan</a:t></a:r>
            <a:endParaRPr lang="en-US" sz="2000"/>
          </a:p>
          <a:p>
            <a:pPr lvl="1"><a:buChar char="•"/></a:pPr>
            <a:r><a:rPr lang="en-US" sz="1800"><a:latin typeface="Calibri"/></a:rPr><a:t>12-Lead ECG acquisition within 10 minutes of ED arrival</a:t></a:r>
            <a:endParaRPr lang="en-US" sz="1800"/>
          </a:p>
          <a:p>
            <a:pPr lvl="1"><a:buChar char="•"/></a:pPr>
            <a:r><a:rPr lang="en-US" sz="1800"><a:latin typeface="Calibri"/></a:rPr><a:t>Serial high-sensitivity Troponin-I baseline &amp; 3-hour delta</a:t></a:r>
            <a:endParaRPr lang="en-US" sz="1800"/>
          </a:p>
        </p:txBody>
      </p:sp>
      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="4" name="OSCE 12 ECG Monitor" descr="Inferior STEMI 12-Lead Strip"/>
          <p:cNvPicPr/>
          <p:nvPr/>
        </p:nvPicPr>
        <p:blipFill>
          <a:blip r:embed="rIdImg1"/>
          <a:stretch><a:fillRect/></a:stretch>
        </p:blipFill>
        <p:spPr>
          <a:xfrm><a:off x="6858000" y="2286000"/><a:ext cx="4572000" cy="3000000"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </p:spPr>
      </p:pic>
    </p:spTree>
  </p:cSld>
</p:sld>`
  );

  zip.file(
    'ppt/slides/_rels/slide3.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/osce12_ecg.png"/>
</Relationships>`
  );

  // 6. True Slide 2 -> stored at ppt/slides/slide1.xml (Contains Group Shape <p:grpSp> + Image)
  zip.file(
    'ppt/slides/slide1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Title 1"/>
          <p:cNvSpPr/>
          <p:nvPr><p:ph type="title"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="914400" y="500000"/><a:ext cx="10363200" cy="1100000"/></a:xfrm>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p>
            <a:r><a:rPr lang="en-US" sz="3200" b="1"/><a:t>OSCE 13: Hemodynamic Stabilization &amp; Biomarker Panel</a:t></a:r>
          </a:p>
        </p:txBody>
      </p:sp>
      <p:grpSp>
        <p:nvGrpSpPr>
          <p:cNvPr id="10" name="Clinical Callout Group"/>
          <p:cNvGrpSpPr/>
          <p:nvPr/>
        </p:nvGrpSpPr>
        <p:grpSpPr/>
        <p:sp>
          <p:nvSpPr>
            <p:cNvPr id="11" name="Grouped Protocol Box"/>
            <p:cNvSpPr/>
            <p:nvPr/>
          </p:nvSpPr>
          <p:spPr>
            <a:xfrm><a:off x="914400" y="1900000"/><a:ext cx="5200000" cy="2200000"/></a:xfrm>
          </p:spPr>
          <p:txBody>
            <a:bodyPr/>
            <a:lstStyle/>
            <a:p>
              <a:pPr lvl="0"><a:buChar char="▸"/></a:pPr>
              <a:r><a:rPr lang="en-US" sz="1800" b="1"/><a:t>Dual Antiplatelet Loading: </a:t></a:r>
              <a:r><a:rPr lang="en-US" sz="1800"/><a:t>Aspirin 325 mg + Ticagrelor 180 mg</a:t></a:r>
            </a:p>
            <a:p>
              <a:pPr lvl="0"><a:buChar char="▸"/></a:pPr>
              <a:r><a:rPr lang="en-US" sz="1800"/><a:t>Target Door-to-Balloon (PCI) interval under 90 minutes</a:t></a:r>
            </a:p>
          </p:txBody>
        </p:sp>
        <p:pic>
          <p:nvPicPr>
            <p:cNvPr id="12" name="OSCE 13 Angiogram Preview" descr="Right Coronary Artery Occlusion"/>
            <p:cNvPicPr/>
            <p:nvPr/>
          </p:nvPicPr>
          <p:blipFill>
            <a:blip r:embed="rIdImg2"/>
            <a:stretch><a:fillRect/></a:stretch>
          </p:blipFill>
          <p:spPr>
            <a:xfrm><a:off x="6858000" y="1900000"/><a:ext cx="4572000" cy="3000000"/></a:xfrm>
          </p:spPr>
        </p:pic>
      </p:grpSp>
    </p:spTree>
  </p:cSld>
</p:sld>`
  );

  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/osce13_angio.png"/>
</Relationships>`
  );

  // 7. True Slide 3 -> stored at ppt/slides/slide2.xml (Contains Table <a:tbl> + Image)
  zip.file(
    'ppt/slides/slide2.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Title 1"/>
          <p:cNvSpPr/>
          <p:nvPr><p:ph type="title"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="914400" y="500000"/><a:ext cx="10363200" cy="1000000"/></a:xfrm>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p>
            <a:r><a:rPr lang="en-US" sz="3200" b="1"/><a:t>OSCE 14: Biomarker Kinetics &amp; Risk Stratification Table</a:t></a:r>
          </a:p>
        </p:txBody>
      </p:sp>
      <p:graphicFrame>
        <p:nvGraphicFramePr>
          <p:cNvPr id="5" name="Biomarker Reference Table"/>
          <p:cNvGraphicFramePr/>
          <p:nvPr/>
        </p:nvGraphicFramePr>
        <p:xfrm><a:off x="914400" y="1800000"/><a:ext cx="5600000" cy="3200000"/></p:xfrm>
        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
            <a:tbl>
              <a:tblPr firstRow="1" bandRow="1"/>
              <a:tblGrid>
                <a:gridCol w="1866666"/>
                <a:gridCol w="1866666"/>
                <a:gridCol w="1866666"/>
              </a:tblGrid>
              <a:tr h="500000">
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr b="1"/><a:t>Biomarker</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr b="1"/><a:t>Cutoff Threshold</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr b="1"/><a:t>Peak Window</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
              </a:tr>
              <a:tr h="500000">
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr/><a:t>hs-Troponin I</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr/><a:t>34 ng/L</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr/><a:t>12 - 24 Hours</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
              </a:tr>
              <a:tr h="500000">
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr/><a:t>CK-MB Isoenzyme</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr/><a:t>6.2 ng/mL</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr/><a:t>18 - 24 Hours</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
              </a:tr>
            </a:tbl>
          </a:graphicData>
        </a:graphic>
      </p:graphicFrame>
      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="8" name="OSCE 14 Echocardiogram" descr="Apical 4-Chamber View"/>
          <p:cNvPicPr/>
          <p:nvPr/>
        </p:nvPicPr>
        <p:blipFill>
          <a:blip r:embed="rIdImg3"/>
          <a:stretch><a:fillRect/></a:stretch>
        </p:blipFill>
        <p:spPr>
          <a:xfrm><a:off x="6858000" y="1800000"/><a:ext cx="4572000" cy="3000000"/></a:xfrm>
        </p:spPr>
      </p:pic>
    </p:spTree>
  </p:cSld>
</p:sld>`
  );

  zip.file(
    'ppt/slides/_rels/slide2.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/osce14_echo.png"/>
</Relationships>`
  );

  // 8. True Slide 4 -> stored at ppt/slides/slide4.xml (OSCE 16 Legacy Slide with Artifact Image)
  zip.file(
    'ppt/slides/slide4.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Title 1"/>
          <p:cNvSpPr/>
          <p:nvPr><p:ph type="title"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="914400" y="500000"/><a:ext cx="10363200" cy="1000000"/></a:xfrm>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p>
            <a:r><a:rPr lang="en-US" sz="3200" b="1"/><a:t>OSCE 16: Post-PCI Discharge &amp; Secondary Prevention</a:t></a:r>
          </a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="3" name="Content Placeholder"/>
          <p:cNvSpPr/>
          <p:nvPr><p:ph type="body"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="914400" y="1800000"/><a:ext cx="5486400" cy="3400000"/></a:xfrm>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p>
            <a:pPr lvl="0"><a:buChar char="•"/></a:pPr>
            <a:r><a:rPr lang="en-US" sz="1800"/><a:t>High-intensity Atorvastatin 80 mg nightly</a:t></a:r>
          </a:p>
          <a:p>
            <a:pPr lvl="0"><a:buChar char="•"/></a:pPr>
            <a:r><a:rPr lang="en-US" sz="1800"/><a:t>Outdated draft note: Remove legacy calibration placeholder</a:t></a:r>
          </a:p>
        </p:txBody>
      </p:sp>
      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="9" name="OSCE 16 Legacy Calibration Artifact" descr="Legacy test calibration image to delete or replace"/>
          <p:cNvPicPr/>
          <p:nvPr/>
        </p:nvPicPr>
        <p:blipFill>
          <a:blip r:embed="rIdImg4"/>
          <a:stretch><a:fillRect/></a:stretch>
        </p:blipFill>
        <p:spPr>
          <a:xfrm><a:off x="6858000" y="1800000"/><a:ext cx="4572000" cy="3000000"/></a:xfrm>
        </p:spPr>
      </p:pic>
    </p:spTree>
  </p:cSld>
</p:sld>`
  );

  zip.file(
    'ppt/slides/_rels/slide4.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/osce16_artifact.png"/>
</Relationships>`
  );

  // 9. Add sample media files in ppt/media/
  zip.file(
    'ppt/media/osce12_ecg.png',
    createSamplePngBytes('OSCE 12: 12-LEAD ECG STRIP', 'ST-Elevation II, III, aVF · 25mm/s', '#38bdf8')
  );
  zip.file(
    'ppt/media/osce13_angio.png',
    createSamplePngBytes('OSCE 13: CORONARY ANGIOGRAPHY', 'Proximal RCA 95% TIMI-1 Flow', '#f59e0b')
  );
  zip.file(
    'ppt/media/osce14_echo.png',
    createSamplePngBytes('OSCE 14: 2D TRANSTHORACIC ECHO', 'LVEF 48% · Inferior Wall Hypokinesis', '#10b981')
  );
  zip.file(
    'ppt/media/osce16_artifact.png',
    createSamplePngBytes('OSCE 16: LEGACY PLACEHOLDER', 'Unverified Calibration Graphic (Remove)', '#ef4444')
  );

  return zip.generateAsync({ type: 'uint8array' });
}
