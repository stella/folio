import type { DeclaredChild } from "../docx/containerChildren.gen";

const pPr = {
  pStyle: '<w:pStyle w:val="Heading1"/>',
  keepNext: "<w:keepNext/>",
  keepLines: "<w:keepLines/>",
  pageBreakBefore: '<w:pageBreakBefore w:val="0"/>',
  // Attributes in the order the writer emits them: a modelled child comes
  // back rebuilt from the model, so the sample is what the model spells.
  framePr:
    '<w:framePr w:dropCap="drop" w:lines="3" w:vAnchor="text" w:wrap="around"/>',
  widowControl: "<w:widowControl/>",
  numPr: '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="4"/></w:numPr>',
  suppressLineNumbers: "<w:suppressLineNumbers/>",
  pBdr: '<w:pBdr><w:top w:val="single" w:sz="4" w:space="1" w:color="auto"/></w:pBdr>',
  shd: '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>',
  tabs: '<w:tabs><w:tab w:val="left" w:pos="1440"/></w:tabs>',
  suppressAutoHyphens: "<w:suppressAutoHyphens/>",
  kinsoku: "<w:kinsoku/>",
  wordWrap: '<w:wordWrap w:val="0"/>',
  overflowPunct: "<w:overflowPunct/>",
  topLinePunct: "<w:topLinePunct/>",
  autoSpaceDE: '<w:autoSpaceDE w:val="0"/>',
  autoSpaceDN: '<w:autoSpaceDN w:val="0"/>',
  bidi: "<w:bidi/>",
  adjustRightInd: '<w:adjustRightInd w:val="0"/>',
  snapToGrid: "<w:snapToGrid/>",
  spacing: '<w:spacing w:before="240" w:after="120"/>',
  ind: '<w:ind w:left="720" w:firstLine="360"/>',
  contextualSpacing: "<w:contextualSpacing/>",
  mirrorIndents: "<w:mirrorIndents/>",
  suppressOverlap: "<w:suppressOverlap/>",
  jc: '<w:jc w:val="center"/>',
  textDirection: '<w:textDirection w:val="tbRl"/>',
  textAlignment: '<w:textAlignment w:val="baseline"/>',
  textboxTightWrap: '<w:textboxTightWrap w:val="allLines"/>',
  outlineLvl: '<w:outlineLvl w:val="2"/>',
  divId: '<w:divId w:val="1234567"/>',
  cnfStyle: '<w:cnfStyle w:val="000000100000" w:oddHBand="1"/>',
  rPr: '<w:rPr><w:sz w:val="21"/></w:rPr>',
  sectPr: '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>',
  pPrChange:
    '<w:pPrChange w:id="9" w:author="Reviewer" w:date="2024-01-01T00:00:00Z"><w:pPr><w:jc w:val="both"/></w:pPr></w:pPrChange>',
} as const satisfies Record<DeclaredChild<"paragraph-properties">, string>;
const rPr = {
  ins: '<w:ins w:id="11" w:author="Reviewer" w:date="2026-05-15T12:00:00Z"/>',
  del: '<w:del w:id="12" w:author="Reviewer" w:date="2026-05-15T12:00:00Z"/>',
  moveFrom:
    '<w:moveFrom w:id="13" w:author="Reviewer" w:date="2026-05-15T12:00:00Z"/>',
  moveTo:
    '<w:moveTo w:id="14" w:author="Reviewer" w:date="2026-05-15T12:00:00Z"/>',
  rStyle: '<w:rStyle w:val="Emphasis"/>',
  rFonts: '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>',
  b: "<w:b/>",
  bCs: "<w:bCs/>",
  i: "<w:i/>",
  iCs: "<w:iCs/>",
  caps: "<w:caps/>",
  smallCaps: "<w:smallCaps/>",
  strike: "<w:strike/>",
  dstrike: "<w:dstrike/>",
  outline: "<w:outline/>",
  shadow: "<w:shadow/>",
  emboss: "<w:emboss/>",
  imprint: "<w:imprint/>",
  noProof: "<w:noProof/>",
  snapToGrid: '<w:snapToGrid w:val="0"/>',
  vanish: "<w:vanish/>",
  webHidden: "<w:webHidden/>",
  color: '<w:color w:val="1F4E79"/>',
  spacing: '<w:spacing w:val="20"/>',
  w: '<w:w w:val="110"/>',
  kern: '<w:kern w:val="18"/>',
  position: '<w:position w:val="6"/>',
  sz: '<w:sz w:val="22"/>',
  szCs: '<w:szCs w:val="22"/>',
  highlight: '<w:highlight w:val="yellow"/>',
  u: '<w:u w:val="single"/>',
  effect: '<w:effect w:val="shimmer"/>',
  bdr: '<w:bdr w:val="single" w:sz="4" w:space="0" w:color="auto"/>',
  shd: '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>',
  fitText: '<w:fitText w:val="1440" w:id="3"/>',
  vertAlign: '<w:vertAlign w:val="superscript"/>',
  rtl: "<w:rtl/>",
  cs: "<w:cs/>",
  em: '<w:em w:val="dot"/>',
  lang: '<w:lang w:val="cs-CZ" w:eastAsia="ja-JP"/>',
  eastAsianLayout: '<w:eastAsianLayout w:id="5" w:combine="1"/>',
  specVanish: "<w:specVanish/>",
  oMath: "<w:oMath/>",
  rPrChange:
    '<w:rPrChange w:id="7" w:author="Reviewer" w:date="2026-05-15T12:00:00Z">' +
    '<w:rPr><w:b/><w:bdr w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:rPr>' +
    "</w:rPrChange>",
} as const satisfies Record<DeclaredChild<"run-properties">, string>;
const tblPr = {
  tblStyle: '<w:tblStyle w:val="TableGrid"/>',
  tblpPr: '<w:tblpPr w:leftFromText="180" w:vertAnchor="text" w:tblpX="100"/>',
  tblOverlap: '<w:tblOverlap w:val="never"/>',
  bidiVisual: "<w:bidiVisual/>",
  tblStyleRowBandSize: '<w:tblStyleRowBandSize w:val="2"/>',
  tblStyleColBandSize: '<w:tblStyleColBandSize w:val="3"/>',
  tblW: '<w:tblW w:w="5000" w:type="pct"/>',
  jc: '<w:jc w:val="center"/>',
  tblCellSpacing: '<w:tblCellSpacing w:w="15" w:type="dxa"/>',
  tblInd: '<w:tblInd w:w="120" w:type="dxa"/>',
  tblBorders:
    '<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders>',
  shd: '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>',
  tblLayout: '<w:tblLayout w:type="fixed"/>',
  tblCellMar: '<w:tblCellMar><w:top w:w="57" w:type="dxa"/></w:tblCellMar>',
  tblLook: '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0"/>',
  tblCaption: '<w:tblCaption w:val="Quarterly totals"/>',
  tblDescription: '<w:tblDescription w:val="Totals per quarter"/>',
  tblPrChange:
    '<w:tblPrChange w:id="7" w:author="Reviewer" w:date="2026-05-15T12:00:00Z">' +
    '<w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr></w:tblPrChange>',
} as const satisfies Record<DeclaredChild<"table-properties">, string>;
const trPr = {
  cnfStyle: '<w:cnfStyle w:val="100000000000"/>',
  divId: '<w:divId w:val="7"/>',
  gridBefore: '<w:gridBefore w:val="2"/>',
  gridAfter: '<w:gridAfter w:val="1"/>',
  wBefore: '<w:wBefore w:w="900" w:type="dxa"/>',
  wAfter: '<w:wAfter w:w="450" w:type="dxa"/>',
  cantSplit: "<w:cantSplit/>",
  trHeight: '<w:trHeight w:val="480" w:hRule="atLeast"/>',
  tblHeader: "<w:tblHeader/>",
  tblCellSpacing: '<w:tblCellSpacing w:w="15" w:type="dxa"/>',
  jc: '<w:jc w:val="center"/>',
  hidden: "<w:hidden/>",
  ins: '<w:ins w:id="4" w:author="Reviewer" w:date="2026-05-15T12:00:00Z"/>',
  del: '<w:del w:id="5" w:author="Reviewer" w:date="2026-05-15T12:00:00Z"/>',
  trPrChange:
    '<w:trPrChange w:id="6" w:author="Reviewer" w:date="2026-05-15T12:00:00Z">' +
    "<w:trPr><w:tblHeader/></w:trPr></w:trPrChange>",
} as const satisfies Record<DeclaredChild<"row-properties">, string>;
const tcPr = {
  cnfStyle: '<w:cnfStyle w:val="000100000000"/>',
  tcW: '<w:tcW w:w="2400" w:type="dxa"/>',
  gridSpan: '<w:gridSpan w:val="2"/>',
  hMerge: '<w:hMerge w:val="restart"/>',
  vMerge: '<w:vMerge w:val="restart"/>',
  tcBorders:
    '<w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tcBorders>',
  shd: '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>',
  noWrap: "<w:noWrap/>",
  tcMar: '<w:tcMar><w:top w:w="57" w:type="dxa"/></w:tcMar>',
  textDirection: '<w:textDirection w:val="tbRl"/>',
  tcFitText: "<w:tcFitText/>",
  vAlign: '<w:vAlign w:val="center"/>',
  hideMark: "<w:hideMark/>",
  headers: '<w:headers><w:header w:val="TopLeft"/></w:headers>',
  cellIns:
    '<w:cellIns w:id="11" w:author="Reviewer" w:date="2026-05-15T12:00:00Z"/>',
  cellDel:
    '<w:cellDel w:id="12" w:author="Reviewer" w:date="2026-05-15T12:00:00Z"/>',
  cellMerge:
    '<w:cellMerge w:id="13" w:author="Reviewer" w:date="2026-05-15T12:00:00Z" w:vMerge="cont"/>',
  tcPrChange:
    '<w:tcPrChange w:id="14" w:author="Reviewer" w:date="2026-05-15T12:00:00Z">' +
    '<w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr></w:tcPrChange>',
} as const satisfies Record<DeclaredChild<"cell-properties">, string>;

export const stylePropertySamples = { pPr, rPr, tblPr, trPr, tcPr };
