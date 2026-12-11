/**
 * 고급 XLSX 골든 픽스처 생성기 — B304.
 *
 * `fixtures/xlsx/advanced-workbook.xlsx`는 우리 리더·라이터가 **모델로 표현하지 않는**
 * OOXML 기능을 실제로 담은 파일이다. 이 파일로 B302(조건부 서식·유효성·extLst 보존)와
 * B303(그림·차트·OLE·컨트롤·표 관계 보존)을 검증한다.
 *
 * 실행: `npm run poc:xlsx:advanced`
 *
 * 시트 구성:
 *   1. 조건부 — cellIs·dataBar 조건부 서식, 데이터 유효성(목록), autoFilter, x14 extLst
 *   2. 표     — 실제 table 파트(머리글 + 합계 행), tableParts 관계
 *   3. 개체   — drawing(그림 + 차트), oleObjects(임베디드), controls(폼 컨트롤)
 */
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { textEntry, writeZip } from '../src/browser/zip.js';
import type { ZipEntry } from '../src/browser/zip.js';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../..');

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MTIME = new Date('2026-01-01T00:00:00.000Z');

function worksheet(body: string): string {
  return `${DECL}<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">${body}</worksheet>`;
}

function cell(ref: string, value: string): string {
  return `<c r="${ref}" t="inlineStr"><is><t>${value}</t></is></c>`;
}

function numeric(ref: string, value: number): string {
  return `<c r="${ref}"><v>${value}</v></c>`;
}

/* 1x1 투명 PNG */
const PIXEL_PNG = Uint8Array.from(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
    'base64',
  ),
);

const sheet1 = worksheet(
  [
    '<dimension ref="A1:C6"/>',
    '<sheetViews><sheetView tabSelected="1" workbookViewId="0"><selection activeCell="B2" sqref="B2"/></sheetView></sheetViews>',
    '<sheetFormatPr defaultRowHeight="15"/>',
    '<cols><col min="1" max="1" width="14.5" customWidth="1"/><col min="2" max="2" width="11" customWidth="1" style="0"/></cols>',
    '<sheetData>',
    `<row r="1" ht="20" customHeight="1">${cell('A1', '지역')}${cell('B1', '매출')}${cell('C1', '상태')}</row>`,
    `<row r="2" ht="24" customHeight="1">${cell('A2', '서울')}${numeric('B2', 120)}${cell('C2', '초과')}</row>`,
    `<row r="3">${cell('A3', '부산')}${numeric('B3', 90)}${cell('C3', '미달')}</row>`,
    `<row r="4">${cell('A4', '대구')}${numeric('B4', 150)}${cell('C4', '초과')}</row>`,
    `<row r="5">${cell('A5', '광주')}${numeric('B5', 40)}${cell('C5', '미달')}</row>`,
    `<row r="6" hidden="1">${cell('A6', '제주')}${numeric('B6', 70)}${cell('C6', '미달')}</row>`,
    '</sheetData>',
    '<autoFilter ref="A1:C5"/>',
    '<conditionalFormatting sqref="B2:B6"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>100</formula></cfRule></conditionalFormatting>',
    '<conditionalFormatting sqref="B2:B6"><cfRule type="dataBar" priority="2"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>',
    '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="C2:C6"><formula1>"초과,미달"</formula1></dataValidation></dataValidations>',
    '<hyperlinks><hyperlink ref="A2" location="표!A1" display="표로 이동"/></hyperlinks>',
    '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>',
    '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">',
    '<x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">',
    '<x14:cfRule type="expression" id="{A1B2C3D4-0000-4000-8000-000000000001}" priority="1"><xm:f>TRUE</xm:f></x14:cfRule>',
    '<xm:sqref>B2:B6</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings>',
    '</ext></extLst>',
  ].join(''),
);

const sheet2 = worksheet(
  [
    '<dimension ref="A1:C4"/>',
    '<sheetViews><sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>',
    '<sheetFormatPr defaultRowHeight="15"/>',
    '<sheetData>',
    `<row r="1">${cell('A1', '지역')}${cell('B1', '매출')}${cell('C1', '상태')}</row>`,
    `<row r="2">${cell('A2', '서울')}${numeric('B2', 120)}${cell('C2', '초과')}</row>`,
    `<row r="3">${cell('A3', '부산')}${numeric('B3', 90)}${cell('C3', '미달')}</row>`,
    `<row r="4">${cell('A4', '합계')}${numeric('B4', 210)}${cell('C4', '')}</row>`,
    '</sheetData>',
    '<autoFilter ref="A1:C3"/>',
    '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>',
    '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
  ].join(''),
);

const sheet3 = worksheet(
  [
    '<dimension ref="A1:F12"/>',
    '<sheetViews><sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>',
    '<sheetFormatPr defaultRowHeight="15"/>',
    '<sheetData>',
    `<row r="1">${cell('A1', '개체 시트')}${cell('B1', '그림·차트·OLE·컨트롤')}</row>`,
    `<row r="2">${cell('A2', '아래 개체는 모델이 표현하지 않고 원본 그대로 보존된다.')}</row>`,
    '</sheetData>',
    '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>',
    '<drawing r:id="rId1"/>',
    '<oleObjects><oleObject progId="Package" shapeId="1025" r:id="rId2"/></oleObjects>',
    '<controls><control shapeId="1026" r:id="rId3" name="Button 1"/></controls>',
  ].join(''),
);

const workbook = `${DECL}<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_REL}"><workbookPr/>` +
  '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="16000" windowHeight="9000"/></bookViews>' +
  '<sheets>' +
  '<sheet name="조건부" sheetId="1" r:id="rId1"/>' +
  '<sheet name="표" sheetId="2" r:id="rId2"/>' +
  '<sheet name="개체" sheetId="3" r:id="rId3"/>' +
  '</sheets>' +
  '<calcPr calcId="202612" fullCalcOnLoad="1"/></workbook>';

const workbookRels = `${DECL}<Relationships xmlns="${NS_PKG}">` +
  `<Relationship Id="rId1" Type="${NS_REL}/worksheet" Target="worksheets/sheet1.xml"/>` +
  `<Relationship Id="rId2" Type="${NS_REL}/worksheet" Target="worksheets/sheet2.xml"/>` +
  `<Relationship Id="rId3" Type="${NS_REL}/worksheet" Target="worksheets/sheet3.xml"/>` +
  `<Relationship Id="rId4" Type="${NS_REL}/styles" Target="styles.xml"/>` +
  '</Relationships>';

const styles = `${DECL}<styleSheet xmlns="${NS_MAIN}">` +
  '<fonts count="1"><font><sz val="11"/><name val="맑은 고딕"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
  '<dxfs count="1"><dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>' +
  '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>' +
  '</styleSheet>';

const table = `${DECL}<table xmlns="${NS_MAIN}" id="1" name="SalesTable" displayName="SalesTable" ref="A1:C4" totalsRowCount="1">` +
  '<autoFilter ref="A1:C3"/>' +
  '<tableColumns count="3">' +
  '<tableColumn id="1" name="지역" totalsRowLabel="합계"/>' +
  '<tableColumn id="2" name="매출" totalsRowFunction="sum"/>' +
  '<tableColumn id="3" name="상태"/>' +
  '</tableColumns>' +
  '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>' +
  '</table>';

const sheet2Rels = `${DECL}<Relationships xmlns="${NS_PKG}">` +
  `<Relationship Id="rId1" Type="${NS_REL}/table" Target="../tables/table1.xml"/>` +
  '</Relationships>';

const sheet3Rels = `${DECL}<Relationships xmlns="${NS_PKG}">` +
  `<Relationship Id="rId1" Type="${NS_REL}/drawing" Target="../drawings/drawing1.xml"/>` +
  `<Relationship Id="rId2" Type="${NS_REL}/oleObject" Target="../embeddings/oleObject1.bin"/>` +
  `<Relationship Id="rId3" Type="${NS_REL}/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"/>` +
  '</Relationships>';

const drawing = `${DECL}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${NS_REL}">` +
  '<xdr:twoCellAnchor editAs="oneCell">' +
  '<xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
  '<xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
  '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>' +
  '<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
  '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>' +
  '</xdr:pic><xdr:clientData/></xdr:twoCellAnchor>' +
  '<xdr:twoCellAnchor>' +
  '<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
  '<xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>15</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
  '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
  '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
  '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId2"/>' +
  '</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>' +
  '</xdr:wsDr>';

const drawingRels = `${DECL}<Relationships xmlns="${NS_PKG}">` +
  `<Relationship Id="rId1" Type="${NS_REL}/image" Target="../media/pixel.png"/>` +
  `<Relationship Id="rId2" Type="${NS_REL}/chart" Target="../charts/chart1.xml"/>` +
  '</Relationships>';

const chart = `${DECL}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${NS_REL}">` +
  '<c:chart>' +
  '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>매출 차트</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>' +
  '<c:autoTitleDeleted val="0"/>' +
  '<c:plotArea><c:layout/>' +
  '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' +
  '<c:ser><c:idx val="0"/><c:order val="0"/>' +
  '<c:tx><c:strRef><c:f>표!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>매출</c:v></c:pt></c:strCache></c:strRef></c:tx>' +
  '<c:cat><c:strRef><c:f>표!$A$2:$A$3</c:f><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>서울</c:v></c:pt><c:pt idx="1"><c:v>부산</c:v></c:pt></c:strCache></c:strRef></c:cat>' +
  '<c:val><c:numRef><c:f>표!$B$2:$B$3</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>120</c:v></c:pt><c:pt idx="1"><c:v>90</c:v></c:pt></c:numCache></c:numRef></c:val>' +
  '</c:ser><c:axId val="1000001"/><c:axId val="1000002"/></c:barChart>' +
  '<c:catAx><c:axId val="1000001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:tickLblPos val="nextTo"/><c:crossAx val="1000002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>' +
  '<c:valAx><c:axId val="1000002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:tickLblPos val="nextTo"/><c:crossAx val="1000001"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>' +
  '</c:plotArea>' +
  '<c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend>' +
  '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/>' +
  '</c:chart></c:chartSpace>';

const ctrlProp = `${DECL}<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="Button"/>`;

const OLE_BYTES = Uint8Array.from(Buffer.from('PK\u0003\u0004PKPilot0026 embedded OLE placeholder', 'latin1'));

const contentTypes = `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
  '<Default Extension="xml" ContentType="application/xml"/>' +
  '<Default Extension="png" ContentType="image/png"/>' +
  '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>' +
  '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
  '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
  '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
  '<Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
  '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
  '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>' +
  '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' +
  '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' +
  '<Override PartName="/xl/ctrlProps/ctrlProp1.xml" ContentType="application/vnd.ms-excel.controlproperties+xml"/>' +
  '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
  '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
  '</Types>';

const packageRels = `${DECL}<Relationships xmlns="${NS_PKG}">` +
  `<Relationship Id="rId1" Type="${NS_REL}/officeDocument" Target="xl/workbook.xml"/>` +
  `<Relationship Id="rId2" Type="${NS_PKG.replace('/relationships', '/relationships')}/metadata/core-properties" Target="docProps/core.xml"/>` +
  `<Relationship Id="rId3" Type="${NS_REL}/extended-properties" Target="docProps/app.xml"/>` +
  '</Relationships>';

const core = `${DECL}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
  '<dc:title>고급 XLSX 골든 픽스처</dc:title><dc:creator>PKPilot0026</dc:creator>' +
  '<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00.000Z</dcterms:created>' +
  '<dcterms:modified xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00.000Z</dcterms:modified>' +
  '</cp:coreProperties>';

const app = `${DECL}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">` +
  '<Application>PKPilot0026 golden fixture</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>' +
  '<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>워크시트</vt:lpstr></vt:variant><vt:variant><vt:i4>3</vt:i4></vt:variant></vt:vector></HeadingPairs>' +
  '<TitlesOfParts><vt:vector size="3" baseType="lpstr"><vt:lpstr>조건부</vt:lpstr><vt:lpstr>표</vt:lpstr><vt:lpstr>개체</vt:lpstr></vt:vector></TitlesOfParts>' +
  '<Company></Company><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><AppVersion>1.0</AppVersion>' +
  '</Properties>';

const entries: ZipEntry[] = [
  textEntry('[Content_Types].xml', contentTypes),
  textEntry('_rels/.rels', packageRels),
  textEntry('docProps/core.xml', core),
  textEntry('docProps/app.xml', app),
  textEntry('xl/workbook.xml', workbook),
  textEntry('xl/_rels/workbook.xml.rels', workbookRels),
  textEntry('xl/styles.xml', styles),
  textEntry('xl/worksheets/sheet1.xml', sheet1),
  textEntry('xl/worksheets/sheet2.xml', sheet2),
  textEntry('xl/worksheets/sheet3.xml', sheet3),
  textEntry('xl/worksheets/_rels/sheet2.xml.rels', sheet2Rels),
  textEntry('xl/worksheets/_rels/sheet3.xml.rels', sheet3Rels),
  textEntry('xl/tables/table1.xml', table),
  textEntry('xl/drawings/drawing1.xml', drawing),
  textEntry('xl/drawings/_rels/drawing1.xml.rels', drawingRels),
  textEntry('xl/charts/chart1.xml', chart),
  textEntry('xl/ctrlProps/ctrlProp1.xml', ctrlProp),
  { name: 'xl/media/pixel.png', data: PIXEL_PNG },
  { name: 'xl/embeddings/oleObject1.bin', data: OLE_BYTES },
];

const bytes = writeZip(entries, { level: 6, mtime: MTIME });
const target = resolve(repoRoot, 'fixtures/xlsx/advanced-workbook.xlsx');
mkdirSync(dirname(target), { recursive: true });
writeFileSync(target, bytes);


/* ── 고밀도 그리드 검증용 대형 워크북(B306) ─────────────────────── */

function buildLargeWorkbook(rows: number): Uint8Array {
  const rowXml: string[] = [];
  rowXml.push(`<row r="1">${cell('A1', '번호')}${cell('B1', '항목')}${cell('C1', '수량')}${cell('D1', '단가')}${cell('E1', '금액')}${cell('F1', '비고')}</row>`);
  for (let index = 1; index <= rows; index += 1) {
    const row = index + 1;
    rowXml.push(
      `<row r="${row}">` +
        numeric(`A${row}`, index) +
        cell(`B${row}`, `항목 ${index}`) +
        numeric(`C${row}`, (index % 17) + 1) +
        numeric(`D${row}`, 1000 + (index % 500)) +
        `<c r="E${row}"><f>C${row}*D${row}</f><v>${((index % 17) + 1) * (1000 + (index % 500))}</v></c>` +
        cell(`F${row}`, index % 25 === 0 ? '확인 필요' : '') +
        '</row>',
    );
  }
  const sheet = worksheet(
    [
      `<dimension ref="A1:F${rows + 1}"/>`,
      '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>',
      '<sheetFormatPr defaultRowHeight="15"/>',
      '<cols><col min="1" max="1" width="8" customWidth="1"/><col min="2" max="2" width="18" customWidth="1"/></cols>',
      `<sheetData>${rowXml.join('')}</sheetData>`,
      '<autoFilter ref="A1:F2"/>',
      '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>',
    ].join(''),
  );
  const wideBook = `${DECL}<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_REL}"><workbookPr/>` +
    '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="16000" windowHeight="9000"/></bookViews>' +
    '<sheets><sheet name="대량 데이터" sheetId="1" r:id="rId1"/></sheets>' +
    '<calcPr calcId="202612" fullCalcOnLoad="1"/></workbook>';
  const wideRels = `${DECL}<Relationships xmlns="${NS_PKG}">` +
    `<Relationship Id="rId1" Type="${NS_REL}/worksheet" Target="worksheets/sheet1.xml"/>` +
    `<Relationship Id="rId2" Type="${NS_REL}/styles" Target="styles.xml"/>` +
    '</Relationships>';
  const wideTypes = `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
    '</Types>';
  return writeZip(
    [
      textEntry('[Content_Types].xml', wideTypes),
      textEntry('_rels/.rels', packageRels),
      textEntry('docProps/core.xml', core),
      textEntry('docProps/app.xml', app.replace(/<TitlesOfParts>[\s\S]*<\/TitlesOfParts>/, '<TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>대량 데이터</vt:lpstr></vt:vector></TitlesOfParts>').replace('<vt:i4>3</vt:i4>', '<vt:i4>1</vt:i4>')),
      textEntry('xl/workbook.xml', wideBook),
      textEntry('xl/_rels/workbook.xml.rels', wideRels),
      textEntry('xl/styles.xml', styles),
      textEntry('xl/worksheets/sheet1.xml', sheet),
    ],
    { level: 6, mtime: MTIME },
  );
}

const largeBytes = buildLargeWorkbook(1200);
const largeTarget = resolve(repoRoot, 'fixtures/xlsx/large-workbook.xlsx');
writeFileSync(largeTarget, largeBytes);

const manifest = {
  file: 'fixtures/xlsx/advanced-workbook.xlsx',
  largeFile: 'fixtures/xlsx/large-workbook.xlsx',
  largeRows: 1200,
  byteLength: bytes.byteLength,
  sheets: [
    {
      name: '조건부',
      part: 'xl/worksheets/sheet1.xml',
      features: {
        conditionalFormatting: 2,
        dataValidations: 1,
        extLst: 1,
        'x14:conditionalFormattings': 1,
        autoFilter: 1,
        hyperlinks: 1,
      },
      rowHeight: { row: 2, ht: 20 },
      hiddenRow: 6,
    },
    { name: '표', part: 'xl/worksheets/sheet2.xml', features: { tableParts: 1 } },
    {
      name: '개체',
      part: 'xl/worksheets/sheet3.xml',
      features: { drawing: 1, oleObjects: 1, controls: 1 },
    },
  ],
  objects: {
    table: { part: 'xl/tables/table1.xml', name: 'SalesTable', ref: 'A1:C4', totalsRowCount: 1 },
    chart: { part: 'xl/charts/chart1.xml', title: '매출 차트', chartType: 'barChart', series: 1 },
    ole: 'xl/embeddings/oleObject1.bin',
    control: 'xl/ctrlProps/ctrlProp1.xml',
    media: 'xl/media/pixel.png',
  },
};

writeFileSync(resolve(repoRoot, 'fixtures/xlsx/advanced-workbook.json'), `${JSON.stringify(manifest, null, 2)}\n`);

console.log(`✓ ${target} (${bytes.byteLength.toLocaleString()} bytes, ${entries.length} parts)`);
