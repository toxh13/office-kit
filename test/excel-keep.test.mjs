// excel-keep.test.mjs — 파일 엔진이 고치지 않은 내용을 그대로 지키는지 (exceljs가 버리거나 바꾸는 것: 링크·메모·그림·입력 제한·나누기 등)
import { test, describe, after } from 'node:test';
import assert from 'node:assert/strict';
import { excelEdit, excelInspect } from '../src/core/excel.mjs';
import { tempDir } from './helpers/fixtures.mjs';
import { makeXlsx, zipPart, str, num, fml, row, styles, table, PNG } from './helpers/xlsx-raw.mjs';

const tmp = tempDir('officekit-xlkeep-');
after(() => tmp.cleanup());
let seq = 0;
const book = (sheets, opts) => makeXlsx(tmp.path(`b${++seq}.xlsx`), sheets, opts);
async function edit(src, ops) {
  const out = tmp.path(`o${++seq}.xlsx`);
  await excelEdit(src, ops, { output: out, engine: 'file' });
  return out;
}
const sheet = (out, n = 1) => zipPart(out, `xl/worksheets/sheet${n}.xml`);
const set = (cells = { Z9: 1 }) => ({ op: 'set_cells', sheet: 1, cells });

describe('링크', () => {
  const make = () => book([{
    name: '자료',
    data: row(1, str('A1', '이름'), num('B1', 100), fml('C1', 'B1*2', 200), num('D1', 45000, 1)) + row(3, str('A3', '묶음')),
    after: '<hyperlinks><hyperlink ref="A1" r:id="rId1" tooltip="도움말"/><hyperlink ref="B1" r:id="rId2"/><hyperlink ref="C1" location="자료!A1"/><hyperlink ref="D1" r:id="rId2" location="둘째"/>'
      + '<hyperlink ref="A3:B3" r:id="rId1"/><hyperlink ref="E5" location="자료!B1" display="빈 칸"/></hyperlinks>',
    rels: [['hyperlink', 'https://example.com/a?x=1&amp;y=2', true], ['hyperlink', 'mailto:a@example.com', true]],
  }]);
  const links = async (out) => {
    const xml = await sheet(out);
    const rels = (await zipPart(out, 'xl/worksheets/_rels/sheet1.xml.rels')) ?? '';
    return Object.fromEntries([...xml.matchAll(/<hyperlink\b[^>]*>/g)].map(([t]) => {
      const at = (n) => new RegExp(`\\s${n}="([^"]*)"`).exec(t)?.[1];
      const rid = at('r:id');
      const target = rid && new RegExp(`<Relationship\\b[^>]*Id="${rid}"[^>]*>`).exec(rels)?.[0];
      return [at('ref'), [target ? /Target="([^"]*)"/.exec(target)[1] : null, at('location') ?? null, at('tooltip') ?? at('display') ?? null]];
    }));
  };

  test('숫자·날짜·수식 칸의 링크도 값이 글자로 바뀌지 않고, 범위·빈 칸 링크도 남음', async () => {
    const out = await edit(await make(), [set()]);
    const xml = await sheet(out);
    assert.match(xml, /<c r="B1"[^>]*><v>100<\/v>/);
    assert.match(xml, /<c r="C1"[^>]*><f>B1\*2<\/f>/);
    assert.match(xml, /<c r="D1"[^>]*><v>45000<\/v>/);
    assert.deepEqual(await links(out), {
      A1: ['https://example.com/a?x=1&amp;y=2', null, '도움말'], B1: ['mailto:a@example.com', null, null], C1: [null, '자료!A1', null],
      D1: ['mailto:a@example.com', '둘째', null], 'A3:B3': ['https://example.com/a?x=1&amp;y=2', null, null], E5: [null, '자료!B1', '빈 칸'],
    });
  });

  test('행·열을 넣고 지우면 링크도 함께 옮김, 지운 칸·비운 칸의 링크는 없어짐, 값을 새로 써도 링크는 남음', async () => {
    assert.deepEqual(Object.keys(await links(await edit(await make(), [{ op: 'insert_rows', sheet: 1, at: 2 }, { op: 'insert_columns', sheet: 1, at: 'B' }]))), ['A1', 'C1', 'D1', 'E1', 'A4:C4', 'F6']);
    assert.deepEqual(Object.keys(await links(await edit(await make(), [{ op: 'delete_rows', sheet: 1, at: 1 }]))), ['A2:B2', 'E4']);
    assert.deepEqual(Object.keys(await links(await edit(await make(), [{ op: 'clear', sheet: 1, range: 'A1:B1' }, set({ C1: null, D1: '새 글' })]))), ['D1', 'A3:B3', 'E5']);
  });
});

test('아주 긴 파일 이름으로도 저장됨 (임시 파일 이름이 255자를 넘지 않게)', async () => {
  const src = await book([{ name: '자료', data: row(1, num('A1', 1)) }]);
  const out = tmp.path(`${'가'.repeat(240)}.xlsx`);
  await excelEdit(src, [set()], { output: out, engine: 'file' });
  assert.match(await sheet(out), /r="Z9"/);
});

describe('메모', () => {
  const shape = (id, r, c, w) => `<v:shape id="_x0000_s${id}" type="#_x0000_t202" style="width:${w}pt;height:50pt"><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:Anchor>${c + 1}, 15, ${r}, 2, ${c + 3}, 15, ${r + 4}, 4</x:Anchor><x:Row>${r}</x:Row><x:Column>${c}</x:Column></x:ClientData></v:shape>`;
  const make = () => book([{
    name: '자료', data: row(1, str('A1', '이름')) + row(3, num('B3', 1)), after: '<legacyDrawing r:id="rId1"/>',
    rels: [['vmlDrawing', '../drawings/vmlDrawing1.vml'], ['comments', '../comments1.xml']],
  }], {
    types: '<Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>',
    parts: {
      'xl/comments1.xml': '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>김담당</author></authors><commentList>'
        + '<comment ref="A1" authorId="0"><text><t>그냥 글</t></text></comment><comment ref="D5" authorId="0"><text><r><rPr><b/></rPr><t>빈 칸 메모</t></r></text></comment></commentList></comments>',
      'xl/drawings/vmlDrawing1.vml': `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">${shape(1025, 0, 0, 300)}${shape(1026, 4, 3, 200)}</xml>`,
    },
  });
  const parts = async (out) => {
    const names = await zipPart(out);
    const c = names.filter((n) => /comments\d*\.xml$/.test(n)); const v = names.filter((n) => /\.vml$/.test(n));
    return { comments: c.length ? await zipPart(out, c[0]) : '', vml: v.length ? await zipPart(out, v[0]) : '', count: c.length };
  };

  test('글·작성자·상자 크기, 값이 없는 칸의 메모도 그대로', async () => {
    const out = await edit(await make(), [set()]);
    const { comments, vml, count } = await parts(out);
    assert.equal(count, 1);
    assert.match(comments, /<author>김담당<\/author>[\s\S]*ref="A1"[\s\S]*그냥 글[\s\S]*ref="D5"[\s\S]*빈 칸 메모/);
    assert.match(vml, /width:300pt[\s\S]*width:200pt/);
    assert.match(await sheet(out), /<legacyDrawing r:id="[^"]+"\/>/);
    assert.match(await zipPart(out, '[Content_Types].xml'), /PartName="\/xl\/comments1\.xml"[\s\S]*|Extension="vml"/);
  });

  test('행을 넣으면 함께 내려가고, 지우거나 모두 지우기 하면 없어짐', async () => {
    const down = await parts(await edit(await make(), [{ op: 'insert_rows', sheet: 1, at: 3, count: 2 }]));
    assert.match(down.comments, /ref="A1"[\s\S]*ref="D7"/);
    assert.match(down.vml, /<x:Anchor>4, 15, 6, 2, 6, 15, 10, 4<\/x:Anchor><x:Row>6<\/x:Row><x:Column>3<\/x:Column>/);
    const gone = await parts(await edit(await make(), [{ op: 'delete_rows', sheet: 1, at: 5 }]));
    assert.doesNotMatch(gone.comments, /빈 칸 메모/);
    assert.doesNotMatch(gone.vml, /_s1026/);
    const cleared = await edit(await make(), [{ op: 'clear', sheet: 1, range: 'A1:E9', what: 'all' }]);
    assert.equal((await parts(cleared)).count, 0);
    assert.doesNotMatch(await sheet(cleared), /legacyDrawing/);
  });
});

describe('그림', () => {
  const pic = (id, extra = '') => `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="그림 ${id}" descr="회사 로고"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/><a:srcRect l="10000"/><a:stretch/></xdr:blipFill><xdr:spPr><a:xfrm rot="5400000"/>${extra}</xdr:spPr></xdr:pic><xdr:clientData/>`;
  const at = (tag, c, r) => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
  const make = () => book([{ name: '자료', data: row(1, str('A1', '이름')), after: '<drawing r:id="rId1"/>', rels: [['drawing', '../drawings/drawing1.xml']] }], {
    types: '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>',
    parts: {
      'xl/media/image1.png': PNG,
      'xl/drawings/_rels/drawing1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>',
      'xl/drawings/drawing1.xml': '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        + `<xdr:twoCellAnchor>${at('from', 1, 4)}${at('to', 3, 8)}${pic(1)}</xdr:twoCellAnchor>`
        + `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="100" cy="100"/>${pic(2)}</xdr:absoluteAnchor></xdr:wsDr>`,
    },
  });

  test('자르기·돌리기·대체 글·절대 위치 그림도 그대로, 행을 넣으면 위치만 옮김', async () => {
    const out = await edit(await make(), [{ op: 'insert_rows', sheet: 1, at: 2, count: 3 }]);
    const names = await zipPart(out);
    const d = await zipPart(out, names.find((n) => /^xl\/drawings\/[^/]+\.xml$/.test(n)));
    assert.equal(names.filter((n) => n.startsWith('xl/media/')).length, 1);
    assert.equal((d.match(/descr="회사 로고"/g) ?? []).length, 2);
    assert.match(d, /<a:srcRect l="10000"\/>[\s\S]*rot="5400000"/);
    assert.match(d, /<xdr:row>7<\/xdr:row>[\s\S]*<xdr:row>11<\/xdr:row>[\s\S]*<xdr:absoluteAnchor>/);
    assert.match(await sheet(out), /<drawing r:id="[^"]+"\/>/);
    assert.match(await zipPart(out, '[Content_Types].xml'), /Extension="png"[\s\S]*drawing1\.xml/);
  });
});

describe('시트 설정', () => {
  test('옛 시트 암호·쪽 나누기·쪽 번호·0 숨김·계산 설정·무시한 오류가 그대로', async () => {
    const src = await book([{
      name: '자료', before: '<sheetPr codeName="Sheet1"/><sheetViews><sheetView showZeros="0" tabSelected="1" workbookViewId="0"/></sheetViews>',
      data: Array.from({ length: 12 }, (_, i) => row(i + 1, num(`A${i + 1}`, i))).join(''),
      after: '<sheetProtection password="CC1A" sheet="1" objects="1" scenarios="1"/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape"/>'
        + '<rowBreaks count="2" manualBreakCount="2"><brk id="4" max="16383" man="1"/><brk id="9" max="16383" man="1"/></rowBreaks><colBreaks count="1" manualBreakCount="1"><brk id="3" max="1048575" man="1"/></colBreaks>'
        + '<ignoredErrors><ignoredError sqref="A2:A5" numberStoredAsText="1"/></ignoredErrors>',
    }], { wbAfter: '<calcPr calcId="191029" calcMode="manual" iterate="1" iterateCount="50"/>' });
    const xml = await sheet(await edit(src, [set({ A2: 5 })]));
    assert.match(xml, /<sheetProtection password="CC1A" sheet="1" objects="1" scenarios="1"\/>/);
    assert.match(xml, /<rowBreaks count="2" manualBreakCount="2"><brk id="4"[^>]*\/><brk id="9"/);
    assert.match(xml, /<colBreaks count="1" manualBreakCount="1"><brk id="3"/);
    assert.match(xml, /<pageSetup paperSize="9" orientation="landscape"\/>/);
    assert.match(xml, /<sheetView showZeros="0"/);
    assert.match(xml, /<sheetPr codeName="Sheet1"\/>/);
    assert.match(xml, /<ignoredError sqref="A2:A5" numberStoredAsText="1"\/>/);
    const out = await edit(src, [{ op: 'insert_rows', sheet: 1, at: 6, count: 2 }, { op: 'delete_columns', sheet: 1, at: 'B' }]);
    assert.match(await sheet(out), /<brk id="4"[^>]*\/><brk id="11"[\s\S]*<colBreaks[^>]*><brk id="2"/);
    const wb = await zipPart(out, 'xl/workbook.xml');
    assert.match(wb, /<calcPr(?=[^>]*calcMode="manual")(?=[^>]*iterate="1")(?=[^>]*iterateCount="50")(?=[^>]*fullCalcOnLoad="1")/);
    const frozen = await sheet(await edit(src, [{ op: 'freeze', sheet: 1, cell: 'A2' }]));
    assert.match(frozen, /<sheetView(?=[^>]*showZeros="0")[^>]*><pane[^>]*topLeftCell="A2"/);
  });

  test('조건부 서식: 참이면 멈춤·표시 형식·글자 포함 규칙이 그대로', async () => {
    const src = await book([{
      name: '자료', data: row(1, num('A1', 1), str('B1', '긴급')),
      after: '<conditionalFormatting sqref="A1:A9"><cfRule type="cellIs" dxfId="0" priority="2" stopIfTrue="1" operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting>'
        + '<conditionalFormatting sqref="B1:B9"><cfRule type="containsText" dxfId="0" priority="1" operator="containsText" text="긴급"><formula>NOT(ISERROR(SEARCH("긴급",B1)))</formula></cfRule></conditionalFormatting>'
        + '<conditionalFormatting sqref="C1:C9"><cfRule type="aboveAverage" dxfId="0" priority="3" stdDev="1"/></conditionalFormatting>',
    }], { styles: styles({ dxfs: '<dxfs count="1"><dxf><numFmt numFmtId="170" formatCode="#,##0.0"/><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf></dxfs>' }) });
    const out = await edit(src, [{ op: 'insert_rows', sheet: 1, at: 1 }]);
    const xml = await sheet(out);
    assert.match(xml, /sqref="A2:A10"><cfRule(?=[^>]*stopIfTrue="1")(?=[^>]*operator="greaterThan")(?=[^>]*type="cellIs")/);
    assert.match(xml, /<cfRule(?=[^>]*type="containsText")(?=[^>]*operator="containsText")(?=[^>]*text="긴급")[^>]*><formula>NOT\(ISERROR\(SEARCH\(&quot;긴급&quot;,B2\)\)\)|<cfRule(?=[^>]*type="containsText")(?=[^>]*text="긴급")[^>]*><formula>NOT\(ISERROR\(SEARCH\("긴급",B2\)\)\)/);
    assert.match(xml, /<cfRule(?=[^>]*type="aboveAverage")(?=[^>]*stdDev="1")/);
    assert.match(await zipPart(out, 'xl/styles.xml'), /<dxf>[\s\S]*formatCode="#,##0\.0"/);
  });

  test('데이터 표(가상 분석)·시나리오는 고치지 않음', async () => {
    const dt = await book([{ name: '자료', data: row(1, num('A1', 1)) + row(2, '<c r="B2"><f t="dataTable" ref="B2:B3" dt2D="0" dtr="0" r1="A1"/><v>3</v></c>') }]);
    await assert.rejects(edit(dt, [set()]), /사라지는 내용이 있어[^—]*데이터 표/);
    const sc = await book([{ name: '자료', data: row(1, num('A1', 1)), after: '<scenarios current="0"><scenario name="안"><inputCells r="A1" val="2"/></scenario></scenarios>' }]);
    await assert.rejects(edit(sc, [set()]), /시나리오/);
  });

  test("앞의 '로 글자로 고정한 칸(quotePrefix)은 그대로 글자, 날짜의 소수 초도 그대로", async () => {
    const src = await book([{ name: '자료', data: row(1, str('A1', '=1+1', 6), num('B1', '45000.123456789012', 3), num('C1', '45000.5', 3)) }],
      { styles: styles({ xf: '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" quotePrefix="1"/>' }) });
    const out = await edit(src, [{ op: 'insert_rows', sheet: 1, at: 1 }]);
    const xml = await sheet(out);
    const s = Number(/<c r="A2" s="(\d+)"/.exec(xml)?.[1]);
    const xfs = [.../<cellXfs[\s\S]*?<\/cellXfs>/.exec(await zipPart(out, 'xl/styles.xml'))[0].matchAll(/<xf\b[^>]*>/g)].map((m) => m[0]);
    assert.match(xfs[s], /quotePrefix="1"/);
    assert.match(xml, /<c r="B2"[^>]*><v>45000\.12345678901\d*<\/v>/);
    assert.match(xml, /<c r="C2"[^>]*><v>45000\.5<\/v>/);
  });
});

describe('입력 제한', () => {
  const dvs = async (out, n = 1) => [...(await sheet(out, n)).matchAll(/<dataValidation\b[^>]*?sqref="([^"]*)"[^>]*>([\s\S]*?)<\/dataValidation>/g)]
    .map((m) => [m[1], ...[...m[2].matchAll(/<formula\d>([\s\S]*?)<\/formula\d>/g)].map((f) => f[1])]);
  const make = () => book([
    { name: '자료', data: row(1, str('A1', '이름')), after: '<dataValidations count="2"><dataValidation type="list" allowBlank="1" showErrorMessage="1" errorTitle="틀림" sqref="C2:C100 E2"><formula1>목록!$A$2:$A$5</formula1></dataValidation>'
      + '<dataValidation type="date" operator="greaterThan" sqref="D2:D9"><formula1>TODAY()</formula1></dataValidation></dataValidations>' },
    { name: '목록', data: row(1, str('A1', '항목')) },
  ]);

  test('다른 시트의 행을 넣고 시트 이름을 바꾸면 목록 범위도 따라감, 날짜 수식 제한도 그대로', async () => {
    const out = await edit(await make(), [{ op: 'insert_rows', sheet: '목록', at: 1 }, { op: 'rename_sheet', sheet: '목록', name: '새 목록' }]);
    assert.deepEqual(await dvs(out), [['C2:C100 E2', "'새 목록'!$A$3:$A$6"], ['D2:D9', 'TODAY()']]);
    assert.match(await sheet(out), /errorTitle="틀림"/);
  });

  test('범위가 겹치지 않고, 행을 넣으면 범위 하나가 늘어남', async () => {
    assert.deepEqual(await dvs(await edit(await make(), [{ op: 'insert_rows', sheet: 1, at: 10 }])), [['C2:C101 E2', '목록!$A$2:$A$5'], ['D2:D9', 'TODAY()']]);
    const out = await edit(await make(), [{ op: 'data_validation', sheet: 1, range: 'C5:C6', list: ['예', '아니오'] }]);
    assert.deepEqual(await dvs(out), [['C2:C4 C7:C100 E2', '목록!$A$2:$A$5'], ['D2:D9', 'TODAY()'], ['C5:C6', '"예,아니오"']]);
  });

  test('열 전체 제한이 있어도 빠르게 고침', async () => {
    const src = await book([{ name: '자료', data: row(1, str('A1', '이름')), after: '<dataValidations count="1"><dataValidation type="whole" operator="greaterThan" sqref="B1:D1048576"><formula1>0</formula1></dataValidation></dataValidations>' }]);
    const t = Date.now();
    const out = await edit(src, [{ op: 'data_validation', sheet: 1, range: 'C2:C9', type: 'whole', min: 1 }, { op: 'insert_rows', sheet: 1, at: 3 }]);
    assert.ok(Date.now() - t < 5000, `${Date.now() - t}ms`);
    assert.deepEqual((await dvs(out)).map((d) => d[0]), ['B1:D1 B2:B10 D2:D10 B11:D1048576', 'C2:C10']);
    assert.equal((await excelInspect(out, { engine: 'file' })).sheets[0].validations, 2);
  });
});

describe('필터·표', () => {
  const af = '<autoFilter ref="A1:C5"><filterColumn colId="1"><filters><filter val="2"/></filters></filterColumn></autoFilter>';
  const data = row(1, str('A1', '가'), str('B1', '나'), str('C1', '다')) + '<row r="2" hidden="1"><c r="A2"><v>1</v></c><c r="B2"><v>1</v></c></row>' + row(3, num('A3', 2), num('B3', 2)) + row(5, num('A5', 2), num('B5', 2));

  test('행·열을 넣어도 필터 조건이 남고, 조건 열을 지우면 숨긴 행이 보임', async () => {
    const make = () => book([{ name: '자료', data, after: af }]);
    assert.match(await sheet(await edit(await make(), [{ op: 'insert_rows', sheet: 1, at: 4 }])), /<autoFilter ref="A1:C6"><filterColumn colId="1"><filters><filter val="2"\/>/);
    assert.match(await sheet(await edit(await make(), [{ op: 'insert_columns', sheet: 1, at: 'B' }])), /<autoFilter ref="A1:D5"><filterColumn colId="2">/);
    const gone = await sheet(await edit(await make(), [{ op: 'delete_columns', sheet: 1, at: 'B' }]));
    assert.match(gone, /<autoFilter ref="A1:B5"\/>/);
    assert.doesNotMatch(gone, /<row r="2"[^>]*hidden="1"/);
  });

  test('표의 필터 조건도 남음, 스타일 정보가 없는 표도 고침', async () => {
    const src = await book([{ name: '자료', data, tables: [table(1, '표1', 'A1:C5', ['가', '나', '다'], { style: '', filter: '<filterColumn colId="1"><filters><filter val="2"/></filters></filterColumn>' })] }]);
    const out = await edit(src, [{ op: 'insert_rows', sheet: 1, at: 4 }]);
    const xml = await zipPart(out, (await zipPart(out)).find((n) => /^xl\/tables\//.test(n)));
    assert.match(xml, /ref="A1:C6"[\s\S]*<autoFilter ref="A1:C6"><filterColumn colId="1"><filters><filter val="2"\/>/);
    assert.doesNotMatch(xml, /tableStyleInfo/);
  });
});

describe('표 머리글과 구조적 참조', () => {
  const make = (cols = ['지점', '금액', '비고']) => book([
    { name: '자료', data: row(1, ...cols.map((c, i) => str(`${'ABC'[i]}1`, c))) + row(2, str('A2', '서울'), num('B2', 10)) + row(3, str('A3', '부산'), num('B3', 20)), tables: [table(1, '표1', 'A1:C3', cols.map((c) => c.replace(/\n/g, '_x000a_')))] },
    { name: '합', data: row(1, fml('A1', 'SUM(표1[금액])')) },
  ], { names: '<definedName name="총액">SUM(표1[금액])</definedName>' });
  const tableXml = async (out) => zipPart(out, (await zipPart(out)).find((n) => /^xl\/tables\//.test(n)));

  test('머리글을 바꾸거나 열·표를 지우면 그 열을 가리키던 수식·이름도 따라감', async () => {
    const ren = await edit(await make(), [set({ B1: '매출액' })]);
    assert.match(await sheet(ren, 2), /<f>SUM\(표1\[매출액\]\)<\/f>/);
    assert.match(await zipPart(ren, 'xl/workbook.xml'), /name="총액">SUM\(표1\[매출액\]\)</);
    // 같은 작업 목록 안에서 새 이름으로 쓴 수식은 그대로
    const swap = await edit(await make(), [set({ A1: '금액', B1: '지점' }), { op: 'set_cells', sheet: 2, cells: { B1: '=COUNTA(표1[지점])' } }]);
    assert.match(await sheet(swap, 2), /SUM\(표1\[지점\]\)[\s\S]*COUNTA\(표1\[지점\]\)/);
    assert.match(await sheet(await edit(await make(), [{ op: 'delete_columns', sheet: 1, at: 'B' }]), 2), /<f>SUM\(#REF!\)<\/f>/);
    assert.match(await sheet(await edit(await make(), [{ op: 'delete_rows', sheet: 1, at: 1, count: 3 }]), 2), /<f>SUM\(#REF!\)<\/f>/);
  });

  test('머리글의 앞뒤 빈칸·줄바꿈이 칸과 똑같이 저장됨 (다르면 Excel이 파일을 고친다)', async () => {
    const src = await make(['지점', ' 금액\n(원) ', '비고']);
    const out = await edit(src, [set({ Z9: 1, C1: 2024 })]);
    const xml = await tableXml(out);
    assert.match(xml, /name=" 금액_x000a_\(원\) "/);
    assert.match(xml, /name="2024"/);
    assert.match(await sheet(out), /<c r="C1"[^>]*t="s"/, '머리글 칸은 글자');
  });
});

describe('여러 시트에 걸친 참조', () => {
  test('시트를 바꾸거나 지워도 1월:3월 참조와 시트 이름이 맞음', async () => {
    const src = await book(['1월', '2월', '3월', '합'].map((name, i) => ({ name, data: row(1, i === 3 ? fml('A1', "SUM('1월:3월'!B5)") : num('A1', i)) })));
    const f = async (ops) => /<f>([^<]*)<\/f>/.exec(await sheet(await edit(src, ops), 4) ?? await sheet(await edit(src, ops), 3))[1].replace(/&apos;/g, "'");
    assert.equal(await f([{ op: 'rename_sheet', sheet: '1월', name: '일월' }]), "SUM('일월:3월'!B5)");
    assert.equal(await f([{ op: 'delete_sheet', sheet: '3월' }]), "SUM('1월:2월'!B5)");
  });
});
