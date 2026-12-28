import test from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import '../public/files.js';
import { userContent } from '../src/agent.js';

const JSZip = createRequire(import.meta.url)('jszip');
const { readFile } = globalThis.files;
const read = (name, content) => readFile(new File([content], name), async () => JSZip);
async function office(parts) {
  const zip = new JSZip();
  for (const [path, xml] of Object.entries(parts)) zip.file(path, xml);
  return zip.generateAsync({ type: 'uint8array' });
}

test('Word: paragraphs, split words, tabs, tables and comments, without deleted text', async () => {
  const r = await read('Plan.DOCX', await office({
    'word/document.xml': `<w:document><w:body><w:p w:rsidR="1"><w:pPr><w:tabs><w:tab w:val="left"/></w:tabs></w:pPr><w:r><w:t>Kế </w:t></w:r><w:r><w:t xml:space="preserve">hoạch &amp; &#x201C;A&#8221;</w:t></w:r></w:p>
      <w:p><w:del><w:r><w:delText>old</w:delText></w:r></w:del><w:r><w:t>new</w:t><w:tab/><w:t>x</w:t></w:r></w:p>
      <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Q1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>100</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p/></w:tc><w:tc><w:p><w:r><w:t>200</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>`,
    'word/comments.xml': '<w:comments><w:comment><w:p><w:r><w:t>Check this</w:t></w:r></w:p></w:comment></w:comments>',
  }));
  assert.equal(r.kind, 'text');
  assert.equal(r.name, 'Plan.DOCX');
  const text = r.data.split('\n').slice(1).join('\n');
  assert.match(text, /^Kế hoạch & “A”\nnew\tx\nQ1\t100\n\t200\n\n\[Comments\]\nCheck this$/);
});

test('Excel: sheet names, gaps, shared strings, booleans and formula results', async () => {
  const r = await read('a.xlsx', await office({
    'xl/workbook.xml': '<workbook><sheets><sheet name="R&amp;D" sheetId="1" r:id="rId9"/><sheet name="Two" sheetId="2" r:id="rId2"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Target="worksheets/sheet7.xml" Id="rId9"/><Relationship Id="rId2" Target="/xl/worksheets/sheet1.xml"/></Relationships>',
    'xl/sharedStrings.xml': '<sst><si><t>Name</t></si><si><r><t>Bold</t></r><r><t xml:space="preserve"> text</t></r><rPh><t>no</t></rPh></si></sst>',
    'xl/worksheets/sheet7.xml': '<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="s"><v>1</v></c></row><row r="2"/><row r="3"><c r="A3"><f>1+1</f><v>2</v></c><c r="B3" s="4"/><c r="AB3" t="b"><v>1</v></c></row></sheetData></worksheet>',
    'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>inline</t></is></c></row></sheetData></worksheet>',
  }));
  assert.match(r.data, new RegExp(`\\[Sheet R&D\\]\\nName\\t\\tBold text\\n\\n2${'\\t'.repeat(27)}TRUE\\n\\n\\[Sheet Two\\]\\ninline$`));
});

test('PowerPoint: slides in deck order, with notes', async () => {
  const p = (t) => `<a:p><a:r><a:t>${t}</a:t></a:r></a:p>`;
  const r = await read('a.pptx', await office({
    'ppt/presentation.xml': '<p:presentation><p:sldIdLst><p:sldId id="300" r:id="rId5"/><p:sldId id="256" r:id="rId2"/></p:sldIdLst></p:presentation>',
    'ppt/_rels/presentation.xml.rels': '<Relationships><Relationship Id="rId2" Target="slides/slide1.xml"/><Relationship Id="rId5" Target="slides/slide2.xml"/></Relationships>',
    'ppt/slides/slide1.xml': `<p:sld>${p('Second')}</p:sld>`,
    'ppt/slides/slide2.xml': `<p:sld>${p('First')}${p('point')}</p:sld>`,
    'ppt/slides/_rels/slide2.xml.rels': '<Relationships><Relationship Id="rId1" Target="../notesSlides/notesSlide4.xml"/></Relationships>',
    'ppt/notesSlides/notesSlide4.xml': `<p:notes>${p('Say hello')}${p('1')}</p:notes>`,
  }));
  assert.match(r.data, /\[Slide 1\]\nFirst\npoint\n\n\[Notes of slide 1\]\nSay hello\n\n\[Slide 2\]\nSecond$/);
});

test('text files keep their characters, also when saved as UTF-16', async () => {
  assert.equal((await read('a.csv', 'Tháng,Số\nT1,5\n')).data, 'Tháng,Số\nT1,5');
  assert.equal((await read('a.txt', Buffer.from('\ufeffTiếng Việt', 'utf16le'))).data, 'Tiếng Việt');
  const long = await read('a.txt', 'x'.repeat(200001));
  assert.match(long.data, /\[cut: 200001 characters in total\]$/);
});

test('files that cannot be read say what to do', async () => {
  await assert.rejects(read('old.doc', 'x'), /Save it as docx/);
  await assert.rejects(read('a.zip', 'x'), /Cannot read a\.zip/);
  await assert.rejects(read('a.docx', 'not a zip'), /damaged or protected/);
  await assert.rejects(read('a.docx', await office({ 'word/document.xml': '<w:document/>' })), /no text to read/);
  await assert.rejects(read('a.pdf', 'hello'), /is not a PDF/);
  await assert.rejects(read('a.txt', ''), /is empty/);
});

test('Claude gets the files before the message, each with its name', () => {
  assert.deepEqual(userContent('hi', [
    { kind: 'text', name: 'a.csv', data: 'x,y' },
    { kind: 'pdf', name: 'b.pdf', data: 'AAAA' },
    { kind: 'image', name: 'c.png', mediaType: 'image/png', data: 'BBBB' },
  ]), [
    { type: 'text', text: '<attached_file name="a.csv">\nx,y\n</attached_file>' },
    { type: 'text', text: 'Attached PDF: b.pdf' },
    { type: 'document', source: { type: 'base64', media_type: 'application/pdf', data: 'AAAA' } },
    { type: 'text', text: 'Attached picture: c.png' },
    { type: 'image', source: { type: 'base64', media_type: 'image/png', data: 'BBBB' } },
    { type: 'text', text: 'hi' },
  ]);
});
