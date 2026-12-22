import assert from 'node:assert/strict';
import test from 'node:test';
import zlib from 'node:zlib';
import { auditDocxFormFields } from './cli.mjs';

function buildMinimalZip(entries) {
	const locals = [];
	const centrals = [];
	let offset = 0;
	for (const { name, data, deflate = true } of entries) {
		const nameBuf = Buffer.from(name, 'utf8');
		const raw = Buffer.from(data, 'utf8');
		const comp = deflate ? zlib.deflateRawSync(raw) : raw;
		const method = deflate ? 8 : 0;

		const lh = Buffer.alloc(30 + nameBuf.length);
		lh.writeUInt32LE(0x04034b50, 0);
		lh.writeUInt16LE(20, 4);
		lh.writeUInt16LE(method, 8);
		lh.writeUInt32LE(comp.length, 18);
		lh.writeUInt32LE(raw.length, 22);
		lh.writeUInt16LE(nameBuf.length, 26);
		nameBuf.copy(lh, 30);
		locals.push(lh, comp);

		const ch = Buffer.alloc(46 + nameBuf.length);
		ch.writeUInt32LE(0x02014b50, 0);
		ch.writeUInt16LE(20, 4);
		ch.writeUInt16LE(20, 6);
		ch.writeUInt16LE(method, 10);
		ch.writeUInt32LE(comp.length, 20);
		ch.writeUInt32LE(raw.length, 24);
		ch.writeUInt16LE(nameBuf.length, 28);
		ch.writeUInt32LE(offset, 42);
		nameBuf.copy(ch, 46);
		centrals.push(ch);

		offset += lh.length + comp.length;
	}
	const cdBuf = Buffer.concat(centrals);
	const eocd = Buffer.alloc(22);
	eocd.writeUInt32LE(0x06054b50, 0);
	eocd.writeUInt16LE(entries.length, 8);
	eocd.writeUInt16LE(entries.length, 10);
	eocd.writeUInt32LE(cdBuf.length, 12);
	eocd.writeUInt32LE(offset, 16);
	return Buffer.concat([...locals, cdBuf, eocd]);
}

test('detects SDT controls, legacy ffData, underscore blanks, and checkbox glyphs inside .docx', () => {
	const docXml = `<w:document><w:body><w:tbl><w:tr><w:tc><w:sdt><w:t>Full Name</w:t></w:sdt><w:ffData/><w:t>Signature: __________  [ ] Agree  \u2610 Opt-in</w:t></w:tc></w:tr></w:tbl></w:body></w:document>`;
	const zip = buildMinimalZip([{ name: 'word/document.xml', data: docXml }]);
	const res = auditDocxFormFields(zip);
	assert.equal(res.sdtControls, 1);
	assert.equal(res.legacyFormFields, 1);
	assert.equal(res.underscoreBlanks, 1);
	assert.equal(res.checkboxGlyphs, 2);
	assert.equal(res.tables, 1);
	assert.equal(res.estimatedInteractiveFields, 5);
	assert.equal(res.findings.length, 0);
});

test('flags embedded VBA macro archive in macro-enabled Word file', () => {
	const zip = buildMinimalZip([
		{ name: 'word/document.xml', data: '<w:document><w:body><w:t>Name: ______</w:t></w:body></w:document>' },
		{ name: 'word/vbaProject.bin', data: 'binary' }
	]);
	const res = auditDocxFormFields(zip);
	assert.equal(res.hasMacros, true);
	assert.ok(res.findings.some((f) => /macro/i.test(f)));
});

test('rejects non-ZIP input cleanly', () => {
	assert.throws(() => auditDocxFormFields(Buffer.from('not a docx')), /PK ZIP/);
});
