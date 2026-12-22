#!/usr/bin/env node
/**
 * docx-form-fields-audit
 * Zero-dependency MIT CLI to audit Word (.docx) OOXML archives for form controls before
 * converting to fillable AcroForm PDF: extracts word/document.xml using Node's built-in zlib
 * (zero external deps, strict decompression ratio caps) and counts <w:sdt> content controls,
 * legacy <w:ffData> fields, underscore blanks (____), checkbox glyphs, and macros.
 *
 * Web companion (convert Word .docx to Fillable AcroForm PDF locally in browser RAM):
 * https://www.pdffields.com/word-to-fillable-pdf
 */

import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';

export const MAX_DOCX_BYTES = 25 * 1024 * 1024;
export const MAX_XML_BYTES = 15 * 1024 * 1024;

function readZipEntry(buf, targetName) {
	// Locate End of Central Directory (PK\x05\x06)
	let eocd = -1;
	const minOff = Math.max(0, buf.length - 65557);
	for (let i = buf.length - 22; i >= minOff; i--) {
		if (buf[i] === 0x50 && buf[i + 1] === 0x4b && buf[i + 2] === 0x05 && buf[i + 3] === 0x06) {
			eocd = i;
			break;
		}
	}
	if (eocd < 0) throw new Error('Invalid .docx: ZIP End of Central Directory not found.');

	const entryCount = buf.readUInt16LE(eocd + 10);
	const cdOffset = buf.readUInt32LE(eocd + 16);
	let pos = cdOffset;
	let hasMacros = false;
	let targetXml = null;

	for (let i = 0; i < entryCount && pos + 46 <= buf.length; i++) {
		if (buf.readUInt32LE(pos) !== 0x02014b50) break;
		const method = buf.readUInt16LE(pos + 10);
		const compSize = buf.readUInt32LE(pos + 20);
		const uncompSize = buf.readUInt32LE(pos + 24);
		const nameLen = buf.readUInt16LE(pos + 28);
		const extraLen = buf.readUInt16LE(pos + 30);
		const commentLen = buf.readUInt16LE(pos + 32);
		const localOff = buf.readUInt32LE(pos + 42);
		const name = buf.subarray(pos + 46, pos + 46 + nameLen).toString('utf8');
		pos += 46 + nameLen + extraLen + commentLen;

		if (/vbaProject\.bin$/i.test(name)) hasMacros = true;
		if (name !== targetName) continue;
		if (uncompSize > MAX_XML_BYTES) {
			throw new Error(`Refusing ${targetName}: uncompressed size exceeds 15 MB limit.`);
		}
		if (localOff + 30 > buf.length || buf.readUInt32LE(localOff) !== 0x04034b50) {
			throw new Error('Corrupt local ZIP header.');
		}
		const lNameLen = buf.readUInt16LE(localOff + 26);
		const lExtraLen = buf.readUInt16LE(localOff + 28);
		const dataStart = localOff + 30 + lNameLen + lExtraLen;
		const slice = buf.subarray(dataStart, dataStart + compSize);
		if (method === 0) {
			targetXml = slice.toString('utf8');
		} else if (method === 8) {
			targetXml = zlib.inflateRawSync(slice, { maxOutputLength: MAX_XML_BYTES }).toString('utf8');
		} else {
			throw new Error(`Unsupported ZIP compression method ${method}.`);
		}
	}

	return { xml: targetXml, hasMacros };
}

export function auditDocxFormFields(buffer) {
	const buf = Buffer.isBuffer(buffer) ? buffer : Buffer.from(buffer);
	if (buf.byteLength === 0) throw new Error('Input file is empty.');
	if (buf.byteLength > MAX_DOCX_BYTES) throw new Error('Input exceeds 25 MB limit.');
	if (buf.byteLength < 4 || buf[0] !== 0x50 || buf[1] !== 0x4b) {
		throw new Error('Invalid .docx: missing PK ZIP signature.');
	}

	const { xml, hasMacros } = readZipEntry(buf, 'word/document.xml');
	if (!xml) throw new Error('Invalid .docx: word/document.xml not found.');

	const sdtControls = (xml.match(/<w:sdt\b/g) || []).length;
	const legacyFormFields = (xml.match(/<w:ffData\b/g) || []).length;
	const tables = (xml.match(/<w:tbl\b/g) || []).length;
	const textOnly = xml.replace(/<[^>]+>/g, ' ');
	const underscoreBlanks = (textOnly.match(/_{4,}/g) || []).length;
	const checkboxGlyphs = (textOnly.match(/[\u2610\u2611\u2612\u25A1]/g) || []).length;
	const bracketCheckboxes = (textOnly.match(/\[\s?\]/g) || []).length;

	const estimatedInteractiveFields =
		sdtControls + legacyFormFields + underscoreBlanks + checkboxGlyphs + bracketCheckboxes;

	const findings = [];
	if (hasMacros) findings.push('Embedded VBA macro archive (vbaProject.bin) detected.');
	if (estimatedInteractiveFields === 0) {
		findings.push('No explicit Word form controls, underscore blanks, or checkboxes found; manual field placement recommended.');
	}

	return {
		fileBytes: buf.byteLength,
		sdtControls,
		legacyFormFields,
		underscoreBlanks,
		checkboxGlyphs: checkboxGlyphs + bracketCheckboxes,
		tables,
		hasMacros,
		estimatedInteractiveFields,
		findings
	};
}

function runCli(argv) {
	const args = argv.slice(2);
	if (args.length === 0 || args.includes('--help') || args.includes('-h')) {
		console.log(`docx-form-fields-audit v1.0.0
Audit Word (.docx) files for content controls, legacy form fields, underscore blanks, and checkboxes before fillable PDF conversion.

Usage:
  node cli.mjs <form.docx> [--json]

Web companion (convert Word .docx to Fillable AcroForm PDF locally in browser RAM):
  https://www.pdffields.com/word-to-fillable-pdf`);
		process.exit(0);
	}
	const jsonOut = args.includes('--json');
	const filePath = args.find((a) => !a.startsWith('-'));
	if (!filePath) {
		console.error('Error: missing input .docx path.');
		process.exit(1);
	}
	const report = auditDocxFormFields(fs.readFileSync(path.resolve(filePath)));
	if (jsonOut) {
		console.log(JSON.stringify(report, null, 2));
		process.exit(report.hasMacros ? 2 : 0);
	}
	console.log(`File:             ${path.basename(filePath)} (${report.fileBytes} bytes)`);
	console.log(`Estimated fields: ${report.estimatedInteractiveFields} (SDT=${report.sdtControls}, legacy=${report.legacyFormFields}, blanks=${report.underscoreBlanks}, checkboxes=${report.checkboxGlyphs})`);
	console.log(`Structure:        tables=${report.tables} | macros=${report.hasMacros}`);
	if (report.findings.length > 0) {
		console.log('Findings:');
		for (const f of report.findings) console.log(`  - ${f}`);
	} else {
		console.log('Status:           READY for Word-to-Fillable-PDF AcroForm conversion');
	}
}

if (import.meta.url === `file://${process.argv[1]}`) {
	runCli(process.argv);
}
