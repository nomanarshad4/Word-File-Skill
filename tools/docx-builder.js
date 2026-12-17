/**
 * Word Document (.docx) Builder — Zero-Dependency OpenXML Generator
 * =================================================================
 * Builds complete, self-contained Microsoft Word (.docx) OpenXML folders
 * without needing external libraries or pre-made template files.
 *
 * Formatting guarantees (Universal Master Layout Standard):
 *   - Pure black (#000000) Times New Roman font on every run
 *   - Zero-table centered cover page with university logo & metadata
 *   - Clean typography hierarchy: 18pt banners, 16pt main headings,
 *     14pt task subheadings, 12pt theory subheadings & justified body text
 *   - Borderless tables with subtle header/zebra shading and no split rows
 *   - Automatic PNG dimension reading for crisp, non-distorted images
 *   - Built-in constraint checks (zero dashes, zero borders, zero headers/footers)
 *
 * Quick usage example:
 *   const { createDocumentBuilder } = require('./tools/docx-builder');
 *   const doc = createDocumentBuilder();
 *   doc.addCoverPage({
 *     university: 'NASTP INSTITUTE OF INFORMATION TECHNOLOGY',
 *     degree: 'BS COMPUTER SCIENCE',
 *     logoPath: './assets/logo.jpeg',
 *     submittedTo: 'Instructor Name',
 *     submittedBy: 'Student Name',
 *     rollNo: 'F2025CS006',
 *     subject: 'Data Structures and Algorithms Lab',
 *     date: '15/12/2026'
 *   });
 *   doc.addPartBanner('LAB REPORT');
 *   doc.addMainHeading('1. Objectives');
 *   doc.addObjective(1, 'Core Goal', 'Learn how the algorithm works step by step.');
 *   doc.writePackage('./build_pkg');
 *   // Then package with: powershell -ExecutionPolicy Bypass -File tools/pack-docx.ps1 -SourceDir build_pkg -TargetDocx Report.docx
 */

const fs = require('fs');
const path = require('path');

// Word measures images in EMUs (English Metric Units): 1 inch = 914,400 EMUs.
const EMU_PER_INCH = 914400;

// Matches regular hyphens, Unicode dashes (en/em dash), and minus signs.
const DASH_PATTERN = /[-\u2010-\u2015\u2212\uFE58\uFE63\uFF0D]/g;

/**
 * Escapes special XML characters so user text never breaks Word's XML parser.
 */
function escapeXml(value) {
    if (value === null || value === undefined) return '';
    return String(value).replace(/[<>&'"]/g, (char) => {
        switch (char) {
            case '<': return '&lt;';
            case '>': return '&gt;';
            case '&': return '&amp;';
            case '\'': return '&apos;';
            case '"': return '&quot;';
            default: return char;
        }
    });
}

/**
 * Converts inches into OpenXML EMUs (English Metric Units).
 */
function inchesToEmu(inches) {
    return Math.round(inches * EMU_PER_INCH);
}

/**
 * Reads the pixel width and height directly from a PNG file's binary header.
 * Falls back to 880x500 if the file is not a PNG (e.g., JPEG logo).
 */
function readPngSize(filePath) {
    const buffer = fs.readFileSync(filePath);
    const isPng = buffer.length > 24 && buffer.toString('ascii', 1, 4) === 'PNG';
    if (isPng) {
        return {
            width: buffer.readUInt32BE(16),
            height: buffer.readUInt32BE(20)
        };
    }
    return { width: 880, height: 500 };
}

/**
 * Calculates scaled image dimensions in EMUs while preserving aspect ratio
 * and capping the height so tall screenshots never overflow a Word page.
 */
function fitImageSize(filePath, targetWidthInches = 5.1, maxHeightInches = 4.2) {
    const { width, height } = readPngSize(filePath);
    const maxHeightEmu = inchesToEmu(maxHeightInches);

    let cx = inchesToEmu(targetWidthInches);
    let cy = Math.round(cx * (height / width));

    if (cy > maxHeightEmu) {
        cy = maxHeightEmu;
        cx = Math.round(cy * (width / height));
    }

    return { cx, cy };
}

/**
 * Creates a single styled text run (<w:r>) in pure black Times New Roman.
 * Note: Word stores font sizes in half-points, so 12pt becomes w:val="24".
 */
function textRun(text, options = {}) {
    const fontSizeHalfPt = (options.size || 12) * 2;
    const boldXml = options.bold ? '<w:b/><w:bCs/>' : '';
    const italicXml = options.italic ? '<w:i/><w:iCs/>' : '';
    const underlineXml = options.underline ? '<w:u w:val="single"/>' : '';

    return (
        `<w:r>` +
        `<w:rPr>` +
        `<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>` +
        `${boldXml}${italicXml}${underlineXml}` +
        `<w:sz w:val="${fontSizeHalfPt}"/><w:szCs w:val="${fontSizeHalfPt}"/>` +
        `<w:color w:val="000000"/>` +
        `</w:rPr>` +
        `<w:t xml:space="preserve">${escapeXml(text)}</w:t>` +
        `</w:r>`
    );
}

/**
 * Creates an inline line break (<w:br/>) inside a paragraph (used on the cover page).
 */
function lineBreakRun(size = 18) {
    const fontSizeHalfPt = size * 2;
    return (
        `<w:r>` +
        `<w:rPr>` +
        `<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>` +
        `<w:sz w:val="${fontSizeHalfPt}"/><w:szCs w:val="${fontSizeHalfPt}"/>` +
        `</w:rPr>` +
        `<w:br/>` +
        `</w:r>`
    );
}

/**
 * Wraps one or more text runs inside a Word paragraph (<w:p>) with single spacing.
 * Note: line="240" represents exact 1.0x single line spacing in OpenXML.
 */
function paragraph(runsXml, options = {}) {
    const alignXml = options.align ? `<w:jc w:val="${options.align}"/>` : '';
    const before = options.before !== undefined ? options.before : 0;
    const after = options.after !== undefined ? options.after : 35;
    const line = options.line !== undefined ? options.line : 240;
    const keepNextXml = options.keepNext ? '<w:keepNext/>' : '';

    return (
        `<w:p>` +
        `<w:pPr>` +
        `<w:spacing w:before="${before}" w:after="${after}" w:line="${line}" w:lineRule="auto"/>` +
        `${keepNextXml}${alignXml}` +
        `</w:pPr>` +
        `${runsXml}` +
        `</w:p>`
    );
}

/**
 * Validates the generated word/document.xml against strict layout constraints.
 * Throws a clear error listing any violations before the file is saved.
 */
function validateDocumentXml(fullDocumentXml, rules = {}) {
    const checkDashes = rules.checkDashes !== false;
    const checkCommas = rules.checkCommas === true;
    const checkUnderlines = rules.checkUnderlines === true;

    const textNodes = fullDocumentXml.match(/<w:t[^>]*>([\s\S]*?)<\/w:t>/g) || [];
    let dashCount = 0;
    let commaCount = 0;

    for (const node of textNodes) {
        const plainText = node.replace(/<[^>]+>/g, '');

        if (checkDashes) {
            const dashes = plainText.match(DASH_PATTERN);
            if (dashes) {
                console.error(`  [ERROR] Dash found in text: "${plainText}"`);
                dashCount += dashes.length;
            }
        }

        if (checkCommas) {
            const commas = plainText.match(/,/g);
            if (commas) {
                console.error(`  [ERROR] Comma found in text: "${plainText}"`);
                commaCount += commas.length;
            }
        }
    }

    if (checkDashes && dashCount > 0) {
        throw new Error(`Validation failed: found ${dashCount} dash character(s) in document text.`);
    }
    if (checkCommas && commaCount > 0) {
        throw new Error(`Validation failed: found ${commaCount} comma character(s) in document text.`);
    }
    if (checkUnderlines && fullDocumentXml.includes('<w:u ')) {
        throw new Error('Validation failed: document contains underlines while zero-underline mode is enabled.');
    }
    if (fullDocumentXml.includes('<w:headerReference') || fullDocumentXml.includes('<w:footerReference')) {
        throw new Error('Validation failed: document must not contain headers or footers.');
    }
    if (fullDocumentXml.includes('<w:pgBorders') || fullDocumentXml.includes('<w:pBdr')) {
        throw new Error('Validation failed: document must not contain page or paragraph borders.');
    }

    console.log('Validation passed: 0 dashes, 0 headers/footers, 0 borders.');
}

/**
 * Creates a clean, stateful Word document builder instance.
 *
 * Options:
 *   - underlineHeadings (default: true) — set false for strict zero-underline assignments
 *   - marginInches      (default: 0.75) — uniform page margins on all 4 sides
 */
function createDocumentBuilder(options = {}) {
    const underlineHeadings = options.underlineHeadings !== false;
    const marginTwips = Math.round((options.marginInches || 0.75) * 1440);

    const bodyParts = [];
    const registeredMedia = [];
    let nextDrawingId = 1;

    /**
     * Registers an image file so it will be copied into word/media/ and linked in document.xml.rels.
     */
    function registerMedia(sourcePath, archiveFileName) {
        const resolved = path.resolve(sourcePath);
        if (!fs.existsSync(resolved)) {
            throw new Error(`Image file not found: ${resolved}`);
        }
        const fileName = archiveFileName || `media_${registeredMedia.length + 1}${path.extname(resolved).toLowerCase()}`;
        // rId1..rId4 are reserved for styles, settings, webSettings, and fontTable.
        const rId = `rId${5 + registeredMedia.length}`;
        const entry = { rId, sourcePath: resolved, fileName };
        registeredMedia.push(entry);
        return entry;
    }

    /**
     * Builds the OpenXML inline drawing paragraph for a registered image.
     */
    function buildDrawingParagraph(rId, cx, cy, pictureName) {
        const id = nextDrawingId++;
        const safeName = escapeXml(pictureName);

        return (
            `<w:p>` +
            `<w:pPr><w:spacing w:before="30" w:after="30" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr>` +
            `<w:r><w:noProof/><w:drawing>` +
            `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
            `<wp:extent cx="${cx}" cy="${cy}"/>` +
            `<wp:docPr id="${id}" name="${safeName}"/>` +
            `<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
            `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
            `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
            `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
            `<pic:nvPicPr><pic:cNvPr id="${id}" name="${safeName}"/><pic:cNvPicPr><a:picLocks noChangeAspect="1" noChangeArrowheads="1"/></pic:cNvPicPr></pic:nvPicPr>` +
            `<pic:blipFill><a:blip r:embed="${rId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
            `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
            `</pic:pic></a:graphicData></a:graphic>` +
            `</wp:inline></w:drawing></w:r></w:p>`
        );
    }

    /**
     * Formats one Cover Page metadata line: underlined bold label + bold colon + regular value.
     */
    function coverFieldRuns(label, value) {
        return (
            textRun(label, { bold: true, size: 18, underline: underlineHeadings }) +
            textRun(': ', { bold: true, size: 18 }) +
            textRun(value, { size: 18 })
        );
    }

    const builder = {
        /**
         * Adds the standard zero-table, centered Cover Page (Page 1) followed by a hard page break.
         */
        addCoverPage(info) {
            const university = (info.university || 'NASTP INSTITUTE OF INFORMATION TECHNOLOGY').toUpperCase();
            const degree = (info.degree || 'BS COMPUTER SCIENCE').toUpperCase();

            bodyParts.push(paragraph(textRun(university, { bold: true, size: 18, underline: underlineHeadings }), {
                before: 240, after: 80, align: 'center'
            }));
            bodyParts.push(paragraph(textRun(degree, { bold: true, size: 18, underline: underlineHeadings }), {
                before: 40, after: 280, align: 'center'
            }));

            if (info.logoPath) {
                const logo = registerMedia(info.logoPath, 'logo' + path.extname(info.logoPath).toLowerCase());
                const logoSizeEmu = inchesToEmu(info.logoSizeInches || 2.75);
                bodyParts.push(buildDrawingParagraph(logo.rId, logoSizeEmu, logoSizeEmu, 'UniversityLogo'));
            }

            bodyParts.push(paragraph('', { before: 180, after: 60 }));
            bodyParts.push(paragraph(coverFieldRuns('Submitted To', info.submittedTo || 'Instructor Name'), {
                before: 80, after: 100, align: 'center'
            }));
            bodyParts.push(paragraph(coverFieldRuns('Submitted By', info.submittedBy || 'Student Name'), {
                before: 40, after: 100, align: 'center'
            }));

            const detailBlock =
                coverFieldRuns('Roll No', info.rollNo || 'Roll Number') +
                lineBreakRun(18) +
                coverFieldRuns('Subject', info.subject || 'Course Name') +
                lineBreakRun(18) +
                coverFieldRuns('Date', info.date || '01/01/2026');

            bodyParts.push(paragraph(detailBlock, {
                before: 40, after: 120, line: 320, align: 'center'
            }));
            builder.addPageBreak();
            return builder;
        },

        /** Centered 18pt bold underlined part banner (e.g., "LAB REPORT", "LAB TASKS"). */
        addPartBanner(title) {
            bodyParts.push(paragraph(textRun(title, { bold: true, size: 18, underline: underlineHeadings }), {
                before: 80, after: 40, align: 'center', keepNext: true
            }));
            return builder;
        },

        /** 16pt bold underlined main heading (e.g., "1. Objectives", "Class Task 1: ..."). */
        addMainHeading(title, centered = false) {
            bodyParts.push(paragraph(textRun(title, { bold: true, size: 16, underline: underlineHeadings }), {
                before: 80, after: 40, align: centered ? 'center' : 'left', keepNext: true
            }));
            return builder;
        },

        /** 14pt bold underlined task subheading (e.g., "Task Objective", "Code", "Output"). */
        addTaskSubHeading(title) {
            bodyParts.push(paragraph(textRun(title, { bold: true, size: 14, underline: underlineHeadings }), {
                before: 70, after: 30, align: 'left', keepNext: true
            }));
            return builder;
        },

        /** 12pt bold underlined theory subheading (e.g., "2.1 Core Concept"). */
        addTheorySubHeading(title) {
            bodyParts.push(paragraph(textRun(title, { bold: true, size: 12, underline: underlineHeadings }), {
                before: 70, after: 28, align: 'left', keepNext: true
            }));
            return builder;
        },

        /** Inserts one breathing-room spacer line between major structural sections. */
        addSpacer() {
            bodyParts.push(paragraph('', { before: 60, after: 25 }));
            return builder;
        },

        /** 12pt regular justified body paragraph. */
        addParagraph(text) {
            bodyParts.push(paragraph(textRun(text, { size: 12 }), {
                before: 0, after: 40, align: 'both'
            }));
            return builder;
        },

        /** Numbered objective item with an underlined bold label phrase. */
        addObjective(number, label, description) {
            const runs =
                textRun(`${number}. `, { bold: true, size: 12 }) +
                textRun(label, { bold: true, size: 12, underline: underlineHeadings }) +
                textRun(': ', { bold: true, size: 12 }) +
                textRun(description, { size: 12 });
            bodyParts.push(paragraph(runs, { before: 0, after: 28, align: 'both' }));
            return builder;
        },

        /** Numbered task step with a bold label (not underlined). */
        addStep(number, label, description) {
            const runs =
                textRun(`${number}. ${label}: `, { bold: true, size: 12 }) +
                textRun(description, { size: 12 });
            bodyParts.push(paragraph(runs, { before: 0, after: 28, align: 'both' }));
            return builder;
        },

        /** Numbered observation question and answer paragraph. */
        addQuestionAnswer(number, question, answer) {
            const runs =
                textRun(`${number}. ${question} `, { bold: true, size: 12 }) +
                textRun(answer, { size: 12 });
            bodyParts.push(paragraph(runs, { before: 0, after: 32, align: 'both' }));
            return builder;
        },

        /** Inserts a PNG or JPEG image centered on the page with automatic aspect-ratio scaling. */
        addPicture(sourcePath, opts = {}) {
            const media = registerMedia(sourcePath, opts.archiveFileName);
            const widthInches = opts.widthInches || 5.1;
            const maxHeightInches = opts.maxHeightInches || 4.2;
            const { cx, cy } = fitImageSize(media.sourcePath, widthInches, maxHeightInches);
            bodyParts.push(buildDrawingParagraph(media.rId, cx, cy, opts.name || media.fileName));
            return builder;
        },

        /**
         * Inserts a clean, borderless table (all edges set to w:val="none") with
         * light header shading, alternating row tint, and non-splitting rows.
         */
        addBorderlessTable(rows, columnWidthsTwips) {
            if (!rows || rows.length === 0) return builder;

            const colCount = rows[0].length;
            const defaultWidth = Math.floor(10080 / colCount); // 7.0 inches usable width = 10,080 twips
            const widths = columnWidthsTwips || Array(colCount).fill(defaultWidth);

            let xml =
                `<w:tbl>` +
                `<w:tblPr>` +
                `<w:tblW w:w="0" w:type="auto"/>` +
                `<w:jc w:val="center"/>` +
                `<w:tblLayout w:type="fixed"/>` +
                `<w:tblBorders>` +
                `<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>` +
                `<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>` +
                `</w:tblBorders>` +
                `</w:tblPr>` +
                `<w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`;

            rows.forEach((row, rowIndex) => {
                const isHeader = rowIndex === 0;
                xml += `<w:tr><w:trPr>${isHeader ? '<w:tblHeader/>' : ''}<w:cantSplit/></w:trPr>`;

                row.forEach((cellText, colIndex) => {
                    const width = widths[colIndex] || defaultWidth;
                    const shading = isHeader
                        ? '<w:shd w:val="clear" w:color="auto" w:fill="F4F6F9"/>'
                        : (rowIndex % 2 === 0 ? '<w:shd w:val="clear" w:color="auto" w:fill="FAFAFA"/>' : '');

                    const cellProps =
                        `<w:tcPr>` +
                        `<w:tcW w:w="${width}" w:type="dxa"/>` +
                        `${shading}` +
                        `<w:tcMar><w:top w:w="26" w:type="dxa"/><w:left w:w="50" w:type="dxa"/><w:bottom w:w="26" w:type="dxa"/><w:right w:w="50" w:type="dxa"/></w:tcMar>` +
                        `</w:tcPr>`;

                    const cellParagraph = paragraph(
                        textRun(cellText, { bold: isHeader, size: 12, underline: isHeader && underlineHeadings }),
                        { before: 0, after: 0, align: isHeader ? 'center' : 'left' }
                    );
                    xml += `<w:tc>${cellProps}${cellParagraph}</w:tc>`;
                });

                xml += `</w:tr>`;
            });

            xml += `</w:tbl>`;
            bodyParts.push(xml);
            return builder;
        },

        /** Inserts a hard page break. */
        addPageBreak() {
            bodyParts.push(
                `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>` +
                `<w:r><w:br w:type="page"/></w:r></w:p>`
            );
            return builder;
        },

        /**
         * Validates all layout constraints and writes the full OpenXML package folder
         * ready to be zipped into a .docx file by tools/pack-docx.ps1.
         */
        writePackage(packageDir, validationRules = {}) {
            const absPkgDir = path.resolve(packageDir);

            // US Letter (8.5 x 11 in = 12240 x 15840 twips), zero headers/footers, zero page borders.
            const sectionProperties =
                `<w:sectPr>` +
                `<w:pgSz w:w="12240" w:h="15840"/>` +
                `<w:pgMar w:top="${marginTwips}" w:right="${marginTwips}" w:bottom="${marginTwips}" w:left="${marginTwips}" w:header="0" w:footer="0" w:gutter="0"/>` +
                `<w:cols w:space="720"/><w:docGrid w:linePitch="360"/>` +
                `</w:sectPr>`;

            const fullDocumentXml =
                `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
                `<w:document xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" ` +
                `xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ` +
                `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
                `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
                `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ` +
                `xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ` +
                `mc:Ignorable="w14">` +
                `<w:body>${bodyParts.join('')}${sectionProperties}</w:body></w:document>`;

            // Stop immediately if any text or layout constraint is broken.
            validateDocumentXml(fullDocumentXml, {
                checkDashes: validationRules.checkDashes !== false,
                checkCommas: validationRules.checkCommas === true,
                checkUnderlines: validationRules.checkUnderlines === true || !underlineHeadings
            });

            // Recreate a clean package directory from scratch.
            if (fs.existsSync(absPkgDir)) {
                fs.rmSync(absPkgDir, { recursive: true, force: true });
            }
            fs.mkdirSync(path.join(absPkgDir, '_rels'), { recursive: true });
            fs.mkdirSync(path.join(absPkgDir, 'word', '_rels'), { recursive: true });
            fs.mkdirSync(path.join(absPkgDir, 'word', 'media'), { recursive: true });

            // Write required OpenXML scaffold files.
            fs.writeFileSync(path.join(absPkgDir, '[Content_Types].xml'),
`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
  <Override PartName="/word/webSettings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml"/>
  <Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>
</Types>`, 'utf8');

            fs.writeFileSync(path.join(absPkgDir, '_rels', '.rels'),
`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`, 'utf8');

            fs.writeFileSync(path.join(absPkgDir, 'word', 'styles.xml'),
`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>
        <w:color w:val="000000"/>
        <w:sz w:val="24"/>
        <w:szCs w:val="24"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
  </w:style>
</w:styles>`, 'utf8');

            fs.writeFileSync(path.join(absPkgDir, 'word', 'settings.xml'),
`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:zoom w:percent="100"/>
  <w:defaultTabStop w:val="720"/>
</w:settings>`, 'utf8');

            fs.writeFileSync(path.join(absPkgDir, 'word', 'webSettings.xml'),
`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:webSettings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>`, 'utf8');

            fs.writeFileSync(path.join(absPkgDir, 'word', 'fontTable.xml'),
`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:font w:name="Times New Roman">
    <w:charset w:val="00"/>
    <w:family w:val="roman"/>
    <w:pitch w:val="variable"/>
  </w:font>
</w:fonts>`, 'utf8');

            // Copy every registered image into word/media/ and link it in document.xml.rels.
            const relationshipLines = [
                '  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
                '  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>',
                '  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/webSettings" Target="webSettings.xml"/>',
                '  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>'
            ];

            for (const item of registeredMedia) {
                fs.copyFileSync(item.sourcePath, path.join(absPkgDir, 'word', 'media', item.fileName));
                relationshipLines.push(
                    `  <Relationship Id="${item.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${item.fileName}"/>`
                );
            }

            fs.writeFileSync(
                path.join(absPkgDir, 'word', '_rels', 'document.xml.rels'),
                `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
                `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n` +
                `${relationshipLines.join('\n')}\n</Relationships>`,
                'utf8'
            );

            fs.writeFileSync(path.join(absPkgDir, 'word', 'document.xml'), fullDocumentXml, 'utf8');

            console.log(`Prepared OpenXML package at: ${absPkgDir} (${registeredMedia.length} embedded media file(s))`);
            return { packageDir: absPkgDir, mediaCount: registeredMedia.length };
        }
    };

    return builder;
}

module.exports = {
    createDocumentBuilder,
    escapeXml,
    inchesToEmu,
    readPngSize,
    fitImageSize,
    textRun,
    lineBreakRun,
    paragraph,
    validateDocumentXml
};
