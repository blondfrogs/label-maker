// Step 3: building the PDF (label layout, fonts) and downloading it.

// Text is never made smaller than this (points), even on a tiny label
const SMALLEST_FONT_SIZE = 4;

// Draws one label. Returns false if the address has more lines than fit on
// the label even at the smallest text size, so some were left off.
function drawLabel(pdf, addressData, x, y, template, iconDataUrl, fontFamily = getSelectedFont()) {
    if (!addressData) return true;

    const formatted = formatAddressForLabel(addressData);
    const iconPosition = getIconPosition();
    const hasIcon = iconDataUrl && selectedIcon !== 'none';

    // Build all address lines
    const addressLines = [];
    addressLines.push({ text: formatted.fullname, isBold: true });

    if (formatted.address2SameLine && formatted.addressLine2) {
        addressLines.push({ text: formatted.addressLine1 + ' ' + formatted.addressLine2, isBold: false });
    } else {
        addressLines.push({ text: formatted.addressLine1, isBold: false });
        if (formatted.addressLine2) {
            addressLines.push({ text: formatted.addressLine2, isBold: false });
        }
    }

    // For UK/international: City and Postcode on separate lines per Royal Mail guidelines
    // For US: City, State ZIP on one line per USPS guidelines
    if (currentRegion === 'UK') {
        // UK format per Royal Mail:
        // - POST TOWN (uppercase) - county is optional but can be included
        // - POSTCODE (uppercase, on its own line)
        // - COUNTRY (uppercase, only if international)
        let cityLine = '';
        if (formatted.city) {
            cityLine = formatted.city.toUpperCase();
        }
        // Add county/region if provided (Royal Mail says optional but some prefer it)
        if (formatted.state) {
            cityLine += (cityLine ? ', ' : '') + formatted.state;
        }
        if (cityLine) {
            addressLines.push({ text: cityLine, isBold: false });
        }
        if (formatted.postalCode) {
            addressLines.push({ text: formatted.postalCode.toUpperCase(), isBold: false });
        }
        // Addresses loaded in the simple format have one combined "town and
        // postcode" value instead of separate parts
        if (!cityLine && !formatted.postalCode && formatted.location) {
            addressLines.push({ text: formatted.location, isBold: false });
        }
        // Only show country if it's NOT United Kingdom (for international mail TO UK)
        if (formatted.country &&
            formatted.country.toUpperCase() !== 'UNITED KINGDOM' &&
            formatted.country.toUpperCase() !== 'UK' &&
            formatted.country.toUpperCase() !== 'GB' &&
            formatted.country.toUpperCase() !== 'GREAT BRITAIN') {
            addressLines.push({ text: formatted.country.toUpperCase(), isBold: false });
        }
    } else {
        // US format per USPS: CITY, STATE ZIP on one line
        addressLines.push({ text: formatted.location, isBold: false });
    }

    // Filter out empty lines
    const filteredLines = addressLines.filter(line => line.text && line.text.trim());

    // Base font sizes based on label size
    let baseFontSize, minFontSize, lineSpacingRatio, startPadding;

    if (template.height <= 0.5) {
        baseFontSize = 7;
        minFontSize = 5;
        lineSpacingRatio = 1.15;
        startPadding = 0.06;
    } else if (template.height <= 1.0) {
        baseFontSize = 10;
        minFontSize = 7;
        lineSpacingRatio = 1.3;
        startPadding = 0.15;
    } else if (template.height <= 1.5) {
        baseFontSize = 11;
        minFontSize = 8;
        lineSpacingRatio = 1.3;
        startPadding = 0.2;
    } else {
        baseFontSize = 12;
        minFontSize = 9;
        lineSpacingRatio = 1.35;
        startPadding = 0.25;
    }

    // A label-printer label holds one address with room to spare, so use larger
    // text on the bigger ones (it still shrinks to fit if an address is long).
    if (template.roll) {
        if (template.height >= 5) {
            baseFontSize = 22;
            minFontSize = 12;
        } else if (template.height >= 2.9) {
            baseFontSize = 18;
            minFontSize = 10;
        } else if (template.height >= 2) {
            baseFontSize = 14;
        }
    }

    // The Text size choice scales the starting size (to the nearest half point)
    baseFontSize = Math.max(minFontSize, Math.round(baseFontSize * getTextSizeFactor() * 2) / 2);

    // Gap above and below the text (label printers cannot print right up to the edge)
    const padding = template.roll ? 0.12 : 0.06;
    // Gap at the left and right edges
    const sidePadding = LABEL_SIDE_PADDING;

    // Icon box: square for preset icons and emoji, the image's own shape for an upload
    const iconBox = hasIcon ? getIconBoxSize(template) : { width: 0, height: 0 };
    const iconW = iconBox.width;
    const iconH = iconBox.height;
    // Gap between icon and text (kept in preview pixels, 96 per inch)
    const iconPadding = hasIcon ? (iconTextPadding / PREVIEW_SCALE) : 0;

    // Adjust text area for icon
    let textStartX, textMaxWidth, iconX, iconY;

    // Track if we need to adjust vertical start for centered icon
    let textStartY = null;

    if (hasIcon && useCustomIconPosition) {
        // Custom position - icon placed at user-specified location
        iconX = x + (iconPosX * template.width) - (iconW / 2);
        iconY = y + (iconPosY * template.height) - (iconH / 2);

        // Constrain to label bounds
        iconX = Math.max(x + sidePadding, Math.min(x + template.width - sidePadding - iconW, iconX));
        iconY = Math.max(y + padding, Math.min(y + template.height - padding - iconH, iconY));

        // Determine if icon is on left or right half to adjust text
        const iconCenterX = iconX + iconW / 2;
        const iconCenterY = iconY + iconH / 2;
        const labelCenterX = x + template.width / 2;
        const labelCenterY = y + template.height / 2;

        // Check if icon is horizontally centered (within snap threshold converted to inches)
        const snapThresholdInches = 0.05; // ~5 pixels at 96dpi
        const isHorizontallyCentered = Math.abs(iconCenterX - labelCenterX) < snapThresholdInches;

        if (isHorizontallyCentered) {
            // Icon is centered - text goes below if icon is in top half, above if in bottom
            textStartX = x + sidePadding;
            textMaxWidth = template.width - (sidePadding * 2);
            if (iconCenterY < labelCenterY) {
                // Icon in top half, text starts below icon
                textStartY = iconY + iconH + iconPadding;
            }
            // If icon in bottom half, text starts at normal position (top)
        } else if (iconCenterX < labelCenterX) {
            // Icon is on left side
            textStartX = iconX + iconW + iconPadding;
            textMaxWidth = template.width - sidePadding - (iconX - x) - iconW - iconPadding;
        } else {
            // Icon is on right side
            textStartX = x + sidePadding;
            textMaxWidth = iconX - x - sidePadding - iconPadding;
        }
    } else if (hasIcon && iconPosition === 'left') {
        iconX = x + sidePadding;
        // Center icon vertically within the label
        iconY = y + (template.height - iconH) / 2;
        textStartX = x + sidePadding + iconW + iconPadding;
        textMaxWidth = template.width - (sidePadding * 2) - iconW - iconPadding;
    } else if (hasIcon && iconPosition === 'right') {
        textStartX = x + sidePadding;
        textMaxWidth = template.width - (sidePadding * 2) - iconW - iconPadding;
        iconX = x + template.width - sidePadding - iconW;
        // Center icon vertically within the label
        iconY = y + (template.height - iconH) / 2;
    } else {
        textStartX = x + sidePadding;
        textMaxWidth = template.width - (sidePadding * 2);
    }

    const maxHeight = template.height - (padding * 2) - startPadding;

    // Size of the text block at a font size, wrapping exactly as it will be drawn
    // (the bold name line is drawn one point larger than the rest)
    const measure = (size) => {
        let lineCount = 0;
        let wrapped = false;
        for (const line of filteredLines) {
            pdf.setFont(fontFamily, line.isBold ? "bold" : "normal");
            pdf.setFontSize(line.isBold ? size + 1 : size);
            const count = pdf.splitTextToSize(line.text, textMaxWidth).length;
            if (count > 1) wrapped = true;
            lineCount += count;
        }
        return { height: lineCount * (size / 72) * lineSpacingRatio, wrapped };
    };

    // Auto-fit. A long name or street looks better slightly smaller than broken
    // over two lines, so first try up to 2pt smaller to keep every line whole.
    let fontSize = null;
    let totalHeight;
    const noWrapFloor = Math.max(minFontSize, baseFontSize - 2);
    for (let size = baseFontSize; size >= noWrapFloor; size -= 0.5) {
        const fit = measure(size);
        if (!fit.wrapped && fit.height <= maxHeight) {
            fontSize = size;
            totalHeight = fit.height;
            break;
        }
    }

    // Otherwise let long lines wrap and use the largest size that fits the
    // height. Rather than leave a line off, go below the usual minimum size,
    // down to SMALLEST_FONT_SIZE.
    if (fontSize === null) {
        fontSize = baseFontSize;
        for (;;) {
            totalHeight = measure(fontSize).height;
            if (totalHeight <= maxHeight || fontSize <= Math.min(minFontSize, SMALLEST_FONT_SIZE)) break;
            fontSize -= 0.5;
        }
    }

    // Draw icon if present
    if (hasIcon && iconDataUrl && iconX !== undefined && iconY !== undefined) {
        try {
            pdf.addImage(iconDataUrl, 'PNG', iconX, iconY, iconW, iconH);
        } catch (e) {
            console.warn('Could not add icon to PDF:', e);
        }
    }

    // Now draw the text - vertically centered in label
    const lineSpacing = (fontSize / 72) * lineSpacingRatio;
    // Calculate vertical center position for text block
    // totalHeight already calculated in the font-fitting loop above
    const textBlockTop = y + (template.height - totalHeight) / 2;
    let currentY = textStartY !== null ? textStartY : textBlockTop + lineSpacing * 0.85;

    // The lines as they will be drawn, with their widths
    const drawLines = [];
    for (const line of filteredLines) {
        pdf.setFont(fontFamily, line.isBold ? "bold" : "normal");
        pdf.setFontSize(line.isBold ? fontSize + 1 : fontSize);
        for (const text of pdf.splitTextToSize(line.text, textMaxWidth)) {
            drawLines.push({ text, isBold: line.isBold, width: pdf.getTextWidth(text) });
        }
    }

    // Centre the address across the label as one block: every line starts at
    // the same place, and the longest line has equal space on both sides.
    // (With an icon, the text stays beside the icon.)
    const textPosition = hasIcon ? 'left' : getTextPosition();
    if (textPosition === 'center' && drawLines.length > 0) {
        const blockWidth = Math.max(...drawLines.map(line => line.width));
        textStartX = x + Math.max(sidePadding, (template.width - blockWidth) / 2);
    }

    let allLinesDrawn = true;
    for (const line of drawLines) {
        if (currentY > y + template.height - padding) {
            // Even the smallest text does not fit: the rest of the address is left off
            allLinesDrawn = false;
            break;
        }
        pdf.setFont(fontFamily, line.isBold ? "bold" : "normal");
        pdf.setFontSize(line.isBold ? fontSize + 1 : fontSize);
        // 'center-lines' centres each line on its own
        const lineX = textPosition === 'center-lines'
            ? x + Math.max(sidePadding, (template.width - line.width) / 2)
            : textStartX;
        pdf.text(line.text, lineX, currentY);
        currentY += lineSpacing;
    }
    return allLinesDrawn;
}

// The PDF's built-in fonts only cover Western European characters. When an
// address needs more (e.g. Polish, Greek, Cyrillic), the matching DejaVu font
// is loaded on demand and embedded in the PDF instead.
const UNICODE_FONTS = {
    helvetica: { name: 'DejaVuSans', normal: 'DejaVuSans.ttf', bold: 'DejaVuSans-Bold.ttf' },
    times: { name: 'DejaVuSerif', normal: 'DejaVuSerif.ttf', bold: 'DejaVuSerif-Bold.ttf' },
    courier: { name: 'DejaVuSansMono', normal: 'DejaVuSansMono.ttf', bold: 'DejaVuSansMono-Bold.ttf' }
};

// All text that will be printed for a list of addresses (null entries are skipped labels)
function collectLabelText(addresses) {
    const seen = new Set();
    let text = '';
    for (const address of addresses) {
        if (!address || seen.has(address)) continue;
        seen.add(address);
        for (const value of Object.values(address)) {
            if (typeof value === 'string') text += value + value.toUpperCase();
        }
    }
    return text;
}

// Load one font file (base64) from vendor/fonts. A <script> tag is used so
// this also works when index.html is opened straight from disk.
function loadFontFile(fileName) {
    const loaded = () => (window.LABEL_MAKER_FONTS || {})[fileName];
    if (loaded()) return Promise.resolve(loaded());
    return new Promise((resolve, reject) => {
        const script = document.createElement('script');
        script.src = 'vendor/fonts/' + fileName.replace(/\.ttf$/, '.js');
        script.onload = () => (loaded() ? resolve(loaded()) : reject(new Error('Font file is empty: ' + fileName)));
        script.onerror = () => reject(new Error('Could not load font: ' + fileName));
        document.head.appendChild(script);
    });
}

// Characters in the text that the embedded font has no glyph for
function findUnprintableCharacters(pdf, fontName, text) {
    const metadata = pdf.getFont(fontName, 'normal').metadata;
    if (!metadata || typeof metadata.characterToGlyph !== 'function') return [];
    const missing = new Set();
    for (const char of text) {
        const code = char.codePointAt(0);
        if (code < 0x20 || missing.has(char)) continue;
        if (code > 0xFFFF || !metadata.characterToGlyph(code)) missing.add(char);
    }
    return Array.from(missing);
}

// Build the PDF for a list of addresses (null entries are skipped positions).
// If drawOps is an array, every piece of text and every image placed on the
// page is also recorded in it, so the on-screen preview can show the same layout.
// The returned document has a fontNote property: a sentence to show the user
// when some characters could not be handled ('' when all is well).
// withIcon adds the icon, emoji or image chosen on the Return Address tab;
// it is only meant for return labels.
// fontFrom is the full list the font should be chosen from when addresses is
// only one page of it, so a preview of that page matches the whole PDF.
async function generateLabelsPDF(addresses, { drawOps = null, withIcon = false, fontFrom = null } = {}) {
    const template = TEMPLATES[currentTemplate];
    const { jsPDF } = window.jspdf;

    const labelText = collectLabelText(fontFrom || addresses);
    const needsUnicodeFont = /[^\u0000-\u00FF]/.test(labelText);
    let fontFamily = getSelectedFont();
    let fontNote = '';

    // Sheets use Letter or A4; label printers get a page the size of the label
    const pageSize = getPageSize();
    const pdf = new jsPDF({
        orientation: pageSize.width > pageSize.height ? 'landscape' : 'portrait',
        unit: 'in',
        format: template.roll ? [pageSize.width, pageSize.height] : (currentRegion === 'US' ? 'letter' : 'a4'),
        compress: needsUnicodeFont // embedded fonts are large; compress the file
    });

    if (needsUnicodeFont) {
        const font = UNICODE_FONTS[fontFamily] || UNICODE_FONTS.helvetica;
        try {
            const [normal, bold] = await Promise.all([loadFontFile(font.normal), loadFontFile(font.bold)]);
            pdf.addFileToVFS(font.normal, normal);
            pdf.addFont(font.normal, font.name, 'normal');
            pdf.addFileToVFS(font.bold, bold);
            pdf.addFont(font.bold, font.name, 'bold');
            fontFamily = font.name;

            const missing = findUnprintableCharacters(pdf, font.name, labelText);
            if (missing.length > 0) {
                fontNote = ` Note: these characters are not available in the PDF font and may print as blanks: ${missing.slice(0, 12).join(' ')}`;
            }
            if (/[\u0590-\u08FF]/.test(labelText)) {
                fontNote += ' Note: right-to-left text (such as Hebrew or Arabic) may not print in the correct order.';
            }
        } catch (error) {
            console.warn('Could not load the extended font:', error);
            fontNote = ' Note: the extended font could not be loaded, so accented or non-English characters may not print correctly.';
        }
    }

    // Get icon data URL if an icon is selected
    let iconDataUrl = null;
    if (withIcon && selectedIcon !== 'none') {
        if (selectedIcon === 'custom' && customIconData) {
            iconDataUrl = customIconData;
        } else if (selectedIcon === 'emoji' && currentEmoji) {
            iconDataUrl = await getEmojiDataUrl(currentEmoji);
        } else if (iconCache[selectedIcon]) {
            iconDataUrl = iconCache[selectedIcon];
        } else {
            iconDataUrl = await getPresetIconDataUrl(selectedIcon);
        }
    }

    pdf.fontNote = fontNote;

    let currentPage = 0;
    if (drawOps) {
        const drawText = pdf.text.bind(pdf);
        const drawImage = pdf.addImage.bind(pdf);
        pdf.text = (text, x, y, ...rest) => {
            const font = pdf.getFont();
            drawOps.push({ type: 'text', page: currentPage, text, x, y, width: pdf.getTextWidth(text), size: pdf.getFontSize(), fontName: font.fontName, bold: font.fontStyle === 'bold' });
            return drawText(text, x, y, ...rest);
        };
        pdf.addImage = (data, format, x, y, width, height, ...rest) => {
            drawOps.push({ type: 'image', page: currentPage, data, x, y, width, height });
            return drawImage(data, format, x, y, width, height, ...rest);
        };
    }

    let cutOffLabels = 0;
    const labelsPerPage = template.cols * template.rows;
    const totalPages = Math.ceil(addresses.length / labelsPerPage);

    for (let page = 0; page < totalPages; page++) {
        currentPage = page;
        if (page > 0) pdf.addPage();

        const pageStartIndex = page * labelsPerPage;

        for (let row = 0; row < template.rows; row++) {
            for (let col = 0; col < template.cols; col++) {
                const labelIndex = pageStartIndex + (row * template.cols) + col;
                if (labelIndex >= addresses.length) break;

                const addressData = addresses[labelIndex];
                const x = template.sideMargin + (col * template.hPitch);
                const y = template.topMargin + (row * template.vPitch);

                if (drawLabel(pdf, addressData, x, y, template, iconDataUrl, fontFamily) === false) {
                    cutOffLabels++;
                }
            }
        }
    }

    if (cutOffLabels > 0) {
        pdf.fontNote += ` Warning: ${cutOffLabels} label${cutOffLabels !== 1 ? 's have' : ' has'} more lines than fit on this label size, so the last line was left off. Choose a larger label or shorten the address.`;
    }

    return pdf;
}

// Test sheet: when the user asks for one and the tab that is showing has no
// addresses yet, the sheet is filled with sample addresses instead.
let sampleSheetRequested = false;

function setSampleSheet(show) {
    sampleSheetRequested = show;
    sheetPreviewPage = 0;
    renderSheetPreview();
}

// True when the test sheet (not the user's own addresses) is what would print
function showingSampleSheet(source) {
    return sampleSheetRequested && getOwnPrintList(source) === null;
}

// One full sheet of the sample addresses, repeated to fill every position
function getSamplePrintList() {
    const template = TEMPLATES[currentTemplate];
    if (!template) return null;
    const rows = getSampleAddresses();
    const samples = parseRows(rows, resolveColumns(rows[0]).columns);
    if (samples.length === 0) return null;

    const labelsPerPage = template.cols * template.rows;
    const skipCount = getSkipCount();
    // A full sheet, or three sample labels for a label printer
    const count = template.roll ? 3 : labelsPerPage - skipCount;
    const list = Array.from({ length: count }, (_, index) => samples[index % samples.length]);
    return skipCount > 0 ? [...Array(skipCount).fill(null), ...list] : list;
}

// The labels that would be printed for a tab, in sheet order, with null for
// each skipped position. Returns null when that tab has nothing to print yet.
function getPrintList(source) {
    const own = getOwnPrintList(source);
    if (own === null && sampleSheetRequested) return getSamplePrintList();
    return own;
}

// The same, for the user's own addresses only (never the test sheet)
function getOwnPrintList(source) {
    const template = TEMPLATES[currentTemplate];
    if (!template) return null;
    const labelsPerPage = template.cols * template.rows;
    const skipCount = getSkipCount();
    let list;

    if (source === 'return') {
        const returnAddress = getReturnAddressFromForm();
        if (!returnAddress) return null;
        list = Array(Math.max(labelsPerPage - skipCount, 0)).fill(returnAddress);
    } else {
        const addresses = source === 'upload' ? previewAddresses : manualAddresses;
        if (addresses.length === 0) return null;
        const fullSheet = document.getElementById(source === 'upload' ? 'uploadFullSheetCheckbox' : 'manualFullSheetCheckbox');
        // One address can be repeated to fill the sheet
        list = (fullSheet && fullSheet.checked && addresses.length === 1)
            ? Array(Math.max(labelsPerPage - skipCount, 0)).fill(addresses[0])
            : addresses;
    }

    // Label printers: one label per page, repeated for the number of copies asked for
    if (template.roll) {
        const copies = getRollCopies();
        return copies > 1 ? list.flatMap(address => Array(copies).fill(address)) : list;
    }

    return skipCount > 0 ? [...Array(skipCount).fill(null), ...list] : list;
}

// Make the PDF for the tab that is showing and download it
async function downloadPdf() {
    const source = activeSource();
    const isSample = showingSampleSheet(source);
    if (source === 'return' && !isSample && !checkRequiredFields(['returnLast', 'returnAddress1', 'returnCity', 'returnPostalCode'])) {
        return;
    }
    const list = getPrintList(source);
    if (!list) {
        showStatus('There is nothing to print yet. Add some addresses in step 1 first.', 'error');
        return;
    }

    if (source === 'return' && !isSample) saveReturnAddressToStorage();

    const template = TEMPLATES[currentTemplate];
    const labelsPerPage = template.cols * template.rows;
    const labelCount = list.filter(address => address !== null).length;
    const skipCount = list.length - labelCount;
    const totalPages = Math.ceil(list.length / labelsPerPage);
    const button = document.getElementById('downloadButton');

    showStatus(`Making a PDF of ${labelCount} label${labelCount !== 1 ? 's' : ''}...`, 'processing');
    button.disabled = true;
    try {
        const pdf = await generateLabelsPDF(list, { withIcon: source === 'return' && !isSample });
        const fileKind = isSample ? 'test-sheet' : (source === 'return' ? 'return-labels' : 'labels');
        pdf.save(`${currentTemplate}-${fileKind}.pdf`);

        const pagesText = template.roll ? 'one per page' : `${totalPages} page${totalPages !== 1 ? 's' : ''}`;
        let message = isSample
            ? `✓ Success! Generated a test sheet of ${labelCount} sample label${labelCount !== 1 ? 's' : ''}.`
            : `✓ Success! Generated ${labelCount} label${labelCount !== 1 ? 's' : ''} (${pagesText}).`;
        if (skipCount > 0) {
            message += ` Skipped first ${skipCount} position${skipCount !== 1 ? 's' : ''}.`;
        }
        message += ' PDF download started. Print it at 100% scale ("Actual Size"), not "Fit to Page".';
        if (template.roll) {
            message += ' Choose your label as the paper size in the print dialog.';
        } else if (isSample) {
            message += ' Print it on plain paper and hold it against a label sheet to check the alignment.';
        }
        showStatus(message + pdf.fontNote, 'success');
    } catch (error) {
        console.error(error);
        showStatus('Error generating labels: ' + error.message, 'error');
    } finally {
        button.disabled = false;
    }
}
