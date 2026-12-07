// Step 3: the on-screen preview of each page of the sheet.

// ---------- Sheet preview (step 3) ----------

const PREVIEW_FONT_FAMILIES = {
    helvetica: 'Helvetica, Arial, sans-serif',
    times: '"Times New Roman", Times, serif',
    courier: '"Courier New", Courier, monospace',
    DejaVuSans: 'Helvetica, Arial, sans-serif',
    DejaVuSerif: '"Times New Roman", Times, serif',
    DejaVuSansMono: '"Courier New", Courier, monospace'
};

let sheetPreviewPage = 0;

let sheetPreviewTimer = null;

let sheetPreviewRun = 0;

const sheetPreviewImages = new Map();

// Redraw the preview shortly after something that affects the sheet changes
function scheduleSheetPreview() {
    clearTimeout(sheetPreviewTimer);
    sheetPreviewTimer = setTimeout(renderSheetPreview, 120);
}

function changeSheetPreviewPage(step) {
    sheetPreviewPage += step;
    renderSheetPreview();
}

function loadPreviewImage(dataUrl) {
    if (!sheetPreviewImages.has(dataUrl)) {
        sheetPreviewImages.set(dataUrl, new Promise((resolve) => {
            const img = new Image();
            img.onload = () => resolve(img);
            img.onerror = () => resolve(null);
            img.src = dataUrl;
        }));
    }
    return sheetPreviewImages.get(dataUrl);
}

// Draw one page of the sheet exactly as the PDF lays it out: the PDF code
// runs for that page and each piece of text and image it places is replayed
// onto a canvas.
async function renderSheetPreview() {
    const run = ++sheetPreviewRun;
    const empty = document.getElementById('sheetPreviewEmpty');
    const body = document.getElementById('sheetPreviewBody');
    const button = document.getElementById('downloadButton');
    const canvas = document.getElementById('sheetPreviewCanvas');
    if (!empty || !body || !canvas) return;

    const source = activeSource();
    const list = getPrintList(source);
    const template = TEMPLATES[currentTemplate];

    if (!list || !template) {
        document.getElementById('sheetPreviewEmptyText').textContent = source === 'return'
            ? 'Fill in the return address in step 1 to see how your sheet will look.'
            : 'Add addresses in step 1 to see how your sheet will look.';
        empty.hidden = false;
        body.hidden = true;
        // On the return tab the button stays usable so it can point out what is missing
        if (button) {
            button.disabled = source !== 'return';
            button.textContent = 'Download PDF';
        }
        return;
    }

    const labelsPerPage = template.cols * template.rows;
    const totalPages = Math.max(Math.ceil(list.length / labelsPerPage), 1);
    sheetPreviewPage = Math.min(Math.max(sheetPreviewPage, 0), totalPages - 1);
    const pageList = list.slice(sheetPreviewPage * labelsPerPage, (sheetPreviewPage + 1) * labelsPerPage);

    const ops = [];
    try {
        await generateLabelsPDF(pageList, { drawOps: ops, withIcon: source === 'return' && !showingSampleSheet(source), fontFrom: list });
    } catch (error) {
        console.warn('Could not draw the sheet preview:', error);
        return;
    }
    const images = await Promise.all(ops.map(op => (op.type === 'image' ? loadPreviewImage(op.data) : null)));
    if (run !== sheetPreviewRun) return; // something changed while this was being prepared

    const isSample = showingSampleSheet(source);
    empty.hidden = true;
    body.hidden = false;
    if (button) {
        button.disabled = false;
        button.textContent = isSample ? 'Download test sheet' : 'Download PDF';
    }
    document.getElementById('sheetPreviewSample').hidden = !isSample;

    const labelCount = list.filter(address => address !== null).length;
    document.getElementById('sheetPreviewSummary').textContent = isSample
        ? `Test sheet · ${labelCount} sample label${labelCount !== 1 ? 's' : ''} · ${template.name}`
        : (template.roll
            ? `${labelCount} label${labelCount !== 1 ? 's' : ''}, one per page · ${template.name}`
            : `${labelCount} label${labelCount !== 1 ? 's' : ''} on ${totalPages} page${totalPages !== 1 ? 's' : ''} · ${template.name}`);
    document.getElementById('sheetPreviewPage').textContent = `${template.roll ? 'Label' : 'Page'} ${sheetPreviewPage + 1} of ${totalPages}`;
    document.getElementById('sheetPreviewPager').hidden = totalPages < 2;
    document.getElementById('sheetPreviewPrev').disabled = sheetPreviewPage === 0;
    document.getElementById('sheetPreviewNext').disabled = sheetPreviewPage >= totalPages - 1;

    // Page size in inches
    const { width: pageWidth, height: pageHeight } = getPageSize();
    // Fit the width available, but never taller than 640px (tall labels such as 4 x 6)
    const cssWidth = Math.min(560, body.clientWidth || 560, 640 * pageWidth / pageHeight);
    const ratio = window.devicePixelRatio || 1;
    const scale = (cssWidth / pageWidth) * ratio; // canvas pixels per inch
    canvas.width = Math.round(pageWidth * scale);
    canvas.height = Math.round(pageHeight * scale);
    canvas.style.width = cssWidth + 'px';
    canvas.style.height = Math.round(cssWidth * pageHeight / pageWidth) + 'px';

    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    // Label outlines; skipped positions are shaded
    ctx.lineWidth = Math.max(1, ratio);
    for (let row = 0; row < template.rows; row++) {
        for (let col = 0; col < template.cols; col++) {
            const index = row * template.cols + col;
            const x = (template.sideMargin + col * template.hPitch) * scale;
            const y = (template.topMargin + row * template.vPitch) * scale;
            const width = template.width * scale;
            const height = template.height * scale;
            const radius = 0.06 * scale;
            ctx.beginPath();
            if (ctx.roundRect) ctx.roundRect(x, y, width, height, radius);
            else ctx.rect(x, y, width, height);
            if (index < pageList.length && pageList[index] === null) {
                ctx.fillStyle = '#eceff3';
                ctx.fill();
            }
            ctx.strokeStyle = '#c5cad3';
            ctx.stroke();
        }
    }

    ctx.fillStyle = '#000000';
    ctx.textBaseline = 'alphabetic';
    ops.forEach((op, i) => {
        if (op.type === 'image') {
            if (images[i]) ctx.drawImage(images[i], op.x * scale, op.y * scale, op.width * scale, op.height * scale);
        } else {
            const family = PREVIEW_FONT_FAMILIES[op.fontName] || PREVIEW_FONT_FAMILIES.helvetica;
            ctx.font = `${op.bold ? 'bold ' : ''}${(op.size / 72) * scale}px ${family}`;
            ctx.fillText(op.text, op.x * scale, op.y * scale);
        }
    });

    canvas.setAttribute('aria-label', `Preview of page ${sheetPreviewPage + 1} of ${totalPages}: ${labelCount} labels on ${template.name}`);
}

window.addEventListener('resize', scheduleSheetPreview);
