// Initialize Icons
lucide.createIcons();

// --- STATE ---
const state = {
    boqData: null,
    costData: null,
    processedItems: [],
    unmatchedItems: [],
    totals: {
        material: 0,
        labor: 0,
        base: 0,
        final: 0
    }
};

// --- DOM ELEMENTS ---
const boqFileInput = document.getElementById('boq-file');
const costFileInput = document.getElementById('cost-file');
const boqFileName = document.getElementById('boq-file-name');
const costFileName = document.getElementById('cost-file-name');

const processBtn = document.getElementById('btn-process-boq');
const markupSlider = document.getElementById('markup-slider');
const contingencySlider = document.getElementById('contingency-slider');
const markupVal = document.getElementById('markup-val');
const contingencyVal = document.getElementById('contingency-val');

const statMaterial = document.getElementById('stat-material');
const statLabor = document.getElementById('stat-labor');
const statBase = document.getElementById('stat-base');
const statFinal = document.getElementById('stat-final');
const statMarkupVal = document.getElementById('stat-markup-val');
const statContingencyVal = document.getElementById('stat-contingency-val');

const boqSummary = document.getElementById('boq-summary');
const processedSection = document.getElementById('processed-section');
const unmatchedSection = document.getElementById('unmatched-section');
const processedTbody = document.getElementById('processed-tbody');
const unmatchedTbody = document.getElementById('unmatched-tbody');

const toastObj = document.getElementById('toast');
const toastMsg = document.getElementById('toast-msg');

// --- TABS LOGIC ---
const tabBtns = document.querySelectorAll('.tab-btn');
const tabContents = document.querySelectorAll('.tab-content');

tabBtns.forEach(btn => {
    btn.addEventListener('click', () => {
        // Remove active from all
        tabBtns.forEach(b => b.classList.remove('active'));
        tabContents.forEach(c => c.classList.remove('active'));
        
        // Add active to clicked
        btn.classList.add('active');
        document.getElementById(btn.dataset.target).classList.add('active');
    });
});

// --- UTILS ---
const formatCurrency = (num) => {
    return new Intl.NumberFormat('en-US', { style: 'currency', currency: 'USD' }).format(num || 0);
};

const showToast = (msg, isError = false) => {
    toastMsg.textContent = msg;
    const icon = toastObj.querySelector('i');
    if(isError) {
        icon.setAttribute('data-lucide', 'alert-circle');
        icon.style.color = 'var(--danger)';
    } else {
        icon.setAttribute('data-lucide', 'info');
        icon.style.color = 'var(--success)';
    }
    lucide.createIcons();
    
    toastObj.classList.add('show');
    setTimeout(() => toastObj.classList.remove('show'), 3000);
};

// Read Excel file wrapper
const readExcelFile = (file) => {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                const firstSheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[firstSheetName];
                const json = XLSX.utils.sheet_to_json(worksheet);
                resolve(json);
            } catch (err) {
                reject(err);
            }
        };
        reader.onerror = reject;
        reader.readAsArrayBuffer(file);
    });
};

// --- BOQ LOGIC ---
boqFileInput.addEventListener('change', async (e) => {
    const file = e.target.files[0];
    if (file) {
        boqFileName.textContent = file.name;
        try {
            state.boqData = await readExcelFile(file);
            showToast('BOQ Data loaded successfully.');
        } catch (err) {
            showToast('Error reading BOQ file.', true);
        }
    }
});

costFileInput.addEventListener('change', async (e) => {
    const file = e.target.files[0];
    if (file) {
        costFileName.textContent = file.name;
        try {
            state.costData = await readExcelFile(file);
            showToast('Cost DB loaded successfully.');
            document.getElementById('btn-export').disabled = false;
        } catch (err) {
            showToast('Error reading Cost DB.', true);
        }
    }
});

// Reactive Sliders
markupSlider.addEventListener('input', (e) => {
    markupVal.textContent = `${e.target.value}%`;
    if(state.totals.base > 0) calculateFinals();
});

contingencySlider.addEventListener('input', (e) => {
    contingencyVal.textContent = `${e.target.value}%`;
    if(state.totals.base > 0) calculateFinals();
});

// --- SMART PARSERS ---
const parseNumber = (val) => {
    if (val === undefined || val === null || val === '') return 0;
    if (typeof val === 'number') return val;
    // Remove formatting like commas/currency symbols
    const clean = String(val).replace(/[^0-9.-]+/g, '');
    const num = parseFloat(clean);
    return isNaN(num) ? 0 : num;
};

const findKey = (obj, exacts, partials, excludes = []) => {
    const keys = Object.keys(obj);
    for (let e of exacts) {
        for (let k of keys) if (k.toLowerCase().trim() === e.toLowerCase()) return k;
    }
    for (let p of partials) {
        for (let k of keys) {
            const kl = k.toLowerCase();
            if (kl.includes(p.toLowerCase())) {
                let excluded = false;
                for (let ex of excludes) {
                    if (kl.includes(ex.toLowerCase())) excluded = true;
                }
                if (!excluded) return k;
            }
        }
    }
    return null;
};

// Calculate Process
processBtn.addEventListener('click', () => {
    if (!state.boqData) {
        showToast('Please upload BOQ file.', true);
        return;
    }
    if (!state.costData) {
        showToast('Please upload Cost DB file.', true);
        return;
    }

    state.processedItems = [];
    state.unmatchedItems = [];
    state.totals.material = 0;
    state.totals.labor = 0;

    const codeMap = {};
    const nameMap = {};

    state.costData.forEach(row => {
        const codeKey = findKey(row, ['item code', 'code', 'id'], ['code', 'id']);
        const nameKey = findKey(row, ['item name', 'name', 'item', 'description'], ['name', 'desc', 'item'], ['code', 'price', 'cost', 'qty', 'unit', 'mat', 'lab']);
        const matKey = findKey(row, ['material unit price', 'material price', 'material cost', 'material', 'mat'], ['mat'], ['lab', 'unit name']);
        const labKey = findKey(row, ['labor unit price', 'labor price', 'labor cost', 'labor', 'labour', 'lab'], ['lab'], ['mat', 'unit name']);
        
        const code = codeKey ? row[codeKey] : null;
        const name = nameKey ? row[nameKey] : null;
        
        let matPrice = matKey ? parseNumber(row[matKey]) : 0;
        let labPrice = labKey ? parseNumber(row[labKey]) : 0;
        
        matPrice = Math.max(0, matPrice);
        labPrice = Math.max(0, labPrice);

        if (code) {
            codeMap[String(code).trim().toLowerCase()] = { matPrice, labPrice, name };
        }
        if (name) {
            nameMap[String(name).trim().toLowerCase()] = { matPrice, labPrice, name };
        }
    });

    state.boqData.forEach(boq => {
        const boqCodeKey = findKey(boq, ['item code', 'code', 'id'], ['code', 'id']);
        const boqNameKey = findKey(boq, ['item name', 'name', 'item', 'description'], ['name', 'desc', 'item'], ['code', 'price', 'cost', 'qty', 'unit', 'mat', 'lab']);
        const boqQtyKey = findKey(boq, ['quantity', 'qty', 'amount'], ['qty', 'quant'], ['price', 'cost', 'code']);

        const boqCode = boqCodeKey ? boq[boqCodeKey] : null;
        const boqName = boqNameKey ? boq[boqNameKey] : 'Unknown Item';
        let qty = boqQtyKey ? parseNumber(boq[boqQtyKey]) : 0;
        qty = Math.max(0, qty);

        let match = null;

        if (boqCode && codeMap[String(boqCode).trim().toLowerCase()]) {
            match = codeMap[String(boqCode).trim().toLowerCase()];
        } else if (boqName && nameMap[String(boqName).trim().toLowerCase()]) {
            match = nameMap[String(boqName).trim().toLowerCase()];
        }

        if (match) {
            const matCost = qty * match.matPrice;
            const labCost = qty * match.labPrice;
            const totalCost = matCost + labCost;

            state.totals.material += matCost;
            state.totals.labor += labCost;

            state.processedItems.push({
                name: boqName,
                qty: qty,
                matPrice: match.matPrice,
                labPrice: match.labPrice,
                total: totalCost
            });
        } else {
            state.unmatchedItems.push({
                name: boqName,
                code: boqCode || 'N/A',
                qty: qty
            });
        }
    });

    state.totals.base = state.totals.material + state.totals.labor;
    
    // UI Update
    boqSummary.classList.remove('hidden');
    processedSection.classList.remove('hidden');
    
    if (state.unmatchedItems.length > 0) {
        unmatchedSection.classList.remove('hidden');
    } else {
        unmatchedSection.classList.add('hidden');
    }

    renderTables();
    calculateFinals();
    showToast('Calculation Complete!');
});

function calculateFinals() {
    const markupPerc = Number(markupSlider.value) / 100;
    const contingencyPerc = Number(contingencySlider.value) / 100;

    const markupValue = state.totals.base * markupPerc;
    const contingencyValue = state.totals.base * contingencyPerc;

    state.totals.final = state.totals.base + markupValue + contingencyValue;

    // Update DOM
    statMaterial.textContent = formatCurrency(state.totals.material);
    statLabor.textContent = formatCurrency(state.totals.labor);
    statBase.textContent = formatCurrency(state.totals.base);
    
    statMarkupVal.textContent = "+ " + formatCurrency(markupValue);
    statContingencyVal.textContent = "+ " + formatCurrency(contingencyValue);
    
    statFinal.textContent = formatCurrency(state.totals.final);
}

function renderTables() {
    // Processed Table
    processedTbody.innerHTML = '';
    state.processedItems.forEach(item => {
        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td>${item.name}</td>
            <td>${item.qty}</td>
            <td>${formatCurrency(item.matPrice)}</td>
            <td>${formatCurrency(item.labPrice)}</td>
            <td><strong>${formatCurrency(item.total)}</strong></td>
        `;
        processedTbody.appendChild(tr);
    });

    // Unmatched Table
    unmatchedTbody.innerHTML = '';
    state.unmatchedItems.forEach(item => {
        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td>${item.name}</td>
            <td>${item.code}</td>
            <td>${item.qty}</td>
        `;
        unmatchedTbody.appendChild(tr);
    });
}

// --- PAE LOGIC ---
const paeFloorArea = document.getElementById('pae-floor-area');
const paeStoreys = document.getElementById('pae-storeys');
const paeRate = document.getElementById('pae-rate');

const paeTotalArea = document.getElementById('pae-total-area');
const paeDisplayRate = document.getElementById('pae-display-rate');
const paeTotalCost = document.getElementById('pae-total-cost');

function calculatePAE() {
    const area = Math.max(0, Number(paeFloorArea.value) || 0);
    const storeys = Math.max(1, Number(paeStoreys.value) || 1);
    const rate = Math.max(0, Number(paeRate.value) || 0);

    const totalArea = area * storeys;
    const totalCost = totalArea * rate;

    paeTotalArea.textContent = totalArea.toLocaleString();
    paeDisplayRate.textContent = formatCurrency(rate);
    paeTotalCost.textContent = formatCurrency(totalCost);
}

paeFloorArea.addEventListener('input', calculatePAE);
paeStoreys.addEventListener('input', calculatePAE);
paeRate.addEventListener('input', calculatePAE);

// --- EXPORT & SAVE ---
document.getElementById('btn-save').addEventListener('click', () => {
    const projectData = {
        boqData: state.boqData,
        costData: state.costData,
        sliderMarkup: markupSlider.value,
        sliderContingency: contingencySlider.value
    };
    localStorage.setItem('probuild_project', JSON.stringify(projectData));
    showToast('Project variables saved locally.');
});

document.getElementById('btn-export').addEventListener('click', () => {
    if (state.processedItems.length === 0) {
        showToast('No processed items to export!', true);
        return;
    }

    const wsData = [
        ['ProBuild Final Estimation Report'],
        [],
        ['Item Name', 'Quantity', 'Material Unit Price', 'Labor Unit Price', 'Total Item Cost']
    ];

    state.processedItems.forEach(i => {
        wsData.push([i.name, i.qty, i.matPrice, i.labPrice, i.total]);
    });

    wsData.push([]);
    wsData.push(['Summary']);
    wsData.push(['Total Material Cost', state.totals.material]);
    wsData.push(['Total Labor Cost', state.totals.labor]);
    wsData.push(['Base Cost', state.totals.base]);
    wsData.push(['Markup (%)', `${markupSlider.value}%`]);
    wsData.push(['Contingency (%)', `${contingencySlider.value}%`]);
    wsData.push(['Final Bidding Price', state.totals.final]);

    const ws = XLSX.utils.aoa_to_sheet(wsData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "BOQ Report");

    XLSX.writeFile(wb, "ProBuild_Report.xlsx");
    showToast('Report downloaded!');
});

// --- FORMWORK STATE ---
state.fwComponents = [];
let fwCounter = 0;

// --- FORMWORK DOM ---
const fwSheetW = document.getElementById('fw-sheet-w');
const fwSheetL = document.getElementById('fw-sheet-l');
const fwSheetCost = document.getElementById('fw-sheet-cost');
const fwWasteSlider = document.getElementById('fw-waste-slider');
const fwWasteVal = document.getElementById('fw-waste-val');

const fwComponentsList = document.getElementById('fw-components-list');
const fwTbody = document.getElementById('fw-tbody');

const fwTotalArea = document.getElementById('fw-total-area');
const fwTotalSheets = document.getElementById('fw-total-sheets');
const fwTotalCost = document.getElementById('fw-total-cost');
const fwWasteArea = document.getElementById('fw-waste-area');
const fwEfficiency = document.getElementById('fw-efficiency');
const fwHeuristic = document.getElementById('fw-heuristic');

// --- FORMWORK LOGIC ---
fwWasteSlider.addEventListener('input', (e) => {
    fwWasteVal.textContent = `${e.target.value}%`;
    calculateFormwork();
});
[fwSheetW, fwSheetL, fwSheetCost].forEach(el => el.addEventListener('input', calculateFormwork));

document.getElementById('btn-add-col').addEventListener('click', () => addFwComponent('Column'));
document.getElementById('btn-add-beam').addEventListener('click', () => addFwComponent('Beam'));
document.getElementById('btn-add-slab').addEventListener('click', () => addFwComponent('Slab'));

function addFwComponent(type) {
    const id = `fw-${fwCounter++}`;
    let comp = { id, type, qty: 1, areaUnit: 0, totalArea: 0 };
    
    if (type === 'Column') {
        comp.w = 12; // inches
        comp.d = 12; // inches
        comp.h = 10; // feet
    } else if (type === 'Beam') {
        comp.w = 10; // inches
        comp.d = 18; // inches
        comp.l = 15; // feet
    } else if (type === 'Slab') {
        comp.area = 500; // sq ft
    }
    
    state.fwComponents.push(comp);
    renderFwComponents();
    calculateFormwork();
}

function removeFwComponent(id) {
    state.fwComponents = state.fwComponents.filter(c => c.id !== id);
    renderFwComponents();
    calculateFormwork();
}

window.removeFwComponent = removeFwComponent; // global for inline onclick
window.fwInputChanged = (id, field, value) => {
    const comp = state.fwComponents.find(c => c.id === id);
    if(comp) {
        comp[field] = Math.max(0, Number(value) || 0);
        calculateFormwork();
    }
};

function renderFwComponents() {
    fwComponentsList.innerHTML = '';
    
    if (state.fwComponents.length === 0) {
        fwComponentsList.innerHTML = '<div class="empty-state">No components added yet.</div>';
        return;
    }
    
    state.fwComponents.forEach(comp => {
        const div = document.createElement('div');
        div.className = 'comp-row';
        
        let inputsHtml = '';
        if (comp.type === 'Column') {
            inputsHtml = `
                <div class="input-group">
                    <label>Width (in)</label>
                    <input type="number" value="${comp.w}" oninput="fwInputChanged('${comp.id}','w',this.value)">
                </div>
                <div class="input-group">
                    <label>Depth (in)</label>
                    <input type="number" value="${comp.d}" oninput="fwInputChanged('${comp.id}','d',this.value)">
                </div>
                <div class="input-group">
                    <label>Height (ft)</label>
                    <input type="number" value="${comp.h}" oninput="fwInputChanged('${comp.id}','h',this.value)">
                </div>
                <div class="input-group">
                    <label>Qty</label>
                    <input type="number" value="${comp.qty}" oninput="fwInputChanged('${comp.id}','qty',this.value)">
                </div>
            `;
        } else if (comp.type === 'Beam') {
            inputsHtml = `
                <div class="input-group">
                    <label>Width (in)</label>
                    <input type="number" value="${comp.w}" oninput="fwInputChanged('${comp.id}','w',this.value)">
                </div>
                <div class="input-group">
                    <label>Depth (in)</label>
                    <input type="number" value="${comp.d}" oninput="fwInputChanged('${comp.id}','d',this.value)">
                </div>
                <div class="input-group">
                    <label>Length (ft)</label>
                    <input type="number" value="${comp.l}" oninput="fwInputChanged('${comp.id}','l',this.value)">
                </div>
                <div class="input-group">
                    <label>Qty</label>
                    <input type="number" value="${comp.qty}" oninput="fwInputChanged('${comp.id}','qty',this.value)">
                </div>
            `;
        } else if (comp.type === 'Slab') {
            inputsHtml = `
                <div class="input-group">
                    <label>Slab Area (ft²)</label>
                    <input type="number" value="${comp.area}" oninput="fwInputChanged('${comp.id}','area',this.value)">
                </div>
            `;
        }
        
        div.innerHTML = `
            <div class="comp-title">
                <span>${comp.type}</span>
                <button class="btn-remove" onclick="removeFwComponent('${comp.id}')"><i data-lucide="trash-2"></i></button>
            </div>
            <div class="comp-inputs">
                ${inputsHtml}
            </div>
        `;
        fwComponentsList.appendChild(div);
    });
    lucide.createIcons();
}

function calculateFormwork() {
    let totalArea = 0;
    
    // Calculate per component area
    state.fwComponents.forEach(comp => {
        let areaUnit = 0;
        if (comp.type === 'Column') {
            const w_ft = comp.w / 12;
            const d_ft = comp.d / 12;
            areaUnit = 2 * (w_ft + d_ft) * comp.h; // 4 sides
        } else if (comp.type === 'Beam') {
            const w_ft = comp.w / 12;
            const d_ft = comp.d / 12;
            areaUnit = (2 * d_ft + w_ft) * comp.l; // 3 sides: bottom + 2 sides
        } else if (comp.type === 'Slab') {
            comp.qty = 1;
            areaUnit = comp.area;
        }
        
        comp.areaUnit = areaUnit;
        comp.totalArea = areaUnit * comp.qty;
        totalArea += comp.totalArea;
    });
    
    // Optimization math
    const sheetW = Math.max(0.1, Number(fwSheetW.value) || 4);
    const sheetL = Math.max(0.1, Number(fwSheetL.value) || 8);
    const sheetCost = Math.max(0, Number(fwSheetCost.value) || 0);
    const wastePerc = Number(fwWasteSlider.value) / 100;
    
    const sheetArea = sheetW * sheetL;
    const reqSheets = totalArea / sheetArea;
    const sheetsWithWaste = reqSheets * (1 + wastePerc);
    const finalSheets = Math.ceil(sheetsWithWaste);
    
    const purchasedArea = finalSheets * sheetArea;
    const wasteArea = Math.max(0, purchasedArea - totalArea);
    const eff = purchasedArea > 0 ? (totalArea / purchasedArea) * 100 : 0;
    const cost = finalSheets * sheetCost;
    
    // UI Update
    fwTotalArea.textContent = totalArea.toLocaleString(undefined, {minimumFractionDigits: 2, maximumFractionDigits: 2});
    fwTotalSheets.textContent = finalSheets.toLocaleString();
    fwTotalCost.textContent = formatCurrency(cost);
    fwWasteArea.textContent = wasteArea.toLocaleString(undefined, {minimumFractionDigits: 2, maximumFractionDigits: 2});
    fwEfficiency.textContent = eff.toFixed(1);
    
    // Heuristics
    if (totalArea === 0) {
        fwHeuristic.textContent = "Add components to start optimization.";
        fwHeuristic.className = "heuristic-text text-muted";
    } else if (eff < 75) {
        fwHeuristic.textContent = "Try reducing wastage by adjusting cutting patterns or standardizing dimensions.";
        fwHeuristic.className = "heuristic-text warning-text mt-1";
    } else {
        fwHeuristic.textContent = "Highly efficient layout utilizing full sheets.";
        fwHeuristic.className = "heuristic-text success-text mt-1";
    }
    
    // Update Table
    fwTbody.innerHTML = '';
    state.fwComponents.forEach(comp => {
        let dimStr = '';
        if(comp.type === 'Column') dimStr = `${comp.w}"x${comp.d}" x ${comp.h}'`;
        if(comp.type === 'Beam') dimStr = `${comp.w}"x${comp.d}" x ${comp.l}'`;
        if(comp.type === 'Slab') dimStr = `${comp.area} ft²`;
        
        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td><strong>${comp.type}</strong></td>
            <td>${dimStr}</td>
            <td>${comp.qty}</td>
            <td>${comp.areaUnit.toFixed(2)}</td>
            <td><strong>${comp.totalArea.toFixed(2)}</strong></td>
            <td><button class="btn-remove btn-sm" onclick="removeFwComponent('${comp.id}')"><i data-lucide="x"></i></button></td>
        `;
        fwTbody.appendChild(tr);
    });
    lucide.createIcons();
}

// ============================================================================
// AI PPE DETECTION LOGIC
// ============================================================================

const ppeFileInput = document.getElementById('ppe-file');
const ppeFileNameDisplay = document.getElementById('ppe-file-name');

const ppeConfSlider = document.getElementById('ppe-conf-slider');
const ppeConfVal = document.getElementById('ppe-conf-val');
const btnDetectPpe = document.getElementById('btn-detect-ppe');
const ppeStatusPanel = document.getElementById('ppe-status-panel');

const ppePreviewImg = document.getElementById('ppe-preview-img');
const ppeEmptyPreview = document.getElementById('ppe-empty-preview');
const ppeCanvas = document.getElementById('ppe-canvas');
const ppeCtx = ppeCanvas.getContext('2d');
const ppeSpinner = document.getElementById('ppe-spinner');
const ppeResultsList = document.getElementById('ppe-results-list');

let ppeCurrentFile = null;
let ppeLastPredictions = [];

// Confidence Slider Logic
ppeConfSlider.addEventListener('input', (e) => {
    ppeConfVal.textContent = `${e.target.value}%`;
    if (ppeLastPredictions.length > 0) {
        renderPpeResults();
    }
});

// File Upload Logic
ppeFileInput.addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (file) {
        ppeCurrentFile = file;
        ppeFileNameDisplay.textContent = file.name;
        ppeFileNameDisplay.classList.remove('hidden');
        btnDetectPpe.disabled = false;
        
        ppeStatusPanel.classList.add('hidden');
        ppeStatusPanel.className = 'status-panel glass-panel hidden mt-1';
        
        const reader = new FileReader();
        reader.onload = (event) => {
            ppePreviewImg.src = event.target.result;
            ppePreviewImg.onload = () => {
                ppeEmptyPreview.classList.add('hidden');
                ppePreviewImg.classList.remove('hidden');
                
                ppeCtx.clearRect(0, 0, ppeCanvas.width, ppeCanvas.height);
                ppeLastPredictions = [];
                ppeResultsList.innerHTML = '<li class="empty-result">Ready for detection.</li>';
                matchPpeCanvasToImage();
            };
        };
        reader.readAsDataURL(file);
    }
});

function matchPpeCanvasToImage() {
    ppeCanvas.width = ppePreviewImg.clientWidth;
    ppeCanvas.height = ppePreviewImg.clientHeight;
}

window.addEventListener('resize', () => {
    if (ppeCurrentFile && !ppePreviewImg.classList.contains('hidden')) {
        matchPpeCanvasToImage();
        if (ppeLastPredictions.length > 0) renderPpeResults();
    }
});

// Detection Logic
btnDetectPpe.addEventListener('click', async () => {
    if (!ppeCurrentFile) {
        showPpeStatus('Please upload an image first.', true);
        return;
    }
    await detectPPE(ppeCurrentFile);
});

async function detectPPE(file) {
    try {
        ppeSpinner.classList.remove('hidden');
        btnDetectPpe.disabled = true;
        showPpeStatus('Sending image to AI for detection...', false);
        
        ppeCtx.clearRect(0, 0, ppeCanvas.width, ppeCanvas.height);
        ppeResultsList.innerHTML = '';
        
        const formData = new FormData();
        formData.append("file", file);
        
        const response = await fetch("https://detect.roboflow.com/chula-ai-1/21?api_key=GA1fs9ton6PY1wPhHbWQ", {
            method: "POST",
            body: formData
        });
        
        if (!response.ok) {
            throw new Error(`API returned ${response.status}: ${response.statusText}`);
        }
        
        const data = await response.json();
        const predictions = data.predictions || [];
        
        ppeLastPredictions = predictions;
        
        showPpeStatus(`Detection Complete. Found ${predictions.length} overall objects.`, false);
        renderPpeResults();
        
    } catch (err) {
        console.error("Detection Error:", err);
        showPpeStatus(`Detection failed: ${err.message}`, true);
        ppeResultsList.innerHTML = '<li class="empty-result">Failed. Try again.</li>';
    } finally {
        ppeSpinner.classList.add('hidden');
        btnDetectPpe.disabled = false;
    }
}

// Rendering Logic
function renderPpeResults() {
    ppeResultsList.innerHTML = '';
    matchPpeCanvasToImage();
    ppeCtx.clearRect(0, 0, ppeCanvas.width, ppeCanvas.height);
    
    const threshold = Number(ppeConfSlider.value) / 100;
    const natWidth = ppePreviewImg.naturalWidth;
    const natHeight = ppePreviewImg.naturalHeight;
    const clientWidth = ppePreviewImg.clientWidth;
    const clientHeight = ppePreviewImg.clientHeight;
    
    const scaleX = clientWidth / natWidth;
    const scaleY = clientHeight / natHeight;
    let validCount = 0;

    ppeLastPredictions.forEach(pred => {
        if (pred.confidence >= threshold) {
            validCount++;
            
            const boxW = pred.width * scaleX;
            const boxH = pred.height * scaleY;
            const boxX = (pred.x * scaleX) - (boxW / 2);
            const boxY = (pred.y * scaleY) - (boxH / 2);
            
            ppeCtx.beginPath();
            ppeCtx.lineWidth = 3;
            const color = getPpeClassColor(pred.class);
            ppeCtx.strokeStyle = color;
            ppeCtx.fillStyle = "rgba(255, 0, 0, 0.4)";
            
            ppeCtx.rect(boxX, boxY, boxW, boxH);
            ppeCtx.fill();
            ppeCtx.stroke();
            
            const labelText = `${pred.class} ${(pred.confidence * 100).toFixed(0)}%`;
            ppeCtx.fillStyle = color;
            ppeCtx.font = "14px 'Inter', sans-serif";
            const textWidth = ppeCtx.measureText(labelText).width;
            ppeCtx.fillRect(boxX - 1.5, boxY - 20, textWidth + 10, 20);
            
            ppeCtx.fillStyle = "#ffffff";
            ppeCtx.fillText(labelText, boxX + 4, boxY - 6);

            addPpeTextResult(pred.class, pred.confidence);
        }
    });
    
    if (validCount === 0) {
        ppeResultsList.innerHTML = '<li class="empty-result">No objects found above threshold.</li>';
    }
}

function addPpeTextResult(className, confValue) {
    const li = document.createElement('li');
    const nameSpan = document.createElement('span');
    nameSpan.textContent = className.charAt(0).toUpperCase() + className.slice(1);
    
    const pct = Math.round(confValue * 100);
    const scoreSpan = document.createElement('span');
    scoreSpan.textContent = `${pct}%`;
    scoreSpan.className = 'score-badge';
    
    if (pct < 60) scoreSpan.classList.add('low');
    else if (pct < 85) scoreSpan.classList.add('medium');
    
    li.appendChild(nameSpan);
    li.appendChild(scoreSpan);
    ppeResultsList.appendChild(li);
}

function showPpeStatus(msg, isError) {
    ppeStatusPanel.textContent = msg;
    ppeStatusPanel.classList.remove('hidden');
    if (isError) {
        ppeStatusPanel.classList.add('status-error');
        ppeStatusPanel.classList.remove('status-success');
    } else {
        ppeStatusPanel.classList.add('status-success');
        ppeStatusPanel.classList.remove('status-error');
    }
}

function getPpeClassColor(clsName) {
    const colors = {
        'helmet': '#3b82f6',
        'vest': '#f59e0b',
        'goggles': '#10b981',
        'gloves': '#8b5cf6',
        'boots': '#ef4444'
    };
    return colors[clsName.toLowerCase()] || '#FF0000';
}

// ============================================================================
// WEBCAM PPE DETECTION LOGIC
// ============================================================================

const ppeSubTabBtns = document.querySelectorAll('#ppe-tab .sub-tab-btn');
const ppeSubViews = document.querySelectorAll('#ppe-tab .sub-view-content');

ppeSubTabBtns.forEach(btn => {
    btn.addEventListener('click', () => {
        ppeSubTabBtns.forEach(b => b.classList.remove('active', 'btn-accent'));
        btn.classList.add('active', 'btn-accent');
        const targetId = btn.dataset.target;
        
        if (targetId === 'ppe-webcam-view') {
            window.location.href = 'standalone_webcam.html';
            return;
        }

        ppeSubViews.forEach(view => {
            if (view.id === targetId) {
                view.classList.add('active');
                view.classList.remove('hidden');
            } else {
                view.classList.remove('active');
                view.classList.add('hidden');
            }
        });
    });
});

document.addEventListener("DOMContentLoaded", () => {
    const btnStartWebcam = document.getElementById("btn-start-webcam");
    const btnStopWebcam = document.getElementById("btn-stop-webcam");

    const browserNotifyToggle = document.getElementById("browserNotifyToggle");
    if (browserNotifyToggle) {
        browserNotifyToggle.addEventListener("change", (e) => {
            if (e.target.checked && "Notification" in window) {
                if (Notification.permission !== "granted" && Notification.permission !== "denied") {
                    Notification.requestPermission();
                }
            }
        });
    }

    if (btnStartWebcam) {
        btnStartWebcam.addEventListener("click", () => {
            btnStartWebcam.disabled = true;
            if(btnStopWebcam) btnStopWebcam.disabled = false;
            startWebcam();
        });
    }

    if (btnStopWebcam) {
        btnStopWebcam.addEventListener("click", () => {
            if(btnStartWebcam) btnStartWebcam.disabled = false;
            btnStopWebcam.disabled = true;
            
            const video = document.getElementById("webcamVideo");
            if (video && video.srcObject) {
                video.srcObject.getTracks().forEach(track => track.stop());
                video.srcObject = null;
            }
            if (video && video.dataset.intervalId) {
                clearInterval(Number(video.dataset.intervalId));
            }
            const canvas = document.getElementById("overlayCanvas");
            if (canvas) {
                const ctx = canvas.getContext("2d");
                ctx.clearRect(0, 0, canvas.width, canvas.height);
            }
        });
    }
    
    // Auto stop camera if jumping out of PPE tab entirely
    const mainTabBtns = document.querySelectorAll('.tab-btn');
    mainTabBtns.forEach(btn => {
        btn.addEventListener('click', () => {
            const targetId = btn.dataset.target;
            if (targetId !== 'ppe-tab' && btnStopWebcam && !btnStopWebcam.disabled) {
                btnStopWebcam.click(); 
            }
        });
    });
});

async function startWebcam() {
  try {
    const video = document.getElementById("webcamVideo");
    
    const stream = await navigator.mediaDevices.getUserMedia({
      video: true,
      audio: false
    });

    video.srcObject = stream;
    await video.play();

    startDetectionLoop(video);

  } catch (error) {
    console.error("Camera error:", error);
    alert("Camera access denied or not available");
    const btnStartWebcam = document.getElementById("btn-start-webcam");
    const btnStopWebcam = document.getElementById("btn-stop-webcam");
    if(btnStartWebcam) btnStartWebcam.disabled = false;
    if(btnStopWebcam) btnStopWebcam.disabled = true;
  }
}

function startDetectionLoop(video) {
  const canvas = document.createElement("canvas");
  const ctx = canvas.getContext("2d");

  const intervalId = setInterval(async () => {
    if (video.videoWidth === 0) return;
    
    canvas.width = video.videoWidth;
    canvas.height = video.videoHeight;

    ctx.drawImage(video, 0, 0);

    canvas.toBlob(async (blob) => {
      if(!blob) return;

      const formData = new FormData();
      formData.append("file", blob);

      try {
          const response = await fetch(
            "https://detect.roboflow.com/chula-ai-1/21?api_key=GA1fs9ton6PY1wPhHbWQ",
            {
              method: "POST",
              body: formData
            }
          );

          if(response.ok) {
              const result = await response.json();
              drawBoxes(result, video);
              if (result && result.predictions) {
                  processDetections(result.predictions);
              }
          }
      } catch(err) {
          console.error("API error during webcam detection:", err);
      }
    }, "image/jpeg");
  }, 3000);
  
  video.dataset.intervalId = intervalId;
}

function drawBoxes(result, video) {
  const canvas = document.getElementById("overlayCanvas");
  if (!canvas) return;
  const ctx = canvas.getContext("2d");

  canvas.width = video.videoWidth;
  canvas.height = video.videoHeight;

  ctx.clearRect(0, 0, canvas.width, canvas.height);
  
  if(!result || !result.predictions) return;

  result.predictions.forEach(p => {
    ctx.strokeStyle = "red";
    ctx.lineWidth = 2;

    ctx.strokeRect(
      p.x - p.width / 2,
      p.y - p.height / 2,
      p.width,
      p.height
    );

    ctx.fillStyle = "red";
    ctx.font = "16px Arial";
    ctx.fillText(
      p.class + " " + (p.confidence * 100).toFixed(1) + "%",
      p.x - p.width / 2,
      p.y - p.height / 2 - 5
    );
  });
}

let lastAlertTime = 0;
const CONFIDENCE_THRESHOLD = 0.5;
let consecutiveViolations = 0;

function processDetections(predictions) {
    if (!predictions || predictions.length === 0) {
        consecutiveViolations = 0;
        return;
    }

    let hasPerson = false;
    let hasHelmet = false;

    // 1. Loop through all predictions safely
    predictions.forEach(p => {
        // Strict confidence threshold enforcement
        if (p.confidence >= CONFIDENCE_THRESHOLD) {
            if (p.class === "person") hasPerson = true;
            if (p.class === "helmet" || p.class === "hardhat") hasHelmet = true;
        }
    });

    // 2. Detection Logic: If person detected AND helmet NOT detected
    if (hasPerson && !hasHelmet) {
        consecutiveViolations++;
        // 6. Stability requirement: wait for stable detection (2 consecutive frames)
        if (consecutiveViolations >= 2) {
            triggerPPEAlert();
        }
    } else {
        // Reset if no violation found to prevent flickering alerts
        consecutiveViolations = 0;
    }
}

function triggerPPEAlert() {
    const now = Date.now();
    
    // 3. Anti-Spam System: ONE alert every 15 seconds
    if (now - lastAlertTime < 15000) return;
    
    // Set timestamp since trigger is valid
    lastAlertTime = now;

    const message = "Worker without helmet detected!";

    // 5. Sound Alert & UI Warning Box
    const alarmToggle = document.getElementById("alarmToggle");
    if (!alarmToggle || alarmToggle.checked) {
        const alarm = document.getElementById("alarmSound");
        if (alarm) {
            alarm.play().catch(e => console.log("Audio native blocking:", e));
        }

        const warning = document.getElementById("warningBox");
        if (warning) {
            warning.style.display = "block";
            setTimeout(() => {
                warning.style.display = "none";
            }, 3000); // UI visual warning flashes for 3s
        }
    }

    // 4. Notification Type: Browser API with alert() fallback
    const notifyToggle = document.getElementById("browserNotifyToggle");
    if (!notifyToggle || notifyToggle.checked) {
        if ("Notification" in window && Notification.permission === "granted") {
            new Notification("🚨 PPE Alert", { body: message });
        } else {
            alert(`🚨 PPE Alert\n${message}`);
        }
    }
}

// ============================================================================
// CONCRETE MIX CALCULATOR LOGIC
// ============================================================================

document.addEventListener("DOMContentLoaded", () => {
    const concInputs = [
        'concrete-l', 'concrete-w', 'concrete-h',
        'concrete-unit-select', 'concrete-ratio', 'concrete-bag-weight',
        'cost-cement', 'cost-sand', 'cost-agg'
    ];

    concInputs.forEach(id => {
        const el = document.getElementById(id);
        if (el) {
            el.addEventListener('input', calculateConcrete);
            el.addEventListener('change', calculateConcrete);
        }
    });

    const concWasteSlider = document.getElementById('concrete-waste-slider');
    if (concWasteSlider) {
        concWasteSlider.addEventListener('input', (e) => {
            document.getElementById('concrete-waste-val').textContent = e.target.value + '%';
            calculateConcrete();
        });
    }

    const concWcSlider = document.getElementById('concrete-wc-slider');
    if (concWcSlider) {
        concWcSlider.addEventListener('input', (e) => {
            document.getElementById('concrete-wc-val').textContent = Number(e.target.value).toFixed(2);
            calculateConcrete();
        });
    }

    // Presets
    document.getElementById('btn-preset-slab')?.addEventListener('click', () => {
        document.getElementById('concrete-l').value = 5.0;
        document.getElementById('concrete-w').value = 5.0;
        document.getElementById('concrete-h').value = 0.15;
        calculateConcrete();
    });
    document.getElementById('btn-preset-beam')?.addEventListener('click', () => {
        document.getElementById('concrete-l').value = 5.0;
        document.getElementById('concrete-w').value = 0.3;
        document.getElementById('concrete-h').value = 0.4;
        calculateConcrete();
    });
    document.getElementById('btn-preset-column')?.addEventListener('click', () => {
        document.getElementById('concrete-l').value = 0.3;
        document.getElementById('concrete-w').value = 0.3;
        document.getElementById('concrete-h').value = 3.0;
        calculateConcrete();
    });

    calculateConcrete();
});

function calculateConcrete() {
    const l = parseFloat(document.getElementById('concrete-l')?.value) || 0;
    const w = parseFloat(document.getElementById('concrete-w')?.value) || 0;
    const h = parseFloat(document.getElementById('concrete-h')?.value) || 0;
    const unitEl = document.getElementById('concrete-unit-select');
    const unit = unitEl ? unitEl.value : 'm';
    
    const ratioEl = document.getElementById('concrete-ratio');
    const ratioStr = ratioEl ? ratioEl.value : '1:2:4';
    
    const bagWeight = parseFloat(document.getElementById('concrete-bag-weight')?.value) || 50;
    const wastePct = parseFloat(document.getElementById('concrete-waste-slider')?.value) || 5;
    const wcRatio = parseFloat(document.getElementById('concrete-wc-slider')?.value) || 0.50;

    const costCm = parseFloat(document.getElementById('cost-cement')?.value) || 0;
    const costSnd = parseFloat(document.getElementById('cost-sand')?.value) || 0;
    const costAgg = parseFloat(document.getElementById('cost-agg')?.value) || 0;

    let wetVol = 0;
    if (l > 0 && w > 0 && h > 0) {
        wetVol = l * w * h;
    }

    // Convert to cubic meters for calculation internally if feet inputted
    if (unit === 'ft') {
        wetVol = wetVol * 0.0283168; 
    }

    const dryVol = wetVol * 1.54;
    const wasteMultiplier = 1 + (wastePct / 100);

    // Extract Ratio (e.g. 1:2:4 -> sum = 7)
    const parts = ratioStr.split(':').map(Number);
    const sum = parts.reduce((a, b) => a + b, 0);
    const rC = parts[0] || 1;
    const rS = parts[1] || 2;
    const rA = parts[2] || 4;

    const volC = (rC / sum) * dryVol * wasteMultiplier;
    const volS = (rS / sum) * dryVol * wasteMultiplier;
    const volA = (rA / sum) * dryVol * wasteMultiplier;

    // Cement parameters
    const cementDensity = 1440; // kg/m^3
    const cementKg = volC * cementDensity;
    const cementBags = Math.ceil(cementKg / bagWeight) || 0;

    // Water parameters
    const waterLiters = cementKg * wcRatio;

    // Display Conversions
    const displayVolS = unit === 'ft' ? (volS / 0.0283168) : volS;
    const displayVolA = unit === 'ft' ? (volA / 0.0283168) : volA;
    const displayWetVol = unit === 'ft' ? (wetVol / 0.0283168) : wetVol;
    const displayDryVol = unit === 'ft' ? (dryVol / 0.0283168) : dryVol;
    const displayVolC = unit === 'ft' ? (volC / 0.0283168) : volC;

    // Costs matched tightly to User Unit preference natively
    const totalCost = (cementBags * costCm) + (displayVolS * costSnd) + (displayVolA * costAgg);

    const uiLabel = unit === 'ft' ? 'ft³' : 'm³';
    
    // Write UI Overlays
    document.querySelectorAll('#concrete-tab .unit-label').forEach(el => el.textContent = uiLabel);

    const wetOut = document.getElementById('concrete-out-wet');
    if (wetOut) wetOut.innerHTML = `${displayWetVol.toFixed(2)} <span style="font-size:1rem" class="unit-label">${uiLabel}</span>`;
    
    const dryOut = document.getElementById('concrete-out-dry');
    if (dryOut) dryOut.textContent = displayDryVol.toFixed(2);
    
    const bagOut = document.getElementById('concrete-out-cement-bags');
    if (bagOut) bagOut.textContent = `${cementBags} Bags`;
    
    const kgOut = document.getElementById('concrete-out-cement-kg');
    if (kgOut) kgOut.textContent = cementKg.toFixed(2);
    
    const volCOut = document.getElementById('concrete-out-cement-vol');
    if (volCOut) volCOut.textContent = displayVolC.toFixed(2); 
    
    const sandOut = document.getElementById('concrete-out-sand');
    if (sandOut) sandOut.innerHTML = `${displayVolS.toFixed(2)} <span class="unit-label">${uiLabel}</span>`;
    
    const aggOut = document.getElementById('concrete-out-agg');
    if (aggOut) aggOut.innerHTML = `${displayVolA.toFixed(2)} <span class="unit-label">${uiLabel}</span>`;
    
    const waterOut = document.getElementById('concrete-out-water');
    if (waterOut) waterOut.textContent = `${Math.ceil(waterLiters).toLocaleString()} Liters`;
    
    const costOut = document.getElementById('concrete-out-cost');
    if (costOut) costOut.textContent = `$${totalCost.toLocaleString(undefined, {minimumFractionDigits: 2, maximumFractionDigits: 2})}`;
}
