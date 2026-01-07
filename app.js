let erpData = new Map(); // Chave -> CFOP
let returnNotes = []; // XMLs identificados como devolução
let originalNotes = new Map(); // Chave -> XML (Notas Referenciadas)
let cancelledKeys = new Set();
let erpTaxData = {
    'ICMS': new Map(),
    'IPI': new Map(),
    'PIS': new Map(),
    'COFINS': new Map(),
    'ST': new Map()
};

// Função auxiliar para converter strings de moeda para float de forma robusta
function parseCurrency(val) {
    if (typeof val === 'number') return val;
    if (!val) return 0;
    const str = String(val).trim();
    // Se tem vírgula, assume formato BR (1.234,56)
    if (str.includes(',')) {
        return parseFloat(str.replace(/\./g, '').replace(',', '.'));
    }
    // Se não tem vírgula, assume que o ponto já é o decimal (1234.56)
    return parseFloat(str);
}

// Função para dar feedback visual de "Carregado" nos botões
function setLoadedStyle(btnId, colorClass) {
    const btn = document.getElementById(btnId);
    if (!btn) return;
    
    // Remove classes de estado inicial
    btn.classList.remove('text-slate-600', 'border-slate-100', 'border-dashed', 'text-indigo-600', 'border-indigo-100', 'text-emerald-600', 'border-emerald-100', 'text-orange-600', 'border-orange-100');
    
    // Adiciona classes de sucesso baseado na cor desejada
    const colors = {
        purple: ['bg-purple-100', 'text-purple-700', 'border-purple-300'],
        indigo: ['bg-indigo-100', 'text-indigo-700', 'border-indigo-300'],
        emerald: ['bg-emerald-100', 'text-emerald-700', 'border-emerald-300'],
        orange: ['bg-orange-100', 'text-orange-700', 'border-orange-300']
    };
    
    const classes = colors[colorClass] || colors.purple;
    btn.classList.add(...classes);
    
    // Troca o ícone ou adiciona um check se for botão pequeno
    const icon = btn.querySelector('i');
    if (icon && !btn.classList.contains('py-6')) {
        icon.className = 'fas fa-check-circle ml-2';
    }
}

// Controle de Interface (Abas)
function switchTab(tabId) {
    // 1. Esconde ABSOLUTAMENTE tudo antes de mostrar o novo
    const allContents = ['tab-import', 'tab-audit', 'tab-diag'];
    allContents.forEach(id => {
        const el = document.getElementById(id);
        if (el) {
            el.classList.add('hidden');
            el.style.display = 'none';
        }
    });
    
    // 2. Reseta botões
    const allButtons = ['btn-tab-import', 'btn-tab-audit', 'btn-tab-diag'];
    allButtons.forEach(id => {
        const btn = document.getElementById(id);
        if (btn) {
            btn.className = "px-6 py-3 text-sm font-bold text-slate-500 hover:text-indigo-600 transition-all flex items-center gap-2";
        }
    });

    // 3. Mostra o conteúdo selecionado
    const activeContent = document.getElementById(tabId);
    if (activeContent) {
        activeContent.classList.remove('hidden');
        activeContent.style.display = 'block';
    }

    // 4. Ativa o botão correspondente
    const activeBtn = document.getElementById(`btn-${tabId}`);
    if (activeBtn) {
        const color = tabId === 'tab-diag' ? 'text-amber-600 border-amber-600' : 'text-indigo-600 border-indigo-600';
        activeBtn.className = `px-6 py-3 text-sm font-bold ${color} border-b-2 bg-white transition-all flex items-center gap-2`;
    }
}

function renderDiagnostico() {
    const tbody = document.getElementById('diag-erp-body');
    const taxType = document.getElementById('diag-tax-filter').value;
    if (!tbody) return;

    let html = '';
    const map = erpTaxData[taxType];

    if (!map || map.size === 0) {
        tbody.innerHTML = `<tr><td colspan="5" class="p-10 text-center text-slate-400">Nenhum dado de ${taxType} carregado.</td></tr>`;
        return;
    }

    map.forEach((items, nf) => {
        items.forEach(item => {
            const searchKey = `${nf}_${item.vProd.toFixed(2)}`;
            html += `
                <tr class="hover:bg-amber-50/50">
                    <td class="px-4 py-2 font-bold text-slate-700">${nf}</td>
                    <td class="px-4 py-2 text-slate-500 font-mono text-[10px] bg-slate-50">${searchKey}</td>
                    <td class="px-4 py-2 text-slate-600">${item.cProd}</td>
                    <td class="px-4 py-2 text-right font-mono text-amber-700">R$ ${item.vTax.toFixed(2)}</td>
                    <td class="px-4 py-2 text-right text-slate-400">R$ ${item.vProd.toFixed(2)}</td>
                </tr>`;
        });
    });
    tbody.innerHTML = html;
}

const isDevolucao = (cfop) => {
    const c = String(cfop || '').replace(/\D/g, '');
    if (!c) return false;
    return c.startsWith('12') || c.startsWith('22') || c.startsWith('52') || c.startsWith('62') || 
           c.startsWith('141') || c.startsWith('241') || c.startsWith('541') || c.startsWith('641') ||
           c.startsWith('166') || c.startsWith('266');
};



// 1. Processar Planilha ERP (Passo 1 - Registros)
document.addEventListener('DOMContentLoaded', () => {
    const erpFileInput = document.getElementById('erp-file');
    if (erpFileInput) {
        erpFileInput.addEventListener('change', async (e) => {
            const file = e.target.files[0];
            if (!file) return;

            const status = document.getElementById('status-erp');
            if (status) {
                status.textContent = 'Processando...';
                status.className = 'px-3 py-1 rounded-full text-xs font-bold bg-yellow-100 text-yellow-600 animate-pulse';
            }

            try {
                const data = await file.arrayBuffer();
                const workbook = XLSX.read(data, { type: 'array' });
                const rows = XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]], { header: 1, raw: false });
                
                erpData.clear();
                let currentCfop = '---';
                let count = 0;

                rows.forEach(row => {
                    if (!row || !Array.isArray(row)) return;
                    
                    // CFOP na Coluna 10 (índice 9)
                    const cell10 = String(row[9] || '').trim().replace(/\D/g, '');
                    if (cell10.length === 4) currentCfop = cell10;

                    // Busca Chave de Acesso
                    const rowText = row.join(' ').toUpperCase();
                    if (rowText.includes('CHAVE')) {
                        const clean = rowText.replace(/\D/g, '');
                        const matches = clean.match(/\d{44}/g);
                        if (matches && isDevolucao(currentCfop)) {
                            matches.forEach(m => {
                                erpData.set(m, currentCfop);
                                count++;
                            });
                        }
                    }
                });

                if (count > 0) {
                    if (status) {
                        status.className = 'px-3 py-1 rounded-full text-xs font-bold bg-indigo-100 text-indigo-600';
                        status.textContent = `ERP: ${erpData.size} notas`;
                    }
                    setLoadedStyle('btn-erp-file', 'indigo');
                    runAuditoria();
                } else {
                    alert("Nenhuma chave de devolução encontrada. Verifique se o CFOP de devolução está na coluna 10.");
                }
            } catch (err) {
                alert("Erro ao ler planilha: " + err.message);
            }
        });
    }

    // Ouvintes para Relatórios de Impostos (SKL)
    ['icms', 'ipi', 'pis', 'cofins', 'st'].forEach(tax => {
        const input = document.getElementById(`erp-tax-${tax}`);
        if (input) {
            input.addEventListener('change', async (e) => {
                const file = e.target.files[0];
                if (!file) return;
                
                const taxType = tax.toUpperCase();

                try {
                    const data = await file.arrayBuffer();
                    const workbook = XLSX.read(data, { type: 'array' });
                    const sheet = workbook.Sheets[workbook.SheetNames[0]];
                    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });
                    
                    console.log(`[DEBUG] Lendo relatório ${taxType}. Total de linhas: ${rows.length}`);
                    
                    erpTaxData[taxType].clear();
                    let currentNF = '';
                    let countItems = 0;

                    // Feedback visual no botão
                    setLoadedStyle(`btn-${tax.toLowerCase()}`, 'purple');

                    rows.forEach((row, index) => {
                        if (!row || !Array.isArray(row)) return;
                        
                        const rowStr = row.map(c => String(c || '').trim());
                        
                        // 1. Busca a NF e CFOP (Padrão Sage SLK)
                        // Estrutura: [Série] [Número NF] [CFOP] [Nome Cliente]
                        // O CFOP é o número de 4 dígitos que vem ANTES do nome do cliente (texto longo)
                        for(let i=1; i < rowStr.length - 1; i++) {
                            const val = rowStr[i];
                            const nextVal = rowStr[i+1];
                            const afterNext = i + 2 < rowStr.length ? rowStr[i+2] : '';
                            
                            const isValNF = /^\d+$/.test(val);
                            const isNextCFOP = /^[1256]\d{3}$/.test(nextVal);
                            
                            // No Sage, após o CFOP geralmente vem o nome do cliente (contém letras)
                            const isAfterNextClient = /[A-Z]/.test(afterNext);

                            if (isValNF && isNextCFOP && isAfterNextClient) {
                                currentNF = val.replace(/^0+/, '');
                                break;
                            } 
                            // Caso não tenha o nome do cliente na mesma linha, mas o próximo valor 
                            // seja claramente um CFOP e o atual um número
                            else if (isValNF && isNextCFOP && !/^\d+$/.test(afterNext) && afterNext !== '') {
                                currentNF = val.replace(/^0+/, '');
                                break;
                            }
                        }

                        // 2. Identifica linha de item
                        const cellA = rowStr[0] || '';
                        if (cellA.includes('-') && !cellA.toUpperCase().startsWith('TOTAL') && currentNF) {
                            const cProd = cellA.split('-')[0].replace(/\D/g, '').replace(/^0+/, '');
                            const vProdErp = parseCurrency(row[1]);
                            const taxVal = parseCurrency(row[8]);

                            if (!isNaN(taxVal)) {
                                if (!erpTaxData[taxType].has(currentNF)) erpTaxData[taxType].set(currentNF, []);
                                erpTaxData[taxType].get(currentNF).push({ 
                                    cProd, 
                                    vTax: taxVal, 
                                    vProd: isNaN(vProdErp) ? 0 : vProdErp 
                                });
                                countItems++;
                            }
                        }
                    });

                    console.log(`[DEBUG] Carga finalizada: ${erpTaxData[taxType].size} NFs e ${countItems} itens processados.`);
                    renderDiagnostico();
                    runAuditoria();
                } catch (err) { 
                    console.error(`[ERRO] Falha ao ler SLK ${taxType}:`, err);
                }
            });
        }
    });
});

// 2. Processar XMLs de Entrada
document.getElementById('xml-entries')?.addEventListener('change', async (e) => {
    const files = Array.from(e.target.files);
    for (const file of files) {
        const text = await file.text();
        const parser = new DOMParser();
        const xml = parser.parseFromString(text, "text/xml");
        const chave = xml.getElementsByTagName('chNFe')[0]?.textContent;

        if (checkCancellation(xml)) {
            if (chave) {
                cancelledKeys.add(chave);
                returnNotes = returnNotes.filter(n => n.chave !== chave);
            }
            continue;
        }

        if (chave && cancelledKeys.has(chave)) continue;

        const natOp = xml.getElementsByTagName('natOp')[0]?.textContent?.toUpperCase() || "";
        const detList = Array.from(xml.getElementsByTagName('det'));
        const temCfopDevolucao = detList.some(det => isDevolucao(det.getElementsByTagName('CFOP')[0]?.textContent));

        if (natOp.includes("DEVOLUC") || temCfopDevolucao) {
            const chave = xml.getElementsByTagName('chNFe')[0]?.textContent;
            if (chave && !returnNotes.find(n => n.chave === chave)) {
                returnNotes.push({ chave, xml });
            }
        }
    }
    if (files.length > 0) setLoadedStyle('btn-xml-entries', 'emerald');
    runAuditoria();
});

// 4. Carregar XMLs Referenciados
document.getElementById('xml-refs')?.addEventListener('change', async (e) => {
    const files = Array.from(e.target.files);
    for (const file of files) {
        const text = await file.text();
        const parser = new DOMParser();
        const xml = parser.parseFromString(text, "text/xml");
        const chave = xml.getElementsByTagName('chNFe')[0]?.textContent;

        if (checkCancellation(xml)) {
            if (chave) {
                cancelledKeys.add(chave);
                originalNotes.delete(chave);
            }
            continue;
        }

        if (chave && !cancelledKeys.has(chave)) originalNotes.set(chave, xml);
    }
    if (files.length > 0) setLoadedStyle('btn-xml-refs', 'orange');
    runAuditoria();
});

function copyToClipboard(text, btn) {
    navigator.clipboard.writeText(text).then(() => {
        const icon = btn.querySelector('i');
        const originalClass = icon.className;
        icon.className = 'fas fa-check text-emerald-500';
        setTimeout(() => { icon.className = originalClass; }, 1000);
    });
}

function checkCancellation(xml) {
    const cStat = xml.getElementsByTagName('cStat')[0]?.textContent;
    const tpEvento = xml.getElementsByTagName('tpEvento')[0]?.textContent;
    const xEvento = xml.getElementsByTagName('xEvento')[0]?.textContent?.toUpperCase();
    
    return cStat === '101' || tpEvento === '110111' || xEvento?.includes('CANCELAMENTO');
}

let portalWindow = null;

function openPortalAndCopy(chave, btn) {
    // 1. Copia para a área de transferência
    navigator.clipboard.writeText(chave).then(() => {
        // Feedback visual no botão
        const icon = btn.querySelector('i');
        const originalClass = icon.className;
        icon.className = 'fas fa-check text-emerald-400';
        btn.classList.replace('bg-indigo-600', 'bg-emerald-50');
        
        setTimeout(() => {
            icon.className = originalClass;
            btn.classList.replace('bg-emerald-50', 'bg-indigo-600');
        }, 2000);

        // 2. Fecha janela anterior se existir
        if (portalWindow && !portalWindow.closed) {
            portalWindow.close();
        }

        // 3. Abre o portal em uma janela suspensa (Popup)
        const width = 1100;
        const height = 700;
        const left = (window.screen.width / 2) - (width / 2);
        const top = (window.screen.height / 2) - (height / 2);
        
        portalWindow = window.open(
            'https://www.nfe.fazenda.gov.br/portal/consultaRecaptcha.aspx?tipoConsulta=resumo&tipoConteudo=7PhJ+gAVw2g=', 
            'PortalNFe', 
            `width=${width},height=${height},top=${top},left=${left},scrollbars=yes,resizable=yes`
        );
    });
}

function closePortal() {
    if (portalWindow && !portalWindow.closed) {
        portalWindow.close();
        portalWindow = null;
    }
}

function processNextPending(btn) {
    const modal = btn.closest('.fixed');
    const rows = Array.from(modal.querySelectorAll('.group'));
    const nextRow = rows.find(row => !row.dataset.processed);
    
    if (nextRow) {
        const chave = nextRow.dataset.chave;
        const rowBtn = nextRow.querySelector('button');
        openPortalAndCopy(chave, rowBtn);
        nextRow.dataset.processed = "true";
        nextRow.classList.add('opacity-40', 'bg-slate-100');
        
        // Atualiza contador no topo
        const counter = modal.querySelector('#pending-counter');
        const remaining = rows.filter(r => !r.dataset.processed).length;
        if (counter) counter.textContent = `${remaining} RESTANTES`;
        
        if (remaining === 0) {
            alert("Todas as notas da lista foram processadas!");
        }
    }
}

function processNextPending(btn) {
    const modal = btn.closest('.fixed');
    const rows = Array.from(modal.querySelectorAll('.group'));
    const nextRow = rows.find(row => !row.dataset.processed);
    
    if (nextRow) {
        const chave = nextRow.dataset.chave;
        const rowBtn = nextRow.querySelector('button');
        openPortalAndCopy(chave, rowBtn);
        nextRow.dataset.processed = "true";
        nextRow.classList.add('opacity-40', 'bg-slate-100');
        
        // Atualiza contador no topo
        const counter = modal.querySelector('#pending-counter');
        const remaining = rows.filter(r => !r.dataset.processed).length;
        if (counter) counter.textContent = `${remaining} RESTANTES`;
        
        if (remaining === 0) {
            alert("Todas as notas da lista foram processadas!");
        }
    }
}

function showPendingNotes(type) {
    const pending = [];
    
    if (type === 'ORIGINAL') {
        returnNotes.forEach(note => {
            const refKey = note.xml.getElementsByTagName('refNFe')[0]?.textContent;
            if (refKey && !originalNotes.has(refKey) && !cancelledKeys.has(refKey)) {
                pending.push(refKey);
            }
        });
    } else {
        erpData.forEach((cfop, chave) => {
            const hasXml = returnNotes.some(n => n.chave === chave);
            if (!hasXml && !cancelledKeys.has(chave)) {
                pending.push(chave);
            }
        });
    }

    if (pending.length === 0) {
        alert(type === 'ORIGINAL' ? "Todas as notas referenciadas já foram carregadas!" : "Todos os XMLs de devolução do ERP já foram carregados!");
        return;
    }

    const modal = document.createElement('div');
    modal.className = 'fixed inset-0 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center z-[100] p-4';
    
    const title = type === 'ORIGINAL' ? 'Portal NFe: Originais Pendentes' : 'Portal NFe: Devoluções Pendentes';

    modal.innerHTML = `
        <div class="bg-white rounded-2xl shadow-2xl w-full max-w-3xl overflow-hidden animate-in fade-in zoom-in duration-200">
            <div class="p-5 border-b border-slate-100 flex items-center justify-between bg-indigo-600 text-white">
                <div>
                    <h3 class="text-lg font-black">${title}</h3>
                    <div class="flex items-center gap-3 mt-1">
                        <span id="pending-counter" class="bg-white/20 px-2 py-0.5 rounded text-[9px] font-bold">${new Set(pending).size} RESTANTES</span>
                        <p class="text-[9px] opacity-80 uppercase tracking-widest font-bold">Processamento em Massa</p>
                    </div>
                </div>
                <div class="flex items-center gap-2">
                    <button onclick="processNextPending(this)" class="px-4 py-2 bg-white text-indigo-600 rounded-lg text-xs font-black hover:bg-indigo-50 transition-all flex items-center gap-2 shadow-lg">
                        <i class="fas fa-bolt"></i> PRÓXIMA NOTA
                    </button>
                    <button onclick="closePortal(); this.closest('.fixed').remove()" class="text-white/60 hover:text-white transition-colors ml-4">
                        <i class="fas fa-times text-xl"></i>
                    </button>
                </div>
            </div>
            <div class="p-4 max-h-[70vh] overflow-y-auto bg-slate-50">
                <div class="grid grid-cols-1 gap-2">
                    ${Array.from(new Set(pending)).map(chave => `
                        <div class="flex items-center gap-3 p-2 bg-white rounded-lg border border-slate-200 hover:border-indigo-400 transition-all group shadow-sm" data-chave="${chave}">
                            <div class="flex-1 font-mono text-xs font-bold text-slate-500 group-hover:text-indigo-600 tracking-tighter">${chave}</div>
                            <button onclick="openPortalAndCopy('${chave}', this); this.closest('.group').dataset.processed='true'; this.closest('.group').classList.add('opacity-40', 'bg-slate-100');" class="w-10 h-10 bg-indigo-600 text-white rounded-lg hover:bg-indigo-700 transition-all shadow-sm flex items-center justify-center shrink-0">
                                <i class="fas fa-external-link-alt text-sm"></i>
                            </button>
                        </div>
                    `).join('')}
                </div>
            </div>
            <div class="p-4 bg-white border-t border-slate-100 flex justify-between items-center">
                <div class="flex items-center gap-2">
                    <span class="bg-indigo-100 text-indigo-700 px-2 py-1 rounded text-[10px] font-bold">${new Set(pending).size} PENDÊNCIAS</span>
                </div>
                <button onclick="closePortal(); this.closest('.fixed').remove()" class="px-6 py-2 bg-slate-100 text-slate-600 rounded-lg text-xs font-bold hover:bg-slate-200 transition-all uppercase">
                    Fechar
                </button>
            </div>
        </div>
    `;
    document.body.appendChild(modal);
}

function updatePendingCounters() {
    let origPending = 0;
    let retPending = 0;

    // Calcula originais pendentes
    returnNotes.forEach(note => {
        const refKey = note.xml.getElementsByTagName('refNFe')[0]?.textContent;
        if (refKey && !originalNotes.has(refKey) && !cancelledKeys.has(refKey)) {
            origPending++;
        }
    });

    // Calcula devoluções pendentes
    erpData.forEach((cfop, chave) => {
        const hasXml = returnNotes.some(n => n.chave === chave);
        if (!hasXml && !cancelledKeys.has(chave)) {
            retPending++;
        }
    });

    const elOrig = document.getElementById('count-orig-pending');
    const elRet = document.getElementById('count-ret-pending');
    const elTotal = document.getElementById('count-total-pending');
    
    if (elOrig) elOrig.textContent = origPending;
    if (elRet) elRet.textContent = retPending;
    if (elTotal) elTotal.textContent = origPending + retPending;
}

function runAuditoria() {
    updatePendingCounters();
    const tbody = document.getElementById('master-audit-body');
    if (!tbody) return;

    const filter = document.getElementById('audit-tax-filter')?.value || 'ALL';
    const showTax = (tax) => filter === 'ALL' || filter === tax;

    const allChaves = Array.from(new Set([...erpData.keys(), ...returnNotes.map(n => n.chave)]))
        .filter(chave => !cancelledKeys.has(chave));
    if (allChaves.length === 0) {
        tbody.innerHTML = '<tr><td colspan="25" class="p-20 text-center text-slate-300">Aguardando dados...</td></tr>';
        return;
    }

    // Atualiza cabeçalho da tabela dinamicamente
    const thead = tbody.closest('table').querySelector('thead');
    if (thead) {
        const tr1 = thead.querySelectorAll('tr')[0];
        const tr2 = thead.querySelectorAll('tr')[1];
        
        // Esconde/Mostra headers baseados no filtro
        const taxHeaders = {
            'ICMS': { h1: tr1.children[6], h2s: [tr2.children[0], tr2.children[1], tr2.children[2], tr2.children[3]] },
            'ST': { h1: tr1.children[7], h2s: [tr2.children[4], tr2.children[5], tr2.children[6], tr2.children[7]] },
            'IPI': { h1: tr1.children[8], h2s: [tr2.children[8], tr2.children[9], tr2.children[10], tr2.children[11]] },
            'PIS': { h1: tr1.children[9], h2s: [tr2.children[12], tr2.children[13], tr2.children[14], tr2.children[15]] },
            'COFINS': { h1: tr1.children[10], h2s: [tr2.children[16], tr2.children[17], tr2.children[18], tr2.children[19]] }
        };

        // Header do Status Geral (último do tr1)
        const globalStatusHeader = tr1.children[11];
        if (globalStatusHeader) globalStatusHeader.style.display = filter === 'ALL' ? '' : 'none';

        Object.entries(taxHeaders).forEach(([tax, els]) => {
            const display = (filter === 'ALL' || filter === tax) ? '' : 'none';
            if (els.h1) els.h1.style.display = display;
            els.h2s.forEach(h2 => { 
                if (h2) {
                    h2.style.display = display;
                    // Garante que o display da célula de dados (td) também siga isso
                    h2.classList.toggle('hidden', display === 'none');
                }
            });
        });
    }

    let fullHtml = '';
    allChaves.forEach(chave => {
        const dev = returnNotes.find(n => n.chave === chave);
        
        // NF no padrão Sage: Modelo(2) + Série(3) + Número(9)
        // Usamos a substring da chave para garantir o match com o ERP
        // NF no padrão Sage: Modelo(2) + Série(3) + Número(9)
        const nNF_Longa = chave.substring(20, 34).replace(/^0+/, '');
        // O número curto deve vir do XML se disponível, senão da chave (posições 25-34)
        let nNF_Exibicao = (dev ? dev.xml.getElementsByTagName('nNF')[0]?.textContent : chave.substring(25, 34)).replace(/^0+/, '');
        
        // Se a nota for "23" mas a chave tiver "000000023", nNF_Exibicao será "23".
        // Se estiver mostrando "1546", é porque esses dígitos estão na chave processada.

        if (!dev) {
            fullHtml += `<tr class="bg-indigo-50/30 border-b border-indigo-100">
                <td class="p-3 border-r font-bold text-left bg-white w-20">
                    <div class="flex items-center gap-1 text-indigo-600">
                        ${nNF_Exibicao}
                        <button onclick="copyToClipboard('${nNF_Exibicao}', this)" class="text-slate-300 hover:text-indigo-500 transition-colors"><i class="fas fa-copy"></i></button>
                    </div>
                    <div class="text-[8px] text-slate-400 mt-1 font-mono">ID: ${nNF_Longa}</div>
                </td>
                <td class="p-3 border-r font-mono text-[10px] text-slate-700 bg-white">
                    <div class="flex items-center gap-2">
                        <span class="font-bold">${chave}</span>
                        <button onclick="copyToClipboard('${chave}', this)" class="text-slate-300 hover:text-indigo-500 transition-colors"><i class="fas fa-copy"></i></button>
                    </div>
                </td>
                <td colspan="3" class="p-4 text-center text-indigo-500 italic bg-indigo-50/20">Aguardando XML...</td>`;
            
            ['ICMS', 'ST', 'IPI', 'PIS', 'COFINS'].forEach(type => {
                if (!showTax(type)) return;
                // Tenta buscar no ERP por qualquer um dos formatos
                const erpItems = erpTaxData[type].get(nNF_Longa) || erpTaxData[type].get(nNF_Exibicao) || [];
                const total = erpItems.reduce((acc, i) => acc + i.vTax, 0);
                fullHtml += `<td class="px-1 py-2 text-right border-r text-slate-200 text-[10px]">---</td><td class="px-1 py-2 text-right border-r text-slate-200 text-[9px]">---</td><td class="px-1 py-2 text-right border-r text-slate-200 text-[9px]">${total > 0 ? total.toFixed(2) : '---'}</td><td class="px-1 py-2 text-center border-r text-slate-200 text-[10px]">---</td>`;
            });
            fullHtml += `</tr>`;
            return;
        }

        const itemsDev = Array.from(dev.xml.getElementsByTagName('det'));
        const refKey = dev.xml.getElementsByTagName('refNFe')[0]?.textContent;
        const origXml = refKey ? originalNotes.get(refKey) : null;

        itemsDev.forEach((itemDev, idx) => {
            const prod = itemDev.getElementsByTagName('prod')[0];
            const cProd = prod.getElementsByTagName('cProd')[0]?.textContent?.replace(/^0+/, '') || "---";
            const xProd = prod.getElementsByTagName('xProd')[0]?.textContent || "---";
            const qDev = parseFloat(prod.getElementsByTagName('qCom')[0]?.textContent || 0);
            const qCom = qDev;
            const vProd = parseFloat(prod.getElementsByTagName('vProd')[0]?.textContent || 0);
            const searchKeyXml = `${nNF_Exibicao}_${vProd.toFixed(2)}`;
            const ncmDev = prod.getElementsByTagName('NCM')[0]?.textContent;
            let allTaxesOk = true;
            let taxesResults = [];
            
            let rowHtml = `<tr class="border-b border-slate-50 hover:bg-slate-50/50 transition-colors">`;
            
            // 1. Número da NF
            if (idx === 0) {
                rowHtml += `<td rowspan="${itemsDev.length}" class="p-2 border-r text-left font-bold text-slate-700 bg-white align-middle w-20">
                    <div class="flex items-center gap-1 text-[11px]">
                        ${nNF_Exibicao}
                        <button onclick="copyToClipboard('${nNF_Exibicao}', this)" class="text-slate-300 hover:text-indigo-500 transition-colors"><i class="fas fa-copy"></i></button>
                    </div>
                    <div class="text-[8px] text-slate-400 mt-1 font-mono">ID: ${nNF_Longa}</div>
                </td>`;
            }

            // 2. Chave de Acesso
            if (idx === 0) {
                rowHtml += `<td rowspan="${itemsDev.length}" class="p-2 border-r font-mono text-[10px] text-slate-700 bg-white align-middle">
                    <div class="flex items-center gap-2">
                        ${chave}
                        <button onclick="copyToClipboard('${chave}', this)" class="text-slate-300 hover:text-indigo-500 transition-colors"><i class="fas fa-copy"></i></button>
                    </div>
                </td>`;
            }

            rowHtml += `
                <td class="p-2 border-r text-[11px] text-slate-700">
                    <div class="font-bold">${xProd}</div>
                    <div class="flex gap-2 mt-1">
                        <span class="text-[9px] text-slate-400">Cod: ${cProd}</span>
                        <span class="text-[9px] bg-amber-50 text-amber-600 px-1 rounded border border-amber-100 font-mono">Chave: ${searchKeyXml}</span>
                    </div>
                </td>
                <td class="p-2 border-r text-center text-[11px] text-slate-700">${qCom.toFixed(0)}</td>
                <td class="p-2 border-r text-right text-[11px] text-slate-700">R$ ${vProd.toFixed(2)}</td>`

            if (!origXml) {
                rowHtml += `<td colspan="12" class="p-3 text-center bg-orange-50 text-orange-600 italic text-[10px]">Aguardando XML Original</td>`;
            } else {
                const itemsOrig = Array.from(origXml.getElementsByTagName('det'));
                const vUnDev = parseFloat(prod.getElementsByTagName('vUnCom')[0]?.textContent || 0).toFixed(2);
                const eanDev = prod.getElementsByTagName('cEAN')[0]?.textContent || "";

                // BUSCA INTELIGENTE DO ITEM
                const itemOrig = itemsOrig.find(io => {
                    const pO = io.getElementsByTagName('prod')[0];
                    const cO = pO.getElementsByTagName('cProd')[0].textContent.replace(/^0+/, '');
                    const cleanCO = cO.replace(/\D/g, '');
                    const ncmO = pO.getElementsByTagName('NCM')[0]?.textContent;
                    const vUnO = parseFloat(pO.getElementsByTagName('vUnCom')[0]?.textContent || 0);
                    const eanO = pO.getElementsByTagName('cEAN')[0]?.textContent || "";
                    const xO = pO.getElementsByTagName('xProd')[0].textContent.toUpperCase();
                    
                    const cleanCDev = cProd.replace(/^0+/, '');
                    const cleanCDevDigits = cleanCDev.replace(/\D/g, '');
                    const xD = xProd.toUpperCase();
                    
                    // 7. Busca por Palavras-Chave + Preço (Para descrições muito diferentes mas mesmo preço)
                    const keywordsD = xD.split(' ').filter(w => w.length > 3);
                    const keywordsO = xO.split(' ').filter(w => w.length > 3);
                    const commonKeywords = keywordsD.filter(w => keywordsO.includes(w));
                    const fuzzyMatch = commonKeywords.length >= 2 && Math.abs(vUnO - parseFloat(vUnDev)) < 0.01;

                    return (cO === cleanCDev) || // 1. Código exato
                           (cleanCO !== "" && cleanCO === cleanCDevDigits) || // 2. Código apenas números
                           (eanO !== "SEM GTIN" && eanO !== "" && eanO === eanDev) || // 3. EAN/GTIN
                           (xO === xD) || // 4. Descrição exata
                           (xO.includes(xD.slice(0, 20)) || xD.includes(xO.slice(0, 20))) || // 5. Início da descrição (20 chars)
                           (ncmO === ncmDev && Math.abs(vUnO - parseFloat(vUnDev)) < 0.01) || // 6. NCM + Preço Unitário
                           fuzzyMatch; // 7. Palavras-Chave + Preço Unitário
                });

                if (itemOrig) {
                    const pO = itemOrig.getElementsByTagName('prod')[0];
                    const qOrig = parseFloat(pO.getElementsByTagName('qCom')[0].textContent);
                    const fator = qDev / qOrig;

                    allTaxesOk = true;

                    ['ICMS', 'ST', 'IPI', 'PIS', 'COFINS'].forEach(type => {
                        // Busca o valor do imposto no XML de Devolução
                        let vDev = 0;
                        const impDev = itemDev.getElementsByTagName('imposto')[0];
                        const impDevol = itemDev.getElementsByTagName('impostoDevol')[0];
                        
                        // Mapeamento para tags XML
                        const xmlTag = type === 'ST' ? 'vICMSST' : 'v'+type;
                        
                        // Lógica especial para IPI: verifica também vIPIDevol
                        if (type === 'IPI' && impDevol) {
                            const vIpiDevol = impDevol.getElementsByTagName('vIPIDevol')[0]?.textContent;
                            if (vIpiDevol) vDev = parseFloat(vIpiDevol);
                        }

                        // Se vDev ainda é 0 (ou não era IPI), busca nas tags normais
                        if (vDev === 0) {
                            const taxNodeDev = impDev.getElementsByTagName(xmlTag)[0];
                            if (taxNodeDev) vDev = parseFloat(taxNodeDev.textContent);
                            else {
                                const nodes = impDev.getElementsByTagName('v'+type);
                                if (nodes.length > 0) vDev = parseFloat(nodes[0].textContent);
                            }
                        }

                        // Busca o valor do imposto no XML Original
                        let vOrigItem = 0;
                        const impOrig = itemOrig.getElementsByTagName('imposto')[0];
                        const taxNodeOrig = impOrig.getElementsByTagName(xmlTag)[0];
                        if (taxNodeOrig) vOrigItem = parseFloat(taxNodeOrig.textContent);
                        else {
                            const nodes = impOrig.getElementsByTagName(xmlTag);
                            if (nodes.length > 0) vOrigItem = parseFloat(nodes[0].textContent);
                        }
                        
                        const vEsp = vOrigItem * fator;

                        const vProdXml = parseFloat(prod.getElementsByTagName('vProd')[0]?.textContent || 0);

                        // Cruzamento via Chave Composta (Tenta ID Longo ou Número de Exibição)
                        const erpItems = erpTaxData[type].get(nNF_Longa) || erpTaxData[type].get(nNF_Exibicao) || [];
                        const erpItem = erpItems.find(i => Math.abs(i.vProd - vProdXml) < 0.1);
                        const vErp = erpItem ? erpItem.vTax : null;
                        
                        const dvVndOk = Math.abs(vDev - vEsp) < 0.05;
                        const dvErpOk = vErp !== null && Math.abs(vErp - vDev) < 0.05;
                        
                        // Regra simplificada para PIS e COFINS: se VND (vEsp) == ERP (vErp), está OK
                        let taxOk = dvVndOk && dvErpOk;
                        if ((type === 'PIS' || type === 'COFINS')) {
                            // Se ERP e VND forem iguais, considera correto (independente do valor na nota de devolução)
                            taxOk = (vErp !== null && Math.abs(vErp - vEsp) < 0.01);
                        }
                        
                        // Se estiver filtrando um imposto específico, allTaxesOk depende apenas dele
                        if (filter === 'ALL') {
                            if (!taxOk) allTaxesOk = false;
                        } else if (filter === type) {
                            allTaxesOk = taxOk;
                        }

                        if (showTax(type)) {
                            rowHtml += `
                                <td class="px-1 py-2 text-right border-r ${dvVndOk ? 'text-slate-600' : 'text-red-600 font-bold bg-red-50'} text-[10px]">${vDev.toFixed(2)}</td>
                                <td class="px-1 py-2 text-right border-r text-slate-400 text-[9px]">${vEsp.toFixed(2)}</td>
                                <td class="px-1 py-2 text-right border-r text-[9px] ${vErp === null ? 'text-slate-200' : (dvErpOk ? 'text-purple-600 font-bold' : 'text-red-500 font-black animate-pulse bg-red-50')}">${vErp !== null ? vErp.toFixed(2) : '---'}</td>
                                <td class="px-1 py-2 text-center border-r bg-white">
                                    <i class="fas ${taxOk ? 'fa-check-circle text-emerald-500' : 'fa-triangle-exclamation text-amber-500'} text-[10px]"></i>
                                </td>`;
                        }
                        taxesResults.push(taxOk);
                    });

                    // Coluna Status Geral (só aparece em "Ver Todos")
                    if (filter === 'ALL') {
                        const allOk = taxesResults.every(r => r === true);
                        rowHtml += `
                            <td class="px-1 py-2 text-center bg-slate-50">
                                <i class="fas ${allOk ? 'fa-check-double text-emerald-600' : 'fa-xmark-circle text-red-400'} text-sm"></i>
                            </td>`;
                    }
                } else { 
                    const colSpan = filter === 'ALL' ? 21 : 5;
                    rowHtml += `<td colspan="${colSpan}" class="p-3 text-center bg-red-50 text-red-600 text-[10px]">Item não achado no Original</td>`; 
                }
            }
            rowHtml += `</tr>`;
            fullHtml += rowHtml;
        });
    });
    tbody.innerHTML = fullHtml;
}