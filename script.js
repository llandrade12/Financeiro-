let workbookData = null;
let processedData = null;
let currentSortOrder = 'asc'; // 'asc' ou 'desc'

document.addEventListener('DOMContentLoaded', () => {
    setupEventListeners();
    console.log('Sistema carregado com sucesso!');
});

function setupEventListeners() {
    const fileInput = document.getElementById('fileInput');
    const processBtn = document.getElementById('processBtn');
    const exportPdfBtn = document.getElementById('exportPdfBtn');
    const clearBtn = document.getElementById('clearBtn');

    if (fileInput) fileInput.addEventListener('change', handleFileSelect);

    const fileLabel = document.querySelector('.file-label');
    if (fileLabel) {
        fileLabel.addEventListener('dragover', (e) => {
            e.preventDefault();
            fileLabel.style.background = 'rgba(37, 99, 235, 0.1)';
        });

        fileLabel.addEventListener('dragleave', () => {
            fileLabel.style.background = '#f1f5f9';
        });

        fileLabel.addEventListener('drop', (e) => {
            e.preventDefault();
            fileLabel.style.background = '#f1f5f9';
            const files = e.dataTransfer.files;
            if (files.length > 0 && fileInput) {
                fileInput.files = files;
                handleFileSelect();
            }
        });
    }

    // Buttons
    if (processBtn) processBtn.addEventListener('click', processData);
    if (exportPdfBtn) exportPdfBtn.addEventListener('click', exportToPDF);
    if (clearBtn) clearBtn.addEventListener('click', clearData);

    // Sort listener
    const sortDateCol = document.getElementById('sortDateCol');
    if (sortDateCol) {
        sortDateCol.addEventListener('click', toggleSortOrder);
    }
}

function toggleSortOrder() {
    if (!processedData) return;
    
    currentSortOrder = currentSortOrder === 'asc' ? 'desc' : 'asc';
    
    const sortIcon = document.getElementById('sortIcon');
    if (sortIcon) {
        sortIcon.textContent = currentSortOrder === 'asc' ? '🔼' : '🔽';
    }
    
    populateClientsUntil12Table();
}

function handleFileSelect() {
    const fileInput = document.getElementById('fileInput');
    if (!fileInput || !fileInput.files[0]) return;

    const file = fileInput.files[0];
    const reader = new FileReader();

    reader.onload = (e) => {
        try {
            const data = new Uint8Array(e.target.result);
            
            if (typeof XLSX === 'undefined') {
                alert('Erro: Biblioteca XLSX não foi carregada. Tente recarregar a página.');
                return;
            }

            const workbook = XLSX.read(data, { 
                type: 'array',
                cellDates: true
            });
            
            workbookData = workbook;
            const processBtn = document.getElementById('processBtn');
            if (processBtn) processBtn.disabled = false;
            
            alert(`Arquivo carregado com sucesso!\nPlanilhas encontradas: ${workbook.SheetNames.join(', ')}`);
        } catch (error) {
            alert('Erro ao carregar o arquivo: ' + error.message);
            console.error('Erro ao carregar arquivo:', error);
        }
    };

    reader.onerror = () => {
        alert('Erro ao ler o arquivo');
    };

    reader.readAsArrayBuffer(file);
}

function processData() {
    if (!workbookData) {
        alert('Por favor, carregue um arquivo primeiro');
        return;
    }

    showLoading(true);

    setTimeout(() => {
        try {
            let sheetName = 'Planilha Atual';
            if (!workbookData.Sheets[sheetName]) {
                sheetName = workbookData.SheetNames[0];
            }

            const sheet = workbookData.Sheets[sheetName];
            const jsonData = XLSX.utils.sheet_to_json(sheet, { raw: true, defval: "" });

            if (jsonData.length === 0) {
                alert('A planilha está vazia');
                showLoading(false);
                return;
            }

            processedData = processFinancialData(jsonData);

            displayResults();
            showLoading(false);
            const exportPdfBtn = document.getElementById('exportPdfBtn');
            if (exportPdfBtn) exportPdfBtn.disabled = false;
        } catch (error) {
            alert('Erro ao processar dados: ' + error.message);
            console.error('Erro ao processar:', error);
            showLoading(false);
        }
    }, 500);
}

function processFinancialData(rawData) {
    const monthlyData = {};
    const statusByPeriod = {};

    rawData.forEach((row, index) => {
        if (!row['Cliente'] || row['Cliente'].toString().trim() === '') return;

        try {            const dataInicialStr = row['Data inicial'];
            let date = null;

            if (dataInicialStr) {
                if (typeof dataInicialStr === 'number') {
                    date = new Date((dataInicialStr - 25569) * 86400 * 1000);
                } else if (dataInicialStr instanceof Date) {
                    date = dataInicialStr;
                } else {
                    date = new Date(dataInicialStr);
                }
            }

            if (!date || isNaN(date.getTime())) {
                console.warn(`Linha ${index}: Data inválida:`, dataInicialStr);
                return;
            }

            const period = formatDate(date);

            if (!monthlyData[period]) {
                monthlyData[period] = {
                    emprestadoAte12: 0,
                    previstoAte12: 0,
                    pagoAte12: 0,
                    totalEmprestado: 0,
                    totalPrevisto: 0,
                    totalPago: 0,
                    lucro: 0,
                    saldoAberto: 0,
                    clientes: []
                };
                statusByPeriod[period] = {};
            }

            const emprestimo = parseFloat(row['Empréstimo']) || 0;
            const totalAPagar = parseFloat(row['Total à pagar']) || 0;
            const valorPago = parseFloat(row['Valor pago']) || 0;

            monthlyData[period].totalEmprestado += emprestimo;
            monthlyData[period].totalPrevisto += totalAPagar;
            monthlyData[period].totalPago += valorPago;

            if (valorPago > totalAPagar) {
                monthlyData[period].lucro += (valorPago - totalAPagar);
            }

            if (totalAPagar > valorPago) {
                monthlyData[period].saldoAberto += (totalAPagar - valorPago);
            }

            if (date.getDate() <= 12) {
                monthlyData[period].emprestadoAte12 += emprestimo;
                monthlyData[period].previstoAte12 += totalAPagar;
                monthlyData[period].pagoAte12 += valorPago;
            }

            const status = determineStatus(row);

            if (!statusByPeriod[period][status]) {
                statusByPeriod[period][status] = 0;
            }
            statusByPeriod[period][status]++;

            monthlyData[period].clientes.push({
                nome: row['Cliente'],
                cpf: row['CPF'] || "",
                dataInicial: date,
                emprestimo: emprestimo,
                totalAPagar: totalAPagar,
                valorPago: valorPago,
                status: status
            });

        } catch (error) {
            console.error(`Erro ao processar linha ${index}:`, error);
        }
    });

    return {
        monthly: monthlyData,
        statusByPeriod: statusByPeriod,
        rawData: rawData
    };
}

function determineStatus(row) {
    const rowString = JSON.stringify(row).toUpperCase();
    
    if (rowString.includes('ACORDO')) {
        return 'CLIENTE EM ACORDO';
    }

    const observacao = row['Observação'] ? row['Observação'].toString().toUpperCase() : '';
    if (observacao.includes('NÃO EMPRESTAR')) {
        return 'NÃO EMPRESTAR';
    }

    const dataFinalStr = row['Data final'];
    const dataInicialStr = row['Data inicial'];
    const valorPago = parseFloat(row['Valor pago']) || 0;
    const totalAPagar = parseFloat(row['Total à pagar']) || 0;
    
    let dataFinal = null;
    let dataInicial = null;

    if (dataFinalStr) {
        dataFinal = (typeof dataFinalStr === 'number') ? new Date((dataFinalStr - 25569) * 86400 * 1000) : new Date(dataFinalStr);
    }
    if (dataInicialStr) {
        dataInicial = (typeof dataInicialStr === 'number') ? new Date((dataInicialStr - 25569) * 86400 * 1000) : new Date(dataInicialStr);
    }

    if (valorPago > 0 && Math.abs(valorPago - totalAPagar) < 0.01) {
        return 'QUITADO';
    }

    if (dataInicial && !isNaN(dataInicial.getTime())) {
        const hoje = new Date();
        const diasDecorridos = Math.floor((hoje - dataInicial) / (1000 * 60 * 60 * 24));
        if (diasDecorridos > 90 && valorPago < totalAPagar) {
            return 'COBRAR';
        }
    }

    // Verificar se está AMARELADO (passou da data final)
    if (dataFinal && !isNaN(dataFinal.getTime())) {
        const hoje = new Date();
        if (hoje > dataFinal && valorPago < totalAPagar) {
            return 'AMARELADO';
        }
    }

    return 'ATIVO';
}

function formatDate(date) {
    const year = date.getFullYear();
    const monthName = new Date(date.getFullYear(), date.getMonth()).toLocaleString('pt-BR', { month: 'long' }).toUpperCase();
    return `${monthName} ${year}`;
}

function displayResults() {
    const resultsSection = document.getElementById('resultsSection');
    if (resultsSection) resultsSection.classList.remove('hidden');

    const reportDate = document.getElementById('reportDate');
    if (reportDate) {
        reportDate.textContent = `Gerado em ${new Date().toLocaleDateString('pt-BR', { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' })}`;
    }

    let totals = {
        emp: 0, prev: 0, pag: 0, lucro: 0, saldo: 0,
        emp12: 0, prev12: 0, pag12: 0
    };

    Object.values(processedData.monthly).forEach(month => {
        totals.emp += month.totalEmprestado;
        totals.prev += month.totalPrevisto;
        totals.pag += month.totalPago;
        totals.lucro += month.lucro;
        totals.saldo += month.saldoAberto;
        totals.emp12 += month.emprestadoAte12;
        totals.prev12 += month.previstoAte12;
        totals.pag12 += month.pagoAte12;
    });

    populateFinancialTable(totals);
    
    const updateText = (id, val) => {
        const el = document.getElementById(id);
        if (el) el.textContent = formatCurrency(val);
    };

    updateText('summaryEmprestado', totals.emp);
    updateText('summaryPago', totals.pag);
    updateText('summarySaldoAberto', totals.saldo);
    updateText('summaryLucro', totals.lucro);

    populateClientsUntil12Table();
    populateStatusTable();
}

function populateFinancialTable(t) {
    const tbody = document.getElementById('tableBody');
    if (!tbody) return;
    tbody.innerHTML = '';

    const periods = Object.keys(processedData.monthly).sort();
    periods.forEach(period => {
        const d = processedData.monthly[period];
        const row = document.createElement('tr');
        row.innerHTML = `
            <td>${period}</td>
            <td>${formatCurrency(d.emprestadoAte12)}</td>
            <td>${formatCurrency(d.previstoAte12)}</td>
            <td>${formatCurrency(d.pagoAte12)}</td>
            <td>${formatCurrency(d.totalEmprestado)}</td>
            <td>${formatCurrency(d.totalPrevisto)}</td>
            <td>${formatCurrency(d.totalPago)}</td>
            <td>${formatCurrency(d.lucro)}</td>
            <td>${formatCurrency(d.saldoAberto)}</td>
            <td>${formatCurrency(d.saldoAberto)}</td>
        `;
        tbody.appendChild(row);
    });

    const setTotal = (id, val) => {
        const el = document.getElementById(id);
        if (el) el.innerHTML = `<strong>R$ ${formatCurrencyValue(val)}</strong>`;
    };

    setTotal('totalEmpAte12', t.emp12);
    setTotal('totalPrevAte12', t.prev12);
    setTotal('totalPagAte12', t.pag12);
    setTotal('totalEmprestado', t.emp);
    setTotal('totalPrevisto', t.prev);
    setTotal('totalPago', t.pag);
    setTotal('totalLucro', t.lucro);
    setTotal('totalSaldoAberto', t.saldo);
    setTotal('totalSaldoPendente', t.saldo);
}

function populateClientsUntil12Table() {
    const tbody = document.getElementById('clientsUntil12TableBody');
    if (!tbody) return;
    tbody.innerHTML = '';

    let allClients = [];
    Object.keys(processedData.monthly).forEach(period => {
        const filtered = processedData.monthly[period].clientes
            .filter(c => c.dataInicial.getDate() <= 12)
            .map(c => ({ ...c, period }));
        allClients = allClients.concat(filtered);
    });

    allClients.sort((a, b) => {
        const tA = a.dataInicial.getTime();
        const tB = b.dataInicial.getTime();
        return currentSortOrder === 'asc' ? tA - tB : tB - tA;
    });

    allClients.forEach(c => {
        const row = document.createElement('tr');
        row.innerHTML = `
            <td>${c.period}</td>
            <td>${c.nome}</td>
            <td>${c.dataInicial.toLocaleDateString('pt-BR')}</td>
            <td>${formatCurrency(c.emprestimo)}</td>
            <td>${formatCurrency(c.totalAPagar)}</td>
            <td>${formatCurrency(c.valorPago)}</td>
            <td><span class="status-badge status-${c.status.toLowerCase().replace(/\s+/g, '-')}">${c.status}</span></td>
        `;
        tbody.appendChild(row);
    });
}

function populateStatusTable() {
    const tbody = document.getElementById('statusTableBody');
    if (!tbody) return;
    tbody.innerHTML = '';

    Object.keys(processedData.statusByPeriod).sort().forEach(period => {
        Object.entries(processedData.statusByPeriod[period]).forEach(([status, count]) => {
            const row = document.createElement('tr');
            row.innerHTML = `<td>${period}</td><td>${status}</td><td>${count}</td>`;
            tbody.appendChild(row);
        });
    });
}

function formatCurrency(v) {
    return new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL' }).format(v);
}

function formatCurrencyValue(v) {
    return new Intl.NumberFormat('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }).format(v);
}

function showLoading(show) {
    const el = document.getElementById('loadingIndicator');
    if (el) el.className = show ? '' : 'loading-hidden';
}

function exportToPDF() {
    const el = document.getElementById('reportContent');
    if (!el || typeof html2pdf === 'undefined') return;
    html2pdf().set({
        margin: 10,
        filename: 'relatorio-financeiro.pdf',
        image: { type: 'jpeg', quality: 0.98 },
        html2canvas: { scale: 2 },
        jsPDF: { orientation: 'portrait', unit: 'mm', format: 'a4' }
    }).from(el).save();
}

function clearData() {
    const input = document.getElementById('fileInput');
    if (input) input.value = '';
    document.getElementById('processBtn').disabled = true;
    document.getElementById('exportPdfBtn').disabled = true;
    document.getElementById('resultsSection').classList.add('hidden');
    workbookData = null;
    processedData = null;
    alert('Dados limpos!');
}
