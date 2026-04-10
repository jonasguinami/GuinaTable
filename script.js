let tableRows = [];
let tableHeaders = [];
let rowIdCounter = 0;

// Pilhas de Histórico para Undo/Redo
let historyUndo = [];
let historyRedo = [];

// Inicializa SVGs
lucide.createIcons();

// Elementos DOM
const fileInput = document.getElementById('fileInput');
const columnFilter = document.getElementById('columnFilter');
const searchInput = document.getElementById('searchInput');
const exportBtn = document.getElementById('exportBtn');
const addRowBtn = document.getElementById('addRowBtn');
const clearDataBtn = document.getElementById('clearDataBtn');
const tableHeader = document.getElementById('tableHeader');
const tableBody = document.getElementById('tableBody');
const emptyState = document.getElementById('emptyState');
const themeToggle = document.getElementById('themeToggle');
const htmlEl = document.documentElement;

// ==========================================
// 1. TEMA CLARO/ESCURO E CARREGAMENTO
// ==========================================
themeToggle.addEventListener('click', () => {
    const currentTheme = htmlEl.getAttribute('data-theme');
    const newTheme = currentTheme === 'light' ? 'dark' : 'light';
    htmlEl.setAttribute('data-theme', newTheme);
    
    // Salva tema no localStorage
    localStorage.setItem('dataGrid_theme', newTheme);
    themeToggle.innerHTML = newTheme === 'light' ? '<i data-lucide="moon"></i>' : '<i data-lucide="sun"></i>';
    lucide.createIcons();
});

// Carrega os dados salvos e o tema ao abrir o site
window.addEventListener('DOMContentLoaded', () => {
    // Carrega o tema
    const savedTheme = localStorage.getItem('dataGrid_theme');
    if (savedTheme) {
        htmlEl.setAttribute('data-theme', savedTheme);
        themeToggle.innerHTML = savedTheme === 'light' ? '<i data-lucide="moon"></i>' : '<i data-lucide="sun"></i>';
        lucide.createIcons();
    }
    
    // Carrega os dados da tabela
    loadDataLocally();
});

// ==========================================
// 2. SISTEMA DE SALVAMENTO E HISTÓRICO
// ==========================================
function saveDataLocally() {
    localStorage.setItem('dataGrid_rows', JSON.stringify(tableRows));
    localStorage.setItem('dataGrid_headers', JSON.stringify(tableHeaders));
    localStorage.setItem('dataGrid_counter', rowIdCounter.toString());
}

function loadDataLocally() {
    const savedRows = localStorage.getItem('dataGrid_rows');
    const savedHeaders = localStorage.getItem('dataGrid_headers');
    const savedCounter = localStorage.getItem('dataGrid_counter');

    if (savedRows && savedHeaders && savedCounter) {
        tableRows = JSON.parse(savedRows);
        tableHeaders = JSON.parse(savedHeaders);
        rowIdCounter = parseInt(savedCounter, 10);
        
        if (tableHeaders.length > 0) {
            setupFilters();
            toggleControls(false);
            renderTable(tableRows);
        }
    }
}

// Salva o estado atual para permitir Ctrl+Z
function saveState() {
    historyUndo.push({
        rows: JSON.parse(JSON.stringify(tableRows)), // Cópia profunda
        headers: JSON.parse(JSON.stringify(tableHeaders)),
        counter: rowIdCounter
    });
    historyRedo = []; // Limpa o "avançar" sempre que uma nova ação é feita
    
    // Limite de histórico para não pesar a memória (50 ações)
    if (historyUndo.length > 50) historyUndo.shift(); 
}

// ==========================================
// 3. CTRL+Z (DESFAZER) E CTRL+Y (REFAZER)
// ==========================================
document.addEventListener('keydown', (e) => {
    // Evita conflito se o usuário estiver focado digitando na barra de pesquisa
    if (e.target.tagName === 'INPUT' && e.target.type === 'text') return;

    if (e.ctrlKey && e.key.toLowerCase() === 'z') {
        e.preventDefault();
        undo();
    } else if (e.ctrlKey && e.key.toLowerCase() === 'y') {
        e.preventDefault();
        redo();
    }
});

function undo() {
    if (historyUndo.length === 0) return; // Nada para desfazer
    
    // Salva o estado atual no Redo
    historyRedo.push({
        rows: JSON.parse(JSON.stringify(tableRows)),
        headers: JSON.parse(JSON.stringify(tableHeaders)),
        counter: rowIdCounter
    });

    // Aplica o estado anterior
    const prevState = historyUndo.pop();
    applyState(prevState);
}

function redo() {
    if (historyRedo.length === 0) return; // Nada para refazer

    // Salva o estado atual no Undo
    historyUndo.push({
        rows: JSON.parse(JSON.stringify(tableRows)),
        headers: JSON.parse(JSON.stringify(tableHeaders)),
        counter: rowIdCounter
    });

    // Aplica o estado seguinte
    const nextState = historyRedo.pop();
    applyState(nextState);
}

function applyState(state) {
    tableRows = JSON.parse(JSON.stringify(state.rows));
    tableHeaders = JSON.parse(JSON.stringify(state.headers));
    rowIdCounter = state.counter;
    
    if (tableHeaders.length > 0) {
        setupFilters();
        toggleControls(false);
        // Reseta a busca se estiver ativa
        searchInput.value = '';
        renderTable(tableRows);
    } else {
        internalReset();
    }
    saveDataLocally();
}

// ==========================================
// 4. LÓGICA DE DADOS (IMPORTAR E RENDERIZAR)
// ==========================================
fileInput.addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (!file) return;

    saveState(); // Salva estado antes de importar

    const reader = new FileReader();
    reader.onload = (evt) => {
        const data = evt.target.result;
        const workbook = XLSX.read(data, { type: 'binary' });
        const worksheet = workbook.Sheets[workbook.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
        
        if (json.length > 0) {
            if (tableHeaders.length === 0) {
                tableHeaders = json[0];
                setupFilters();
                toggleControls(false);
            }
            
            const newRows = json.slice(1).map(row => {
                const paddedRow = Array.from({ length: tableHeaders.length }, (_, i) => row[i] !== undefined ? row[i] : '');
                return { id: rowIdCounter++, data: paddedRow };
            });
            
            tableRows = [...tableRows, ...newRows];
            renderTable(tableRows);
            saveDataLocally(); // Salva no cache
        }
        fileInput.value = ""; 
    };
    reader.readAsBinaryString(file);
});

function setupFilters() {
    columnFilter.innerHTML = `<option value="all">Todas as Colunas</option>` + 
        tableHeaders.map((header, index) => `<option value="${index}">${header}</option>`).join('');
}

function renderTable(dataToRender) {
    if (tableHeaders.length === 0) return;

    tableHeader.innerHTML = tableHeaders.map(h => `<th>${h}</th>`).join('') + `<th>Ações</th>`;
    
    tableBody.innerHTML = dataToRender.map(rowObj => `
        <tr data-id="${rowObj.id}">
            ${rowObj.data.map((cellValue, colIndex) => `
                <td contenteditable="true" data-col="${colIndex}">${cellValue}</td>
            `).join('')}
            <td class="action-cell">
                <button class="delete-row-btn" title="Excluir Linha">
                    <i data-lucide="trash-2"></i>
                </button>
            </td>
        </tr>
    `).join('');
    
    lucide.createIcons();
}

// ==========================================
// 5. EDIÇÃO E EXCLUSÃO 
// ==========================================

// Quando o usuário CLICA na célula para começar a editar
tableBody.addEventListener('focusin', (e) => {
    if (e.target.tagName === 'TD' && e.target.hasAttribute('contenteditable')) {
        saveState(); // Salva o estado antes da modificação começar
    }
});

// Enquanto o usuário digita
tableBody.addEventListener('input', (e) => {
    if (e.target.tagName === 'TD' && e.target.hasAttribute('contenteditable')) {
        const tr = e.target.closest('tr');
        const rowId = parseInt(tr.dataset.id);
        const colIndex = parseInt(e.target.dataset.col);
        const newValue = e.target.innerText.trim();
        
        const rowData = tableRows.find(r => r.id === rowId);
        if (rowData) rowData.data[colIndex] = newValue;
        
        saveDataLocally(); // Atualiza o cache em tempo real, sem poluir o histórico
    }
});

// Quando o usuário clica para deletar a linha
tableBody.addEventListener('click', (e) => {
    const deleteBtn = e.target.closest('.delete-row-btn');
    if (deleteBtn) {
        saveState(); // Salva estado antes de excluir

        const tr = deleteBtn.closest('tr');
        const rowId = parseInt(tr.dataset.id);
        
        tableRows = tableRows.filter(r => r.id !== rowId);
        
        tr.style.opacity = '0';
        setTimeout(() => tr.remove(), 200);
        
        saveDataLocally(); // Atualiza o cache

        if (tableRows.length === 0 && tableHeaders.length === 0) resetApp();
    }
});

// ==========================================
// 6. FERRAMENTAS DE INTERFACE
// ==========================================
addRowBtn.addEventListener('click', () => {
    saveState(); // Salva estado antes de adicionar linha

    const emptyData = Array(tableHeaders.length).fill('');
    tableRows.push({ id: rowIdCounter++, data: emptyData });
    
    if (searchInput.value.trim() !== '') {
        searchInput.value = ''; 
    }
    
    renderTable(tableRows);
    saveDataLocally(); // Atualiza cache

    const container = document.querySelector('.table-container');
    container.scrollTop = container.scrollHeight; 
});

clearDataBtn.addEventListener('click', () => {
    if(confirm('Tem certeza que deseja apagar todos os dados?')) {
        saveState(); // Salva estado caso o usuário se arrependa!
        resetApp();
    }
});

function internalReset() {
    tableRows = [];
    tableHeaders = [];
    tableHeader.innerHTML = '';
    tableBody.innerHTML = '';
    columnFilter.innerHTML = `<option value="all">Aguardando dados...</option>`;
    searchInput.value = '';
    toggleControls(true);
}

function resetApp() {
    internalReset();
    saveDataLocally(); // Salva o estado zerado no cache
}

function toggleControls(isDisabled) {
    columnFilter.disabled = isDisabled;
    searchInput.disabled = isDisabled;
    exportBtn.disabled = isDisabled;
    addRowBtn.disabled = isDisabled;
    clearDataBtn.disabled = isDisabled;
    emptyState.style.display = isDisabled ? 'flex' : 'none';
}

// Filtro com Debounce
function debounce(func, delay) {
    let timeoutId;
    return function (...args) {
        clearTimeout(timeoutId);
        timeoutId = setTimeout(() => func.apply(this, args), delay);
    };
}

const applyFilter = debounce(() => {
    const term = searchInput.value.toLowerCase();
    const colIndex = columnFilter.value;
    
    if (term === '') {
        renderTable(tableRows);
        return;
    }

    const filtered = tableRows.filter(rowObj => {
        if (colIndex === 'all') {
            return rowObj.data.some(cell => String(cell).toLowerCase().includes(term));
        } else {
            return String(rowObj.data[parseInt(colIndex)]).toLowerCase().includes(term);
        }
    });
    
    renderTable(filtered);
}, 300);

searchInput.addEventListener('input', applyFilter);
columnFilter.addEventListener('change', applyFilter);

// ==========================================
// 7. EXPORTAR 
// ==========================================
exportBtn.addEventListener('click', () => {
    const rawData = tableRows.map(r => r.data);
    const dataForExport = [tableHeaders, ...rawData];
    
    const worksheet = XLSX.utils.aoa_to_sheet(dataForExport);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Dados");
    
    XLSX.writeFile(workbook, "Planilha_Atualizada.xlsx");
});

// AQUI ENTRA O CÓDIGO DO PWA QUE FIZEMOS ANTES (CASO VOCÊ ESTEJA USANDO)
// ...