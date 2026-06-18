// ============================================
// VARIABLES GLOBALES
// ============================================
let materialesData = [];
let html5QrCode = null;

// ============================================
// INICIALIZACIÓN
// ============================================
document.addEventListener('DOMContentLoaded', () => {
    initializeEventListeners();
    loadInventoryFromLocalStorage();
});

// ============================================
// EVENT LISTENERS
// ============================================
function initializeEventListeners() {
    // Archivo
    document.getElementById('fileInput').addEventListener('change', handleFileSelect);
    document.getElementById('processBtn').addEventListener('click', processFile);
    document.getElementById('exportBtn').addEventListener('click', exportToExcel);

    // Acciones
    document.getElementById('startScanBtn').addEventListener('click', startQRScanner);
    document.getElementById('stopScanBtn').addEventListener('click', stopQRScanner);
    document.getElementById('searchMaterialBtn').addEventListener('click', openSearchMaterial);

    // Modal Stock
    document.getElementById('increaseStockBtn').addEventListener('click', () => modifyStock('increase'));
    document.getElementById('decreaseStockBtn').addEventListener('click', () => modifyStock('decrease'));
    document.getElementById('confirmStockBtn').addEventListener('click', saveStock);
    document.getElementById('cancelStockBtn').addEventListener('click', closeStockModal);

    // Filtro
    document.getElementById('filterInput').addEventListener('input', filterTable);
}

// ============================================
// MANEJO DE ARCHIVOS
// ============================================
function handleFileSelect(event) {
    const file = event.target.files[0];
    if (file) {
        document.getElementById('fileLabel').textContent = file.name;
    }
}

function processFile() {
    const fileInput = document.getElementById('fileInput');
    const file = fileInput.files[0];

    if (!file) {
        showFeedback('error', 'Por favor selecciona un archivo Excel');
        return;
    }

    document.getElementById('loading').classList.remove('hidden');
    document.getElementById('processBtn').disabled = true;

    const reader = new FileReader();
    reader.onload = (e) => {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const firstSheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[firstSheetName];
            const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

            if (jsonData.length < 2) {
                throw new Error('El archivo está vacío o no tiene datos');
            }

            // Procesar datos
            const headers = jsonData[0];
            materialesData = jsonData.slice(1).map(row => {
                return {
                    material: row[0] ? String(row[0]).trim() : '',
                    descripcion: row[1] ? String(row[1]).trim() : '',
                    stock: 0 // Inicializar stock en 0
                };
            }).filter(item => item.material);

            // Cargar stock guardado
            loadStockData();

            displayTable();
            enableActions();
            document.getElementById('exportBtn').disabled = false;
            document.getElementById('resultsArea').classList.remove('hidden');
            showFeedback('success', `Cargados ${materialesData.length} materiales correctamente`);
        } catch (error) {
            showFeedback('error', `Error al procesar archivo: ${error.message}`);
        } finally {
            document.getElementById('loading').classList.add('hidden');
            document.getElementById('processBtn').disabled = false;
        }
    };

    reader.readAsArrayBuffer(file);
}

// ============================================
// ALMACENAMIENTO LOCAL
// ============================================
function saveInventoryToLocalStorage() {
    localStorage.setItem('materialesInventory', JSON.stringify(materialesData));
}

function loadInventoryFromLocalStorage() {
    const saved = localStorage.getItem('materialesInventory');
    if (saved) {
        materialesData = JSON.parse(saved);
        if (materialesData.length > 0) {
            displayTable();
            enableActions();
            document.getElementById('exportBtn').disabled = false;
            document.getElementById('resultsArea').classList.remove('hidden');
        }
    }
}

function loadStockData() {
    const saved = localStorage.getItem('materialesInventory');
    if (saved) {
        const savedData = JSON.parse(saved);
        materialesData.forEach(item => {
            const found = savedData.find(s => s.material === item.material);
            if (found && found.stock !== undefined) {
                item.stock = found.stock;
            }
        });
    }
}

// ============================================
// TABLA
// ============================================
function displayTable() {
    const table = document.getElementById('tableMain');
    const thead = table.querySelector('thead');
    const tbody = table.querySelector('tbody');

    // Encabezados
    thead.innerHTML = `
        <tr>
            <th>Material</th>
            <th>Descripción</th>
            <th>Stock</th>
            <th>Acción</th>
        </tr>
    `;

    // Filas
    tbody.innerHTML = '';
    materialesData.forEach((item, index) => {
        const row = tbody.insertRow();
        row.innerHTML = `
            <td><strong>${item.material}</strong></td>
            <td>${item.descripcion}</td>
            <td><span style="color: ${item.stock > 0 ? '#00ff88' : '#ff6464'}; font-weight: 600;">${item.stock}</span></td>
            <td><button class="btn btn-primary" style="padding: 6px 12px; font-size: 0.8rem;" onclick="openStockModal('${item.material}')">Gestionar</button></td>
        `;
    });
}

function filterTable() {
    const filterValue = document.getElementById('filterInput').value.toUpperCase();
    const tbody = document.getElementById('tableMain').querySelector('tbody');
    const rows = tbody.getElementsByTagName('tr');

    for (let row of rows) {
        const material = row.cells[0].textContent.toUpperCase();
        const descripcion = row.cells[1].textContent.toUpperCase();
        
        if (material.includes(filterValue) || descripcion.includes(filterValue)) {
            row.style.display = '';
        } else {
            row.style.display = 'none';
        }
    }
}

// ============================================
// QR SCANNER
// ============================================
function startQRScanner() {
    const readerDiv = document.getElementById('reader');
    readerDiv.classList.remove('hidden');
    document.getElementById('stopScanBtn').classList.remove('hidden');
    document.getElementById('startScanBtn').classList.add('disabled');

    html5QrCode = new Html5Qrcode("reader");

    const config = {
        fps: 10,
        qrbox: { width: 250, height: 250 }
    };

    html5QrCode.start(
        { facingMode: "environment" },
        config,
        onScanSuccess,
        onScanError
    ).catch(err => {
        showFeedback('error', `Error al iniciar cámara: ${err}`);
        stopQRScanner();
    });
}

function stopQRScanner() {
    if (html5QrCode) {
        html5QrCode.stop().then(() => {
            document.getElementById('reader').classList.add('hidden');
            document.getElementById('stopScanBtn').classList.add('hidden');
            document.getElementById('startScanBtn').classList.remove('disabled');
        }).catch(err => {
            console.error('Error al detener escáner:', err);
        });
    }
}

function onScanSuccess(decodedText) {
    stopQRScanner();
    searchMaterialByCode(decodedText);
}

function onScanError(errorMessage) {
    // Silenciar errores de escaneo continuos
}

// ============================================
// BÚSQUEDA DE MATERIAL
// ============================================
function searchMaterialByCode(code) {
    const material = materialesData.find(m => m.material === code.trim());
    
    if (material) {
        openStockModal(material.material);
    } else {
        showFeedback('error', `Material ${code} no encontrado en el inventario`);
    }
}

function openSearchMaterial() {
    const materialCode = prompt('Ingrese el código del material:');
    if (materialCode) {
        searchMaterialByCode(materialCode);
    }
}

// ============================================
// MODAL STOCK
// ============================================
let currentMaterial = null;

function openStockModal(materialCode) {
    const material = materialesData.find(m => m.material === materialCode);
    if (!material) return;

    currentMaterial = material;
    document.getElementById('modalMaterialName').textContent = material.descripcion;
    document.getElementById('modalStockValue').textContent = material.stock;
    document.getElementById('stockQuantity').value = 1;
    document.getElementById('stockFeedback').classList.add('hidden');
    document.getElementById('stockModal').classList.remove('hidden');
}

function closeStockModal() {
    document.getElementById('stockModal').classList.add('hidden');
    currentMaterial = null;
}

function modifyStock(action) {
    if (!currentMaterial) return;

    const quantity = parseInt(document.getElementById('stockQuantity').value) || 1;
    
    if (action === 'increase') {
        currentMaterial.stock += quantity;
        showStockFeedback('success', `+${quantity} unidades`);
    } else if (action === 'decrease') {
        if (currentMaterial.stock >= quantity) {
            currentMaterial.stock -= quantity;
            showStockFeedback('success', `-${quantity} unidades`);
        } else {
            showStockFeedback('error', 'Stock insuficiente');
            return;
        }
    }

    document.getElementById('modalStockValue').textContent = currentMaterial.stock;
}

function saveStock() {
    if (!currentMaterial) return;

    saveInventoryToLocalStorage();
    displayTable();
    showStockFeedback('success', 'Stock actualizado correctamente');
    
    setTimeout(() => {
        closeStockModal();
    }, 1000);
}

function showStockFeedback(type, message) {
    const feedback = document.getElementById('stockFeedback');
    feedback.className = `feedback ${type}`;
    feedback.textContent = message;
    feedback.classList.remove('hidden');
}

// ============================================
// EXPORTAR
// ============================================
function exportToExcel() {
    if (materialesData.length === 0) {
        showFeedback('error', 'No hay datos para exportar');
        return;
    }

    const exportData = [
        ['Material', 'Texto breve de material', 'Stock'],
        ...materialesData.map(item => [item.material, item.descripcion, item.stock])
    ];

    const ws = XLSX.utils.aoa_to_sheet(exportData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Inventario');

    const date = new Date().toISOString().split('T')[0];
    XLSX.writeFile(wb, `Inventario_Materiales_${date}.xlsx`);

    showFeedback('success', 'Archivo exportado correctamente');
}

// ============================================
// UTILIDADES
// ============================================
function enableActions() {
    document.getElementById('startScanBtn').classList.remove('disabled');
    document.getElementById('searchMaterialBtn').classList.remove('disabled');
}

function showFeedback(type, message) {
    const scanResult = document.getElementById('scanResult');
    scanResult.className = `feedback ${type}`;
    scanResult.textContent = message;
    scanResult.classList.remove('hidden');

    setTimeout(() => {
        scanResult.classList.add('hidden');
    }, 5000);
}

// Hacer la función disponible globalmente
window.openStockModal = openStockModal;
