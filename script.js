// Storage prefix for this copy
const STORAGE_PREFIX = 'jj_copy_2_';

// Track selected invoice for returns
let selectedReturnInvoice = null;

// Initialize current bill items array
let currentBillItems = [];

// Initialize local storage if not exists
if (!localStorage.getItem(STORAGE_PREFIX + 'stock')) {
    localStorage.setItem(STORAGE_PREFIX + 'stock', JSON.stringify([]));
}
if (!localStorage.getItem(STORAGE_PREFIX + 'invoices')) {
    localStorage.setItem(STORAGE_PREFIX + 'invoices', JSON.stringify([]));
}
if (!localStorage.getItem(STORAGE_PREFIX + 'processedSales')) {
    localStorage.setItem(STORAGE_PREFIX + 'processedSales', JSON.stringify([]));
}
if (!localStorage.getItem(STORAGE_PREFIX + 'returns')) {
    localStorage.setItem(STORAGE_PREFIX + 'returns', JSON.stringify([]));
}
if (!localStorage.getItem(STORAGE_PREFIX + 'invoiceCounter')) {
    localStorage.setItem(STORAGE_PREFIX + 'invoiceCounter', '1');
}
if (!localStorage.getItem(STORAGE_PREFIX + 'deletedData')) {
    localStorage.setItem(STORAGE_PREFIX + 'deletedData', JSON.stringify([]));
}
if (!localStorage.getItem(STORAGE_PREFIX + 'customers')) {
    localStorage.setItem(STORAGE_PREFIX + 'customers', JSON.stringify([]));
}

// Global variables
let currentEditingInvoice = null;
let currentReturnInvoice = null;

// Navigation
function showSection(sectionId) {
    // Hide all sections
    document.querySelectorAll('.section').forEach(section => {
        section.classList.add('hidden');
    });
    document.getElementById(sectionId).classList.remove('hidden');
    if (sectionId === 'billing') {
        updateItemSelect();
        updateCustomerDropdown();
    }
    if (sectionId === 'dashboard') {
        updateDashboard();
    }
    if (sectionId === 'stock') {
        updateStockTable();
    }
    if (sectionId === 'customers') {
        displayCustomers();
    }
    // Ensure suppliers UI is refreshed when opening the Suppliers section
    if (sectionId === 'suppliers') {
        try {
            if (typeof populateSupplierDropdowns === 'function') populateSupplierDropdowns();
            if (typeof renderSuppliers === 'function') renderSuppliers();
            if (typeof updateSupplierItemOptions === 'function') updateSupplierItemOptions();
            if (typeof renderPurchaseItems === 'function') renderPurchaseItems();
            if (typeof renderPurchaseHistory === 'function') renderPurchaseHistory();
            // Set today's date default for purchase date if empty
            const dateEl = document.getElementById('purchaseDate');
            if (dateEl && !dateEl.value && typeof todayISO === 'function') {
                dateEl.value = todayISO();
            }
        } catch (e) {
            console.warn('Suppliers section initialization skipped:', e);
        }
    }
}

// Export stock to Excel
function exportStockToExcel() {
    try {
        const stockItems = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock') || '[]');
        
        // Calculate total stock value
        let totalValue = 0;
        const data = stockItems.map(item => {
            const itemValue = (item.price || 0) * (item.stock || 0);
            totalValue += itemValue;
            return {
                'Item Name': item.name || '',
                'Brand': item.brand || '',
                'HSN Code': item.hsnCode || '',
                'Price (₹)': item.price || 0,
                'Stock': item.stock || 0,
                'Unit': item.unit || 'pcs',
                'Value (₹)': itemValue.toFixed(2),
                'Last Updated': item.lastUpdated || item.date || ''
            };
        });

        // Add total row
        data.push({
            'Item Name': 'TOTAL',
            'Brand': '',
            'HSN Code': '',
            'Price (₹)': '',
            'Stock': stockItems.reduce((sum, item) => sum + (item.stock || 0), 0),
            'Unit': '',
            'Value (₹)': totalValue.toFixed(2),
            'Last Updated': ''
        });

        // Create worksheet
        const ws = XLSX.utils.json_to_sheet(data, {skipHeader: false});
        
        // Set column widths
        const wscols = [
            {wch: 25}, // Item Name
            {wch: 20}, // Brand
            {wch: 15}, // HSN Code
            {wch: 12}, // Price
            {wch: 10}, // Stock
            {wch: 10}, // Unit
            {wch: 15}, // Value
            {wch: 15}  // Last Updated
        ];
        ws['!cols'] = wscols;

        // Style the total row
        const range = XLSX.utils.decode_range(ws['!ref']);
        const totalRow = range.e.r; // Last row is the total row
        
        // Apply bold font to total row
        for (let C = range.s.c; C <= range.e.c; ++C) {
            const cellAddress = {r: totalRow, c: C};
            const cellRef = XLSX.utils.encode_cell(cellAddress);
            if (!ws[cellRef]) continue;
            
            ws[cellRef].s = {
                font: { bold: true },
                fill: { fgColor: { rgb: 'FFFF00' } } // Yellow background
            };
        }

        // Create workbook and add the worksheet
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'Stock Report');

        // Generate Excel file
        const fileName = `Stock_Report_${new Date().toISOString().split('T')[0]}.xlsx`;
        XLSX.writeFile(wb, fileName);
        
    } catch (error) {
        console.error('Error exporting stock to Excel:', error);
        alert('Error exporting stock data. Please try again.');
    }
}

// Stock Management
function addStock() {
    const name = document.getElementById('itemName').value;
    const brand = document.getElementById('itemBrand').value;
    const price = parseFloat(document.getElementById('itemPrice').value);
    const unit = getSelectedUnit();
    const stock = parseInt(document.getElementById('itemStock').value);
    const currentDate = new Date().toLocaleDateString('en-IN', {
        day: '2-digit',
        month: '2-digit',
        year: 'numeric'
    });

    if (!name || !price || !stock || !unit) {
        alert('Please fill all required fields');
        return;
    }

    const stockItems = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock'));
    
    // Check if an item with the same name and brand already exists
    const existingItemIndex = stockItems.findIndex(item => 
        item.name === name && item.brand === brand
    );
    
    if (existingItemIndex !== -1) {
        // Update existing item
        stockItems[existingItemIndex].stock += stock;
        stockItems[existingItemIndex].price = price;
        stockItems[existingItemIndex].unit = unit;
        stockItems[existingItemIndex].lastUpdated = currentDate;
    } else {
        // Add new item
        stockItems.push({
            name,
            brand,
            price,
            unit,
            stock,
            date: currentDate,
            lastUpdated: currentDate
        });
    }
    
    localStorage.setItem(STORAGE_PREFIX + 'stock', JSON.stringify(stockItems));

    // Reset form
    document.getElementById('itemName').value = '';
    document.getElementById('itemBrand').value = '';
    document.getElementById('itemPrice').value = '';
    document.getElementById('itemUnit').value = '';
    document.getElementById('customUnit').value = '';
    document.getElementById('customUnit').classList.add('hidden');
    document.getElementById('itemStock').value = '';

    updateStockTable();
}

function updateStockTable() {
    const stockItems = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock') || '[]');
    const tbody = document.getElementById('stockItems');
    tbody.innerHTML = '';

    if (stockItems.length === 0) {
        const row = document.createElement('tr');
        row.innerHTML = '<td colspan="8" style="text-align: center;">No stock items found. Add some items or import from Excel.</td>';
        tbody.appendChild(row);
        return;
    }

    stockItems.forEach((item, index) => {
        const row = document.createElement('tr');
        row.innerHTML = `
            <td>${item.name || '-'}</td>
            <td>${item.brand || '-'}</td>
            <td>${item.hsnCode || '-'}</td>
            <td>₹${item.price ? Number(item.price).toFixed(2) : '0.00'}</td>
            <td>${item.unit || 'pcs'}</td>
            <td class="${item.stock <= 10 ? 'low-stock' : ''}">${item.stock || 0}</td>
            <td>${item.lastUpdated || item.date || '-'}</td>
            <td class="action-buttons">
                <button class="edit-btn" onclick="editStock(${index}, event)">
                    <i class="fas fa-edit"></i>
                </button>
                <button class="delete-btn" onclick="deleteStock(${index}, event)">
                    <i class="fas fa-trash"></i>
                </button>
            </td>
        `;
        tbody.appendChild(row);
    });
}

function editStock(index, event) {
    if (event) event.stopPropagation();
    
    const stockItems = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock'));
    const item = stockItems[index];
    const row = document.querySelector(`#stockItems tr:nth-child(${index + 1})`);
    const cells = row.querySelectorAll('td');
    
    // Save original content for each cell
    const originalContents = Array.from(cells).map(cell => cell.innerHTML);
    
    // Create input fields for each editable cell
    const nameInput = document.createElement('input');
    nameInput.type = 'text';
    nameInput.value = item.name || '';
    nameInput.className = 'edit-input';
    
    const brandInput = document.createElement('input');
    brandInput.type = 'text';
    brandInput.value = item.brand || '';
    brandInput.className = 'edit-input';
    
    const hsnInput = document.createElement('input');
    hsnInput.type = 'text';
    hsnInput.value = item.hsnCode || '';
    hsnInput.className = 'edit-input';
    
    const priceInput = document.createElement('input');
    priceInput.type = 'number';
    priceInput.step = '0.01';
    priceInput.min = '0';
    priceInput.value = item.price || '';
    priceInput.className = 'edit-input';
    
    const unitInput = document.createElement('input');
    unitInput.type = 'text';
    unitInput.value = item.unit || 'pcs';
    unitInput.className = 'edit-input';
    
    const stockInput = document.createElement('input');
    stockInput.type = 'number';
    stockInput.min = '0';
    stockInput.value = item.stock || 0;
    stockInput.className = 'edit-input';
    
    // Replace cell contents with input fields
    cells[0].innerHTML = '';
    cells[0].appendChild(nameInput);
    
    cells[1].innerHTML = '';
    cells[1].appendChild(brandInput);
    
    cells[2].innerHTML = '';
    cells[2].appendChild(hsnInput);
    
    cells[3].innerHTML = '₹';
    cells[3].appendChild(priceInput);
    
    cells[4].innerHTML = '';
    cells[4].appendChild(unitInput);
    
    cells[5].innerHTML = '';
    cells[5].appendChild(stockInput);
    
    // Create save and cancel buttons
    const actionCell = cells[cells.length - 1];
    const originalActions = actionCell.innerHTML;
    
    actionCell.innerHTML = `
        <button class="save-btn" onclick="saveStockEdit(${index}, this)">
            <i class="fas fa-check"></i>
        </button>
        <button class="cancel-btn" onclick="cancelStockEdit(${index}, ${JSON.stringify(originalContents)})">
            <i class="fas fa-times"></i>
        </button>
    `;
    
    // Focus on the first input field
    nameInput.focus();
    
    // Add event listener for Enter key
    const inputs = [nameInput, brandInput, hsnInput, priceInput, unitInput, stockInput];
    inputs.forEach(input => {
        input.addEventListener('keypress', function(e) {
            if (e.key === 'Enter') {
                e.preventDefault();
                saveStockEdit(index, actionCell.querySelector('.save-btn'));
            }
        });
    });
}

function saveStockEdit(index, saveButton) {
    const row = document.querySelector(`#stockItems tr:nth-child(${index + 1})`);
    const cells = row.querySelectorAll('td');
    
    // Get values from input fields
    const name = cells[0].querySelector('input').value.trim();
    const brand = cells[1].querySelector('input').value.trim();
    const hsnCode = cells[2].querySelector('input').value.trim();
    const price = parseFloat(cells[3].querySelector('input').value) || 0;
    const unit = cells[4].querySelector('input').value.trim() || 'pcs';
    const stock = parseInt(cells[5].querySelector('input').value) || 0;
    
    // Validate required fields
    if (!name) {
        alert('Item name is required');
        cells[0].querySelector('input').focus();
        return;
    }
    
    if (isNaN(price) || price < 0) {
        alert('Please enter a valid price');
        cells[3].querySelector('input').focus();
        return;
    }
    
    if (isNaN(stock) || stock < 0) {
        alert('Please enter a valid stock quantity');
        cells[5].querySelector('input').focus();
        return;
    }
    
    // Update the item in storage
    const stockItems = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock'));
    const currentDate = new Date().toLocaleDateString('en-IN', {
        day: '2-digit',
        month: '2-digit',
        year: 'numeric'
    });
    
    stockItems[index] = {
        ...stockItems[index],
        name,
        brand,
        hsnCode,
        price,
        unit,
        stock,
        lastUpdated: currentDate
    };
    
    localStorage.setItem(STORAGE_PREFIX + 'stock', JSON.stringify(stockItems));
    
    // Update the table
    updateStockTable();
}

function cancelStockEdit(index, originalContents) {
    const row = document.querySelector(`#stockItems tr:nth-child(${index + 1})`);
    const cells = row.querySelectorAll('td');
    
    // Restore original content
    cells.forEach((cell, i) => {
        if (i < originalContents.length) {
            cell.innerHTML = originalContents[i];
        }
    });
    
    // Re-attach event listeners to action buttons
    const actionCell = cells[cells.length - 1];
    actionCell.innerHTML = `
        <button class="edit-btn" onclick="editStock(${index}, event)">
            <i class="fas fa-edit"></i>
        </button>
        <button class="delete-btn" onclick="deleteStock(${index}, event)">
            <i class="fas fa-trash"></i>
        </button>
    `;
}

function deleteStock(index) {
    if (confirm('Are you sure you want to delete this item?')) {
        const stockItems = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock'));
        const deletedItem = stockItems[index];
        
        // Add deletion timestamp and store in deletedData
        const deletedData = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'deletedData'));
        deletedData.push({
            type: 'stock',
            data: deletedItem,
            deletedAt: new Date().toISOString()
        });
        localStorage.setItem(STORAGE_PREFIX + 'deletedData', JSON.stringify(deletedData));
        
        stockItems.splice(index, 1);
        localStorage.setItem(STORAGE_PREFIX + 'stock', JSON.stringify(stockItems));
        updateStockTable();
    }
}

// Handle unit selection
function handleUnitSelection() {
    const unitSelect = document.getElementById('itemUnit');
    const customUnitInput = document.getElementById('customUnit');
    
    if (unitSelect.value === 'custom') {
        customUnitInput.classList.remove('hidden');
        customUnitInput.value = '';
        customUnitInput.focus();
    } else {
        customUnitInput.classList.add('hidden');
    }
}

function getSelectedUnit() {
    const unitSelect = document.getElementById('itemUnit');
    const customUnitInput = document.getElementById('customUnit');
    
    if (unitSelect.value === 'custom') {
        return customUnitInput.value.trim();
    }
    return unitSelect.value;
}

// Billing
function updateItemSelect(selectId = 'itemSelect') {
    const optionsContainer = document.getElementById('itemOptions');
    const stockItems = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock'));
    optionsContainer.innerHTML = '';

    // Store the items for filtering
    optionsContainer.setAttribute('data-items', JSON.stringify(stockItems));

    stockItems.forEach((item, index) => {
        const option = document.createElement('div');
        const isOutOfStock = item.stock <= 0;
        option.className = `select-option ${isOutOfStock ? 'out-of-stock' : ''}`;
        const displayName = item.brand ? `${item.name} (${item.brand})` : item.name;
        const stockStatus = isOutOfStock ? 
            `(Out of Stock)` : 
            `(In Stock: ${item.stock} ${item.unit})`;
        option.textContent = `${displayName} - ₹${item.price} ${stockStatus}`;
        option.onclick = isOutOfStock ? null : (() => selectItem(index, option.textContent));
        if (isOutOfStock) {
            option.style.cursor = 'not-allowed';
        }
        optionsContainer.appendChild(option);
    });

}

function toggleDropdown() {
    const dropdown = document.querySelector('.select-items');
    dropdown.classList.toggle('hidden');
    
    // Close dropdown when clicking outside
    if (!dropdown.classList.contains('hidden')) {
        document.addEventListener('click', closeDropdownOutside);
    } else {
        document.removeEventListener('click', closeDropdownOutside);
    }
}

function closeDropdownOutside(event) {
    const dropdown = document.querySelector('.select-items');
    const customSelect = document.querySelector('.custom-select');
    
    if (!customSelect.contains(event.target)) {
        dropdown.classList.add('hidden');
        document.removeEventListener('click', closeDropdownOutside);
    }
}

function selectItem(index, displayText) {
    document.querySelector('.select-selected').textContent = displayText;
    document.querySelector('.select-selected').setAttribute('data-index', index);
    document.querySelector('.select-items').classList.add('hidden');
}

function filterItems() {
    const searchInput = document.getElementById('itemSearch');
    const optionsContainer = document.getElementById('itemOptions');
    const searchTerm = searchInput.value.toLowerCase();
    const stockItems = JSON.parse(optionsContainer.getAttribute('data-items'));

    optionsContainer.innerHTML = '';

    stockItems.forEach((item, index) => {
        if (item.name.toLowerCase().includes(searchTerm) || 
            (item.brand && item.brand.toLowerCase().includes(searchTerm))) {
            const option = document.createElement('div');
            const isOutOfStock = item.stock <= 0;
            option.className = `select-option ${isOutOfStock ? 'out-of-stock' : ''}`;
            const displayName = item.brand ? `${item.name} (${item.brand})` : item.name;
            const stockStatus = isOutOfStock ? 
                `(Out of Stock)` : 
                `(In Stock: ${item.stock} ${item.unit})`;
            option.textContent = `${displayName} - ₹${item.price} ${stockStatus}`;
            option.onclick = isOutOfStock ? null : (() => selectItem(index, option.textContent));
            if (isOutOfStock) {
                option.style.cursor = 'not-allowed';
            }
            optionsContainer.appendChild(option);
        }
    });
}

function addItemToBill() {
    const itemSelect = document.querySelector('.select-selected');
    const quantity = parseFloat(document.getElementById('quantity').value);
    const colorCode = document.getElementById('colorCode').value.trim();
    const customPrice = document.getElementById('customPrice').value ? parseFloat(document.getElementById('customPrice').value) : null;
    
    if (itemSelect.textContent === 'Select Item' || !quantity || quantity <= 0) {
        alert('Please select an item and enter a valid quantity');
        return;
    }

    const stockItems = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock'));
    const selectedIndex = parseInt(itemSelect.getAttribute('data-index'));
    const selectedItem = stockItems[selectedIndex];
    
    if (!selectedItem) {
        alert('Item not found in stock');
        return;
    }

    if (quantity > selectedItem.stock) {
        alert('Not enough stock available');
        return;
    }

    const price = customPrice || selectedItem.price;
    const total = price * quantity;

    currentBillItems.push({
        name: selectedItem.name,
        brand: selectedItem.brand,
        colorCode: colorCode,
        quantity: quantity,
        price: price,
        unit: selectedItem.unit,
        total: total
    });

    // Reset inputs
    document.getElementById('quantity').value = '';
    document.getElementById('colorCode').value = '';
    document.getElementById('customPrice').value = '';
    itemSelect.textContent = 'Select Item';
    itemSelect.removeAttribute('data-value');
    updateBillTable();
}

function updateBillTable() {
    const tbody = document.getElementById('billItems');
    const totalElement = document.getElementById('billTotal');
    const advanceElement = document.getElementById('advanceAmount');
    const discountElement = document.getElementById('discount');
    const discount = discountElement ? parseFloat(discountElement.value) || 0 : 0;
    const advanceAmount = advanceElement ? parseFloat(advanceElement.value) || 0 : 0;
    const paymentMethod = document.getElementById('paymentMethod').value;
    
    tbody.innerHTML = '';
    let grandTotal = 0;

    currentBillItems.forEach((item, index) => {
        const row = document.createElement('tr');
        const displayName = item.colorCode ? `${item.name} (${item.colorCode})` : item.name;
        row.innerHTML = `
            <td>
                <div class="item-name-with-color">
                    <span>${item.name}</span>
                    ${item.colorCode ? `<span class="color-code">(${item.colorCode})</span>` : ''}
                </div>
            </td>
            <td>${item.brand || '-'}</td>
            <td>${item.quantity}</td>
            <td>${item.unit}</td>
            <td>₹${item.price}</td>
            <td>₹${item.total.toFixed(2)}</td>
            <td><button onclick="removeItemFromBill(${index})">Remove</button></td>
        `;
        tbody.appendChild(row);
        grandTotal += item.total;
    });

    // Apply discount
    const totalAfterDiscount = Math.max(0, grandTotal - discount);
    
    // Determine amount to display based on payment method
    const netTotal = paymentMethod === 'pending' ? Math.max(0, totalAfterDiscount - advanceAmount) : totalAfterDiscount;

    // Update the total display (shows amount after discount and advance)
    totalElement.textContent = grandTotal.toFixed(2);
    
    // Update the total after discount
    const totalAfterDiscountElement = document.getElementById('totalAfterDiscount') || document.createElement('span');
    totalAfterDiscountElement.id = 'totalAfterDiscount';
    totalAfterDiscountElement.textContent = netTotal.toFixed(2);
    
    // Update advance and balance display
    const balanceElement = document.getElementById('balanceAmount') || document.createElement('div');
    
    if (paymentMethod === 'pending') {
        balanceElement.id = 'balanceAmount';
        balanceElement.style.marginTop = '10px';
        balanceElement.style.fontWeight = 'bold';
        balanceElement.style.color = '#d32f2f';
        
        const balance = Math.max(0, totalAfterDiscount - advanceAmount);
        balanceElement.innerHTML = `
            <div style="display: flex; justify-content: space-between; margin-bottom: 5px;">
                <span>Subtotal:</span>
                <span>₹${grandTotal.toFixed(2)}</span>
            </div>
            <div style="display: flex; justify-content: space-between; margin-bottom: 5px;">
                <span>Discount:</span>
                <span>-₹${discount.toFixed(2)}</span>
            </div>
            <div style="display: flex; justify-content: space-between; margin-bottom: 5px; border-top: 1px solid #ddd; padding-top: 5px;">
                <span>Total After Discount:</span>
                <span>₹${totalAfterDiscount.toFixed(2)}</span>
            </div>
            <div style="display: flex; justify-content: space-between; margin-bottom: 5px;">
                <span>Advance Paid:</span>
                <span>₹${advanceAmount.toFixed(2)}</span>
            </div>
            <div style="display: flex; justify-content: space-between; font-size: 1.1em;">
                <span>Balance Amount:</span>
                <span>₹${balance.toFixed(2)}</span>
            </div>
        `;
        
        // Insert after the total element if not already there
        if (!document.getElementById('balanceAmount')) {
            totalElement.parentNode.insertBefore(balanceElement, totalElement.nextSibling);
        }
    } else {
        // For non-pending payments, show a simpler breakdown
        balanceElement.id = 'balanceAmount';
        balanceElement.style.marginTop = '10px';
        balanceElement.style.fontWeight = 'bold';
        balanceElement.style.color = '#2e7d32';
        
        balanceElement.innerHTML = `
            <div style="display: flex; justify-content: space-between; margin-bottom: 5px;">
                <span>Subtotal:</span>
                <span>₹${grandTotal.toFixed(2)}</span>
            </div>
            <div style="display: flex; justify-content: space-between; margin-bottom: 5px;">
                <span>Discount:</span>
                <span>-₹${discount.toFixed(2)}</span>
            </div>
            <div style="display: flex; justify-content: space-between; border-top: 1px solid #ddd; padding-top: 5px;">
                <strong>Total Payable:</strong>
                <strong>₹${totalAfterDiscount.toFixed(2)}</strong>
            </div>
        `;
        
        // Insert after the total element if not already there
        if (!document.getElementById('balanceAmount')) {
            totalElement.parentNode.insertBefore(balanceElement, totalElement.nextSibling);
        }
    }
}

function removeItemFromBill(index) {
    currentBillItems.splice(index, 1);
    updateBillTable();
}

function toggleAdvanceField() {
    const paymentMethod = document.getElementById('paymentMethod').value;
    const advancePaymentGroup = document.getElementById('advancePaymentGroup');
    if (paymentMethod === 'pending') {
        advancePaymentGroup.style.display = 'block';
    } else {
        advancePaymentGroup.style.display = 'none';
        document.getElementById('advanceAmount').value = '0';
        updateBillTotal();
    }
}

function generateInvoice(status = 'completed', existingInvoice = null) {
    const customerName = document.getElementById('customerName').value;
    const customerPhone = document.getElementById('customerPhone').value;
    const customerAddress = document.getElementById('customerAddress').value;
    const paymentMethod = document.getElementById('paymentMethod').value;
    const advanceElement = document.getElementById('advanceAmount');
    const advanceAmount = advanceElement ? parseFloat(advanceElement.value) || 0 : 0;
    
    // Get manual date if provided, otherwise use current date
    const manualDateInput = document.getElementById('manualInvoiceDate');
    let invoiceDate;
    
    if (manualDateInput && manualDateInput.value) {
        // Format the date as DD/MM/YYYY
        const date = new Date(manualDateInput.value);
        invoiceDate = date.toLocaleDateString('en-IN', {
            day: '2-digit',
            month: '2-digit',
            year: 'numeric'
        });
        // Clear the input for next time
        manualDateInput.value = '';
    } else {
        // Use current date if no manual date provided
        const today = new Date();
        invoiceDate = today.toLocaleDateString('en-IN', {
            day: '2-digit',
            month: '2-digit',
            year: 'numeric'
        });
    }
    
    // Determine the invoice status based on payment method and status parameter
    let invoiceStatus = status.toLowerCase();
    if (paymentMethod === 'pending') {
        invoiceStatus = 'pending';
    } else if (paymentMethod !== 'cash' && invoiceStatus !== 'pending') {
        invoiceStatus = 'completed';
    }

    if (!customerName || currentBillItems.length === 0) {
        alert('Please enter customer name and add items to the bill');
        return;
    }

    let invoiceCounter = parseInt(localStorage.getItem(STORAGE_PREFIX + 'invoiceCounter') || '1');
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices')) || [];
    const processedSales = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'processedSales')) || [];

    const formattedDate = invoiceDate;

    const subtotal = currentBillItems.reduce((sum, item) => sum + item.total, 0);
    const discount = parseFloat(document.getElementById('discount').value) || 0;
    const totalAfterDiscount = Math.max(0, subtotal - discount);
    const balanceAmount = Math.max(0, totalAfterDiscount - advanceAmount);
    
    // For new invoices, generate a new ID. For edits, use the existing invoice ID
    const invoiceId = existingInvoice ? 
        existingInvoice.invoiceId : 
        generateInvoiceId();
        
    const invoice = {
        invoiceId: invoiceId,
        date: formattedDate,
        customerName,
        customerPhone,
        customerAddress,
        paymentMethod,
        items: [...currentBillItems],
        subtotal: subtotal,
        discount: discount,
        total: totalAfterDiscount,
        advance: advanceAmount,
        balance: balanceAmount,
        status: invoiceStatus,
        createdAt: existingInvoice ? (existingInvoice.createdAt || new Date().toISOString()) : new Date().toISOString()
    };
    
    // If we're editing an invoice, remove the old version from the invoices array
    if (existingInvoice) {
        const invoiceIndex = invoices.findIndex(inv => inv.invoiceId === existingInvoice.invoiceId);
        if (invoiceIndex !== -1) {
            invoices.splice(invoiceIndex, 1);
        }
    }

    // Update stock quantities
    const stock = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock')) || [];
    
    if (existingInvoice) {
        // For edited invoices, we need to handle stock adjustments differently
        // First, return the stock for items in the original invoice
        existingInvoice.items.forEach(oldItem => {
            const stockItem = stock.find(s => s.name === oldItem.name);
            if (stockItem) {
                stockItem.stock += oldItem.quantity;
                stockItem.lastUpdated = new Date().toLocaleDateString();
            }
        });
        
        // Then deduct stock for items in the updated invoice
        currentBillItems.forEach(newItem => {
            const stockItem = stock.find(s => s.name === newItem.name);
            if (stockItem) {
                stockItem.stock -= newItem.quantity;
                stockItem.lastUpdated = new Date().toLocaleDateString();
            }
        });
    } else {
        // For new invoices, simply deduct stock
        currentBillItems.forEach(item => {
            const stockItem = stock.find(s => s.name === item.name);
            if (stockItem) {
                stockItem.stock -= item.quantity;
                stockItem.lastUpdated = new Date().toLocaleDateString();
            }
        });
    }

    // Save updated stock
    localStorage.setItem(STORAGE_PREFIX + 'stock', JSON.stringify(stock));

    // Save the invoice
    const savedInvoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices')) || [];
    if (existingInvoice) {
        const index = savedInvoices.findIndex(inv => inv.invoiceId === existingInvoice.invoiceId);
        if (index !== -1) {
            savedInvoices[index] = invoice;
        }
    } else {
        savedInvoices.push(invoice);
        // Only increment counter for new invoices
        localStorage.setItem(STORAGE_PREFIX + 'invoiceCounter', (invoiceCounter + 1).toString());
    }
    localStorage.setItem(STORAGE_PREFIX + 'invoices', JSON.stringify(savedInvoices));

    // Save to processed sales only if paid
    if (invoiceStatus === 'completed') {
        const sale = {
            date: new Date().toLocaleDateString(),
            amount: invoice.total,
            invoiceId: invoice.invoiceId,
            customerName: invoice.customerName,
            paymentMethod: invoice.paymentMethod,
            timestamp: new Date().toISOString()
        };
        processedSales.push(sale);
        localStorage.setItem(STORAGE_PREFIX + 'processedSales', JSON.stringify(processedSales));
    }

    // Clear current bill
    currentBillItems = [];
    document.getElementById('customerName').value = '';
    document.getElementById('customerPhone').value = '';
    updateBillTable();

    // Print the invoice
    printInvoice(invoice);

    return invoice;
}

function downloadInvoice(invoice) {
    try {
        const formattedDate = invoice.date;
        // Format payment method for display
        let paymentMethodDisplay = 'Cash';
        if (invoice.paymentMethod) {
            if (invoice.paymentMethod === 'upi') paymentMethodDisplay = 'UPI';
            else if (invoice.paymentMethod === 'card') paymentMethodDisplay = 'Card';
            else if (invoice.paymentMethod === 'pending') paymentMethodDisplay = 'Pending';
            else paymentMethodDisplay = invoice.paymentMethod.charAt(0).toUpperCase() + invoice.paymentMethod.slice(1);
        }

        const tempDiv = document.createElement('div');
        tempDiv.style.position = 'absolute';
        tempDiv.style.left = '-9999px';
        tempDiv.style.width = '190mm';  // Reduced from 210mm to account for margins
        tempDiv.style.minHeight = '277mm'; // Reduced from 297mm to account for margins
        tempDiv.style.padding = '10mm';
        tempDiv.style.backgroundColor = 'white';
        tempDiv.style.boxSizing = 'border-box';
        tempDiv.style.margin = '0 auto';
        tempDiv.style.fontFamily = 'Arial, sans-serif';
        tempDiv.style.fontSize = '10px';
        tempDiv.style.color = '#000';
        tempDiv.style.overflow = 'hidden';
        
        tempDiv.innerHTML = `
            <style>
     @page { size: A4; margin: 15mm; }
                body { 
                    font-family: Arial, sans-serif;
                    margin: 0;
                    padding: 20px;
                    color: #000;
                    font-size: 14px;
                }
                .header {
                    text-align: center;
                    margin-bottom: 20px;
                }
                .cash-memo {
                    font-size: 20px;
                    font-weight: bold;
                    margin-bottom: 10px;
                }
                .company-name {
                    font-size: 28px;
                    font-weight: bold;
                    margin: 10px 0;
                }
                .contact-info {
                    font-size: 14px;
                    margin: 5px 0;
                }
                .invoice-details {
                    margin: 20px 0;
                    font-size: 14px;
                }
                .invoice-details > div {
                    margin: 5px 0;
                }
                table {
                    width: 100%;
                    border-collapse: collapse;
                    margin: 20px 0;
                }
                th, td {
                    border: 1px solid #000;
                    padding: 10px;
                    text-align: left;
                }
                th {
                    background-color: #fff;
                    font-size: 15px;
                }
                td {
                    font-size: 14px;
                }
                td:first-child {
                    width: 35%;
                }
                .total-amount {
                    text-align: right;
                    margin: 20px 0;
                    font-size: 16px;
                    font-weight: bold;
                }
                .footer {
                    margin-top: 40px;
                    text-align: center;
                    font-size: 13px;
                }
                .contact-footer {
                    margin-top: 10px;
                    text-align: center;
                    font-size: 13px;
                }
                .watermark {
                    position: fixed;
                    top: 50%;
                    left: 50%;
                    transform: translate(-50%, -50%) rotate(-45deg);
                    font-size: 100px;
                    opacity: 0.1;
                    pointer-events: none;
                    z-index: -1;
                }
                @media print {
                    body { margin: 0; }
                    button { display: none; }
                }
            </style>
        </head>
        <body>
            ${isDuplicate ? '<div class="watermark">DUPLICATE</div>' : ''}
            <div class="header">
                <div class="cash-memo">CASH MEMO / BILL</div>
                <div class="cash-memo">Rough Estimate</div>
            </div>
            
            <div class="invoice-details">
                <div><strong>Invoice #${invoice.invoiceId}</strong></div>
                <div><strong>Customer Name:</strong> ${invoice.customerName}</div>
                <div><strong>Phone:</strong> ${invoice.customerPhone || 'N/A'}</div>
                <div><strong>Date:</strong> ${formattedDate}</div>
                <div><strong>Payment Method:</strong> ${paymentMethodDisplay}</div>
            </div>

            <table>
                <thead>
                    <tr>
                        <th>Item</th>
                        <th>Brand</th>
                        <th>Quantity</th>
                        <th>Unit</th>
                        <th>Price</th>
                        <th>Total</th>
                    </tr>
                </thead>
                <tbody>
                    ${invoice.items.map((item) => `
                        <tr>
                            <td>${item.colorCode ? `${item.name} (${item.colorCode})` : item.name}</td>
                            <td>${item.brand || '-'}</td>
                            <td>${item.quantity}</td>
                            <td>${item.unit}</td>
                            <td>₹${item.price}</td>
                            <td>₹${item.total}</td>
                        </tr>
                    `).join('')}
                </tbody>
            </table>

            <div style="margin-top: 20px; text-align: right; font-size: 14px; font-weight: bold;">
                <div style="padding: 10px; background-color: #f9f9f9; border: 1px solid #000; margin-bottom: 5px;">
                    <strong>Subtotal:</strong> ₹${(invoice.total + (invoice.discount || 0)).toFixed(2)}
                </div>
                ${invoice.discount > 0 ? `
                    <div style="padding: 10px; background-color: #fff0f0; border: 1px solid #000; margin-bottom: 5px; color: #cc0000;">
                        <strong>Discount:</strong> -₹${invoice.discount.toFixed(2)}
                    </div>
                ` : ''}
                <div style="padding: 10px; background-color: #f9f9f9; border: 1px solid #000; margin-bottom: 5px; margin-top: 10px; font-size: 15px;">
                    <strong>Total Amount:</strong> ₹${invoice.total.toFixed(2)}
                </div>
                ${invoice.advance > 0 ? `
                    <div style="padding: 10px; background-color: #f0f8ff; border: 1px solid #000; margin-bottom: 5px; color: #0066cc;">
                        <strong>Advance Paid:</strong> ₹${invoice.advance.toFixed(2)}
                    </div>
                    <div style="padding: 10px; background-color: #f0fff0; border: 1px solid #000; margin-bottom: 5px; color: #008000;">
                        <strong>Balance Amount:</strong> ₹${invoice.balance.toFixed(2)}
                    </div>
                ` : ''}
            </div>

            <div class="footer">
                Thank you for shopping!
            </div>
            <div class="contact-footer">
                For any queries, please contact us at +91 9368333309
            </div>

            <hr style="border: none; height: 2px; background-color: black;">

            <button onclick="window.print()" style="margin-top: 20px; padding: 8px 16px;">Print Invoice</button>
        </body>
        </html>
    `;
        document.body.appendChild(tempDiv);

        // Add a small delay to ensure the DOM is updated
        setTimeout(() => {
            html2canvas(tempDiv, {
                scale: 2,
                backgroundColor: '#ffffff',
                logging: false,
                useCORS: true,
                allowTaint: true,
                width: 794, // A4 width in pixels at 96 DPI (210mm)
                windowWidth: 794,
                height: 1123, // A4 height in pixels at 96 DPI (297mm)
                scrollX: 0,
                scrollY: 0,
                x: 0,
                y: 0,
                scale: 2, // Higher scale for better quality
                dpi: 300,
                letterRendering: true,
                useCORS: true,
                imageTimeout: 15000,
                orientation: 'portrait'
            }).then(canvas => {
                try {
                    const link = document.createElement('a');
                    const fileName = `Invoice-${invoice.invoiceId || 'NA'}-${new Date().getTime()}.png`;
                    link.download = fileName;
                    link.href = canvas.toDataURL('image/png');
                    link.click();
                    console.log('Invoice download started:', fileName);
                } catch (error) {
                    console.error('Error creating download link:', error);
                    alert('Error creating download. Please try again.');
                } finally {
                    // Clean up
                    if (document.body.contains(tempDiv)) {
                        document.body.removeChild(tempDiv);
                    }
                }
            }).catch(error => {
                console.error('Error generating invoice image:', error);
                alert('Error generating invoice. Please try again.');
                if (document.body.contains(tempDiv)) {
                    document.body.removeChild(tempDiv);
                }
            });
        }, 500);
    } catch (error) {
        console.error('Error in downloadInvoice:', error);
        alert('An error occurred while preparing the invoice for download.');
    }
}

function downloadBill() {
    if (currentBillItems.length === 0) {
        alert('Please add items to the bill first');
        return;
    }

    const customerName = document.getElementById('customerName').value.trim();
    const customerPhone = document.getElementById('customerPhone').value.trim();

    if (!customerName || !customerPhone) {
        alert('Please enter customer name and phone number');
        return;
    }

    // Create a temporary div for the bill
    const billDiv = document.createElement('div');
    billDiv.style.width = '210mm'; // A4 width
    billDiv.style.padding = '20px';
    billDiv.style.backgroundColor = 'white';
    billDiv.style.fontFamily = 'Arial, sans-serif';

    const currentDate = new Date();
    const formattedDate = currentDate.toLocaleDateString('en-IN', {
        day: '2-digit',
        month: '2-digit',
        year: 'numeric'
    });

    // Generate bill HTML matching the cash memo format
    billDiv.innerHTML = `
        <div style="text-align: center; margin-bottom: 10px;">
            <h2 style="margin: 0; font-size: 16px;">CASH MEMO</h2>
            <h1 style="margin: 5px 0; font-size: 24px;">BHAVYA PAINTS</h1>
            <p style="margin: 5px 0; font-size: 12px;">Dream city gate 2, sandkheda</p>
            <p style="margin: 5px 0; font-size: 12px;">Phone: +91 9586333309 | bhavyapaints15@gmail.com</p>
        </div>

        <div style="font-size: 12px; margin: 15px 0;">
            <div><strong>Invoice #:</strong> ${localStorage.getItem(STORAGE_PREFIX + 'invoiceCounter') || '1'}</div>
            <div><strong>Customer Name:</strong> ${customerName}</div>
            <div><strong>Phone:</strong> ${customerPhone}</div>
            <div><strong>Date:</strong> ${formattedDate}</div>
        </div>

        <table style="width: 100%; border-collapse: collapse; margin: 15px 0; font-size: 12px;">
            <thead>
                <tr>
                    <th style="border: 1px solid #000; padding: 8px; text-align: left;">Item</th>
                    <th style="border: 1px solid #000; padding: 8px; text-align: left;">Brand</th>
                    <th style="border: 1px solid #000; padding: 8px; text-align: center;">Quantity</th>
                    <th style="border: 1px solid #000; padding: 8px; text-align: center;">Unit</th>
                    <th style="border: 1px solid #000; padding: 8px; text-align: right;">Price</th>
                    <th style="border: 1px solid #000; padding: 8px; text-align: right;">Total</th>
                </tr>
            </thead>
            <tbody>
                ${currentBillItems.map(item => `
                    <tr>
                        <td style="border: 1px solid #000; padding: 8px;">${item.colorCode ? `${item.name} (${item.colorCode})` : item.name}</td>
                        <td style="border: 1px solid #000; padding: 8px;">${item.brand || '-'}</td>
                        <td style="border: 1px solid #000; padding: 8px; text-align: center;">${item.quantity}</td>
                        <td style="border: 1px solid #000; padding: 8px; text-align: center;">${item.unit}</td>
                        <td style="border: 1px solid #000; padding: 8px; text-align: right;">₹${item.price}</td>
                        <td style="border: 1px solid #000; padding: 8px; text-align: right;">₹${item.total}</td>
                    </tr>
                `).join('')}
            </tbody>
            <tfoot>
                <tr>
                    <td colspan="5" style="border: 1px solid #000; padding: 8px; text-align: right;"><strong>Total Amount:</strong></td>
                    <td style="border: 1px solid #000; padding: 8px; text-align: right;"><strong>₹${currentBillItems.reduce((sum, item) => sum + item.total, 0)}</strong></td>
                </tr>
            </tfoot>
        </table>

        <div style="font-size: 12px; margin-top: 20px; text-align: center;">
            <p style="margin: 5px 0;">Thank you for shopping!</p>
            <p style="margin: 5px 0;">For any queries, please contact us at +91 9586333309</p>
        </div>
    `;

    // Add to document temporarily
}

// Array to store selected invoice IDs
let selectedInvoices = [];

// Toggle invoice selection
function toggleInvoiceSelection(invoiceId, checkbox) {
    const index = selectedInvoices.indexOf(invoiceId);
    if (index === -1) {
        selectedInvoices.push(invoiceId);
    } else {
        selectedInvoices.splice(index, 1);
    }
    updateBulkActionsVisibility();
}

// Confirm before deleting all invoices
function confirmDeleteAllInvoices() {
    if (confirm('Are you sure you want to delete ALL invoices? This action cannot be undone.')) {
        deleteAllInvoices();
    }
}

// Delete all invoices
function deleteAllInvoices() {
    try {
        // Clear all invoices from local storage
        localStorage.setItem(STORAGE_PREFIX + 'invoices', JSON.stringify([]));
        
        // Clear the selected invoices array
        selectedInvoices = [];
        
        // Update the UI
        const currentTab = document.querySelector('.invoice-tabs .active');
        if (currentTab) {
            if (currentTab.id === 'allInvoicesBtn') {
                showInvoices('all');
            } else if (currentTab.id === 'paidInvoicesBtn') {
                showInvoices('paid');
            } else if (currentTab.id === 'pendingInvoicesBtn') {
                showInvoices('pending');
            }
        }
        
        // Show success message
        alert('All invoices have been deleted successfully.');
    } catch (error) {
        console.error('Error deleting all invoices:', error);
        alert('An error occurred while deleting invoices. Please try again.');
    }
}

// Update bulk actions visibility based on selection
function updateBulkActionsVisibility() {
    const bulkActions = document.getElementById('bulkActions');
    if (selectedInvoices.length > 0) {
        bulkActions.style.display = 'block';
    } else {
        bulkActions.style.display = 'none';
    }
}

// Deselect all invoices
function deselectAllInvoices() {
    selectedInvoices = [];
    document.querySelectorAll('.invoice-checkbox').forEach(checkbox => {
        checkbox.checked = false;
    });
    updateBulkActionsVisibility();
}

// Get selected invoices
function getSelectedInvoices() {
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices')) || [];
    return invoices.filter(invoice => selectedInvoices.includes(invoice.invoiceId));
}

// Bulk print invoices
function bulkPrintInvoices() {
    const invoices = getSelectedInvoices();
    if (invoices.length === 0) {
        alert('No invoices selected');
        return;
    }
    
    // Print each invoice in a new window
    invoices.forEach((invoice, index) => {
        setTimeout(() => {
            printInvoice(invoice, false);
        }, index * 1000); // Stagger the print dialogs
    });
}

// Bulk download invoices as PDF
function bulkDownloadInvoices() {
    const invoices = getSelectedInvoices();
    if (invoices.length === 0) {
        alert('No invoices selected');
        return;
    }
    
    // Download each invoice
    invoices.forEach((invoice, index) => {
        setTimeout(() => {
            downloadInvoiceAsPDF(invoice.invoiceId);
        }, index * 1000); // Stagger the downloads
    });
}

// Bulk share invoices (as a list)
async function bulkShareInvoices() {
    const invoices = getSelectedInvoices();
    if (invoices.length === 0) {
        alert('No invoices selected');
        return;
    }
    
    try {
        // Create a summary of selected invoices
        let shareText = `Selected Invoices (${invoices.length}):\n\n`;
        let totalAmount = 0;
        
        invoices.forEach(invoice => {
            shareText += `Invoice #${invoice.invoiceId}\n`;
            shareText += `Customer: ${invoice.customerName}\n`;
            shareText += `Date: ${invoice.date}\n`;
            shareText += `Amount: ₹${invoice.total.toFixed(2)}\n`;
            shareText += `Status: ${invoice.status === 'completed' ? 'Paid' : 'Pending'}\n\n`;
            totalAmount += invoice.total;
        });
        
        shareText += `\nTotal Amount: ₹${totalAmount.toFixed(2)}`;
        
        // Use Web Share API if available
        if (navigator.share) {
            await navigator.share({
                title: `Invoices (${invoices.length})`,
                text: shareText,
            });
        } else {
            // Fallback to copying to clipboard
            await navigator.clipboard.writeText(shareText);
            alert('Invoice details copied to clipboard!');
        }
    } catch (err) {
        console.error('Error sharing invoices:', err);
        alert('Error sharing invoices. Please try again.');
    }
}

function showInvoices(status = 'all') {
    console.log('showInvoices called with status:', status);
    const tbody = document.querySelector('#invoiceList tbody');
    tbody.innerHTML = '';
    
    // Update active tab
    document.querySelectorAll('.invoice-tabs button').forEach(btn => {
        btn.classList.remove('active');
    });
    
    // Set the clicked button as active
    const activeBtn = document.getElementById(`${status}InvoicesBtn`);
    if (activeBtn) {
        activeBtn.classList.add('active');
    } else if (status === 'all') {
        document.getElementById('allInvoicesBtn')?.classList.add('active');
    }

    let invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices') || '[]');
    console.log('Total invoices found:', invoices.length);
    
    // Sort by date (newest first)
    invoices.sort((a, b) => new Date(b.date) - new Date(a.date));

    if (status.toLowerCase() !== 'all') {
        const filterStatus = status.toLowerCase();
        console.log('Filtering for status:', filterStatus);
        invoices = invoices.filter(invoice => {
            // Normalize the status to lowercase for comparison
            const invoiceStatus = (invoice.status || 'pending').toLowerCase();
            
            // For 'paid' filter, show both 'completed' and 'paid' statuses
            if (filterStatus === 'paid') {
                return invoiceStatus === 'completed' || invoiceStatus === 'paid';
            } 
            // For 'pending' filter, only show 'pending' status
            else if (filterStatus === 'pending') {
                return invoiceStatus === 'pending';
            }
            // For any other status filter, do exact match
            return invoiceStatus === filterStatus;
        });
    }
    
    console.log('Invoices after filtering:', invoices.length);

    invoices.forEach(invoice => {
        const formattedDate = new Date(invoice.date).toLocaleDateString('en-IN', {
            day: '2-digit',
            month: '2-digit',
            year: 'numeric'
        });
        
        // Normalize status for display (capitalize first letter)
        const normalizedStatus = invoice.status ? 
            invoice.status.charAt(0).toUpperCase() + invoice.status.slice(1).toLowerCase() : 
            'Pending';
            
        const statusClass = (invoice.status || '').toLowerCase() === 'pending' ? 'warning' : 'success';
        
        const row = document.createElement('tr');
        row.innerHTML = `
            <td>${invoice.invoiceId}</td>
            <td>${invoice.customerName}</td>
            <td>₹${invoice.total.toLocaleString('en-IN')}</td>
            <td>${formattedDate}</td>
            <td><span class="status ${statusClass}">${normalizedStatus}</span></td>
            <td>
                <div class="btn-group">
                    <button onclick="shareInvoice(${JSON.stringify(invoice).replace(/"/g, '&quot;')})" class="btn btn-sm btn-outline-success" title="Share Invoice">
                        <i class="fas fa-share-alt"></i>
                    </button>
                    <button onclick="editInvoice(${invoice.invoiceId})" class="btn btn-sm btn-outline-primary" title="Edit Invoice">
                        <i class="fas fa-edit"></i>
                    </button>
                    <button onclick="printInvoice(${JSON.stringify(invoice).replace(/"/g, '&quot;')})" class="btn btn-sm btn-outline-secondary" title="Print Invoice">
                        <i class="fas fa-print"></i>
                    </button>
                    <button onclick="duplicateInvoice(${invoice.invoiceId})" class="btn btn-sm btn-outline-info" title="Duplicate Invoice">
                        <i class="fas fa-copy"></i>
                    </button>
                    <button onclick="markAsCompleted(${invoice.invoiceId})" class="btn btn-sm btn-outline-warning" title="Mark as Completed">
                        <i class="fas fa-check"></i>
                    </button>
                    <button onclick="deleteInvoice(${invoice.invoiceId})" class="btn btn-sm btn-outline-danger" title="Delete Invoice">
                        <i class="fas fa-trash"></i>
                    </button>
                    <button onclick="downloadInvoice(${JSON.stringify(invoice).replace(/"/g, '&quot;')})" class="btn btn-sm btn-outline-primary">
                        <i class="fas fa-download"></i>
                    </button>
                    <button onclick="shareOnWhatsApp(${JSON.stringify(invoice).replace(/"/g, '&quot;')})" class="btn btn-sm btn-outline-success">
                        <i class="fab fa-whatsapp"></i>
                    </button>
                </div>
            </td>
        `;
        tbody.appendChild(row);
    });
}

function displayInvoices(invoices) {
    const tbody = document.getElementById('invoicesList');
    tbody.innerHTML = '';

    if (invoices.length === 0) {
        const row = document.createElement('tr');
        row.innerHTML = '<td colspan="10" class="no-invoices">No invoices found</td>';
        tbody.appendChild(row);
        return;
    }
    
    // Sort invoices by date (newest first)
    invoices.sort((a, b) => new Date(b.date) - new Date(a.date));
    
    invoices.forEach((invoice) => {
        const row = document.createElement('tr');
        
        // Format date
        const date = new Date(invoice.date);
        const formattedDate = date.toLocaleDateString('en-IN', {
            day: '2-digit',
            month: '2-digit',
            year: 'numeric'
        });
        
        // Calculate totals
        const subtotal = invoice.items.reduce((sum, item) => sum + (item.price * item.quantity), 0);
        const gstAmount = invoice.gstNumber ? (subtotal * 0.18) : 0;
        const totalAmount = subtotal + gstAmount;
        
        // Check payment status
        const paidAmount = invoice.payments ? invoice.payments.reduce((sum, p) => sum + p.amount, 0) : 0;
        const pendingAmount = totalAmount - paidAmount;
        const isPaid = pendingAmount <= 0;
        
        row.innerHTML = `
            <td>${invoice.invoiceNumber || 'N/A'}</td>
            <td>${formattedDate}</td>
            <td>${invoice.customerName || 'Walk-in Customer'}</td>
            <td>${invoice.customerPhone || '-'}</td>
            <td>₹${totalAmount.toFixed(2)}</td>
            <td>₹${paidAmount.toFixed(2)}</td>
            <td>₹${pendingAmount.toFixed(2)}</td>
            <td class="status-cell">
                <span class="status-badge ${isPaid ? 'completed' : 'pending'}">
                    ${isPaid ? 'Paid' : 'Pending'}
                </span>
            </td>
            <td class="actions">
                <div class="action-buttons">
                    <button onclick="printInvoice('${invoice.id}')" class="action-btn" title="Print">
                        <i class="fas fa-print"></i>
                    </button>
                    <button onclick="editInvoice('${invoice.id}')" class="action-btn" title="Edit">
                        <i class="fas fa-edit"></i>
                    </button>
                    <div class="dropdown">
                        <button class="action-btn" title="More options">
                            <i class="fas fa-ellipsis-v"></i>
                        </button>
                        <div class="dropdown-content">
                            <a href="#" onclick="downloadInvoiceAsPDF('${invoice.id}'); return false;">
                                <i class="fas fa-file-pdf"></i> Download PDF
                            </a>
                            <a href="#" onclick="shareInvoice('${invoice.id}'); return false;">
                                <i class="fas fa-share"></i> Share
                            </a>
                            <a href="#" onclick="duplicateInvoice('${invoice.id}'); return false;" class="duplicate">
                                <i class="fas fa-copy"></i> Duplicate
                            </a>
                            <a href="#" onclick="deleteInvoice('${invoice.id}'); return false;" class="delete">
                                <i class="fas fa-trash"></i> Delete
                            </a>
                        </div>
                    </div>
                </div>
            </td>
        `;
        tbody.appendChild(row);
    });
}

function editInvoice(invoiceId) {
    // Convert invoiceId to number since it's stored as a number
    invoiceId = parseInt(invoiceId);
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices')) || [];
    const invoice = invoices.find(inv => inv.invoiceId === invoiceId);
    
    if (!invoice) {
        alert('Invoice not found');
        return;
    }

    // Switch to billing section
    showSection('billing');
    
    // Populate customer details
    document.getElementById('customerName').value = invoice.customerName;
    document.getElementById('customerPhone').value = invoice.customerPhone;
    
    // Set payment method if available
    if (invoice.paymentMethod && document.getElementById('paymentMethod')) {
        document.getElementById('paymentMethod').value = invoice.paymentMethod;
    }
    
    // Clear current bill items and populate with invoice items
    currentBillItems = [];
    invoice.items.forEach(item => {
        currentBillItems.push({...item}); // Create a copy of each item
    });
    
    // Update the bill table
    updateBillTable();
    
    // Store the invoice being edited
    currentEditingInvoice = invoice;
    
    // Update item select dropdown
    updateItemSelect();
    
    // Update section title to indicate edit mode
    document.querySelector('#billing h2').innerHTML = '<i class="fas fa-edit"></i> Edit Invoice #' + invoice.invoiceId;
    
    // Update the action buttons
    const billActions = document.querySelector('.bill-actions');
    billActions.innerHTML = `
        <button onclick="saveEditedInvoice()" class="primary">
            <i class="fas fa-save"></i> Save Changes
        </button>
        <button onclick="cancelEdit()" class="warning">
            <i class="fas fa-times"></i> Cancel
        </button>
    `;
    
    // Set edit mode
    document.getElementById('billing').dataset.editMode = 'true';
    document.getElementById('billing').dataset.editingInvoiceId = invoice.invoiceId;
    document.getElementById('billing').dataset.originalStatus = invoice.status;
}

function printInvoice(invoice, isDuplicate = false, event = null) {
    // Close any open dropdown menus
    document.querySelectorAll('.dropdown-menu.show').forEach(menu => {
        menu.classList.remove('show');
    });
    const formattedDate = invoice.date;

    const printWindow = window.open('', '', 'width=800,height=600');
    if (!printWindow) {
        alert('Please allow pop-ups to print invoices');
        return;
    }

    // Format payment method for display
    let paymentMethodDisplay = 'Cash';
    if (invoice.paymentMethod) {
        if (invoice.paymentMethod === 'upi') paymentMethodDisplay = 'UPI';
        else if (invoice.paymentMethod === 'card') paymentMethodDisplay = 'Card';
        else if (invoice.paymentMethod === 'pending') paymentMethodDisplay = 'Pending';
        else paymentMethodDisplay = invoice.paymentMethod.charAt(0).toUpperCase() + invoice.paymentMethod.slice(1);
    }

    const invoiceHTML = `
        <!DOCTYPE html>
        <html>
        <head>
            <meta charset="UTF-8">
            <title>Invoice #${invoice.invoiceId}</title>
            <style>
                @page { size: A4; margin: 15mm; }
                body { 
                    font-family: Arial, sans-serif;
                    margin: 0;
                    padding: 20px;
                    color: #000;
                    font-size: 14px;
                }
                .header {
                    text-align: center;
                    margin-bottom: 20px;
                }
                .cash-memo {
                    font-size: 20px;
                    font-weight: bold;
                    margin-bottom: 10px;
                }
                .company-name {
                    font-size: 28px;
                    font-weight: bold;
                    margin: 10px 0;
                }
                .contact-info {
                    font-size: 14px;
                    margin: 5px 0;
                }
                .invoice-details {
                    margin: 20px 0;
                    font-size: 14px;
                }
                .invoice-details > div {
                    margin: 5px 0;
                }
                table {
                    width: 100%;
                    border-collapse: collapse;
                    margin: 20px 0;
                }
                th, td {
                    border: 1px solid #000;
                    padding: 10px;
                    text-align: left;
                }
                th {
                    background-color: #fff;
                    font-size: 15px;
                }
                td {
                    font-size: 14px;
                }
                td:first-child {
                    width: 35%;
                }
                .total-amount {
                    text-align: right;
                    margin: 20px 0;
                    font-size: 16px;
                    font-weight: bold;
                }
                .footer {
                    margin-top: 40px;
                    text-align: center;
                    font-size: 13px;
                }
                .contact-footer {
                    margin-top: 10px;
                    text-align: center;
                    font-size: 13px;
                }
                .watermark {
                    position: fixed;
                    top: 50%;
                    left: 50%;
                    transform: translate(-50%, -50%) rotate(-45deg);
                    font-size: 100px;
                    opacity: 0.1;
                    pointer-events: none;
                    z-index: -1;
                }
                @media print {
                    body { margin: 0; }
                    button { display: none; }
                }
            </style>
        </head>
        <body>
            ${isDuplicate ? '<div class="watermark">DUPLICATE</div>' : ''}
            <div class="header">
                <div class="cash-memo">CASH MEMO / BILL</div>
                <div class="cash-memo">Rough Estimate</div>
            </div>
            
            <div class="invoice-details">
                <div><strong>Invoice #${invoice.invoiceId}</strong></div>
                <div><strong>Customer Name:</strong> ${invoice.customerName}</div>
                <div><strong>Phone:</strong> ${invoice.customerPhone || 'N/A'}</div>
                <div><strong>Date:</strong> ${formattedDate}</div>
                <div><strong>Payment Method:</strong> ${paymentMethodDisplay}</div>
            </div>

            <table>
                <thead>
                    <tr>
                        <th>Item</th>
                        <th>Brand</th>
                        <th>Quantity</th>
                        <th>Unit</th>
                        <th>Price</th>
                        <th>Total</th>
                    </tr>
                </thead>
                <tbody>
                    ${invoice.items.map((item) => `
                        <tr>
                            <td>${item.colorCode ? `${item.name} (${item.colorCode})` : item.name}</td>
                            <td>${item.brand || '-'}</td>
                            <td>${item.quantity}</td>
                            <td>${item.unit}</td>
                            <td>₹${item.price}</td>
                            <td>₹${item.total}</td>
                        </tr>
                    `).join('')}
                </tbody>
            </table>
  
            <div style="margin-top: 20px; text-align: right; font-size: 14px; font-weight: bold;">
                <div style="padding: 10px; background-color: #f9f9f9; border: 1px solid #000; margin-bottom: 5px;">
                    <strong>Subtotal:</strong> ₹${(invoice.total + (invoice.discount || 0)).toFixed(2)}
                </div>
                ${invoice.discount > 0 ? `
                    <div style="padding: 10px; background-color: #fff0f0; border: 1px solid #000; margin-bottom: 5px; color: #cc0000;">
                        <strong>Discount:</strong> -₹${invoice.discount.toFixed(2)}
                    </div>
                ` : ''}
                <div style="padding: 10px; background-color: #f9f9f9; border: 1px solid #000; margin-bottom: 5px; margin-top: 10px; font-size: 15px;">
                    <strong>Total Amount:</strong> ₹${invoice.total.toFixed(2)}
                </div>
                ${invoice.advance > 0 ? `
                    <div style="padding: 10px; background-color: #f0f8ff; border: 1px solid #000; margin-bottom: 5px; color: #0066cc;">
                        <strong>Advance Paid:</strong> ₹${invoice.advance.toFixed(2)}
                    </div>
                    <div style="padding: 10px; background-color: #f0fff0; border: 1px solid #000; margin-bottom: 5px; color: #008000;">
                        <strong>Balance Amount:</strong> ₹${invoice.balance.toFixed(2)}
                    </div>
                ` : ''}
            </div>

            <div class="footer">
                Thank you for shopping!
            </div>
            <div class="contact-footer">
                For any queries, please contact us at +91 9368333309
            </div>

            <hr style="border: none; height: 2px; background-color: black;">

            <button onclick="window.print()" style="margin-top: 20px; padding: 8px 16px;">Print Invoice</button>
        </body>
        </html>
    `;

    printWindow.document.write(invoiceHTML);
    printWindow.document.close();
}

// Regular Customers
function showRegularCustomers() {
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices')) || [];
    const today = new Date();
    const fiveDaysAgo = new Date(today);
    fiveDaysAgo.setDate(today.getDate() - 5);

    // Group invoices by customer
    const customerStats = {};
    invoices.forEach(invoice => {
        if (!customerStats[invoice.customerName]) {
            customerStats[invoice.customerName] = {
                name: invoice.customerName,
                phone: invoice.customerPhone,
                visits: 0,
                lastVisit: null,
                totalSpent: 0
            };
        }
        
        const customer = customerStats[invoice.customerName];
        customer.visits++;
        customer.totalSpent += invoice.total;
        
        const invoiceDate = new Date(invoice.date);
        if (!customer.lastVisit || invoiceDate > new Date(customer.lastVisit)) {
            customer.lastVisit = invoice.date;
        }
    });

    // Filter and sort regular customers
    const regularCustomers = Object.values(customerStats)
        .filter(customer => customer.visits >= 3 || new Date(customer.lastVisit) >= fiveDaysAgo)
        .sort((a, b) => b.visits - a.visits);

    // Update the table
    const tbody = document.getElementById('regularCustomersItems');
    tbody.innerHTML = '';
    
    regularCustomers.forEach(customer => {
        const row = tbody.insertRow();
        row.innerHTML = `
            <td>${customer.name}</td>
            <td>${customer.phone}</td>
            <td>${customer.visits}</td>
            <td>${customer.lastVisit}</td>
            <td>₹${customer.totalSpent.toLocaleString('en-IN')}</td>
        `;
    });

    // Show regular customers section and hide invoice list
    document.querySelector('.invoice-list').classList.add('hidden');
    document.getElementById('regularCustomersSection').classList.remove('hidden');
}

function showInvoices(status = 'all') {
    // Hide other sections and show invoices
    document.getElementById('regularCustomersSection').classList.add('hidden');
    document.querySelector('.invoice-list').classList.remove('hidden');
    
    // Get invoices and update table
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices')) || [];
    const filteredInvoices = status === 'all' 
        ? invoices 
        : invoices.filter(inv => inv.status === status);
    
    const tbody = document.getElementById('invoiceItems');
    tbody.innerHTML = '';
    // Sort by invoice number descending
    const sortedInvoices = [...filteredInvoices].sort((a, b) => {
        const ida = parseInt(a.invoiceId, 10) || 0;
        const idb = parseInt(b.invoiceId, 10) || 0;
        return idb - ida;
    });

    sortedInvoices.forEach(invoice => {
        const row = document.createElement('tr');
        const statusClass = invoice.status === 'Completed' ? 'success' : 'warning';
        
        row.innerHTML = `
            <td>${invoice.invoiceId}</td>
            <td>${invoice.customerName}</td>
            <td>₹${invoice.total.toLocaleString('en-IN')}</td>
            <td>${invoice.date}</td>
            <td>
                <span class="status-badge ${statusClass}">
                    ${invoice.status.charAt(0).toUpperCase() + invoice.status.slice(1)}
                </span>
            </td>
            <td class="actions-cell">
                <div class="dropdown">
                    <button class="btn-icon dropdown-toggle">
                        <i class="fas fa-ellipsis-v"></i>
                    </button>
                    <div class="dropdown-menu">
                        <button onclick="editInvoice(${invoice.invoiceId})" class="dropdown-item">
                            <i class="fas fa-edit"></i> Edit
                        </button>
                        <button onclick="printInvoice(${JSON.stringify(invoice).replace(/"/g, '&quot;')}, false)" class="dropdown-item">
                            <i class="fas fa-print"></i> Print
                        </button>
                        <button onclick="printInvoice(${JSON.stringify(invoice).replace(/"/g, '&quot;')}, true)" class="dropdown-item">
                            <i class="fas fa-copy"></i> Duplicate
                        </button>
                        ${invoice.status.toLowerCase() === 'pending' ? `
                        <button onclick="markSingleInvoiceAsPaid('${invoice.invoiceId}')" class="dropdown-item text-success">
                            <i class="fas fa-check"></i> Mark as Paid
                        </button>
                        ` : ''}
                        <button onclick="deleteInvoice(${invoice.invoiceId})" class="dropdown-item text-danger">
                            <i class="fas fa-trash"></i> Delete
                        </button>
                        <button onclick="downloadInvoice(${JSON.stringify(invoice).replace(/"/g, '&quot;')})" class="dropdown-item">
                            <i class="fas fa-download"></i> Download
                        </button>
                        <button onclick="shareInvoice(${JSON.stringify(invoice).replace(/"/g, '&quot;')})" class="dropdown-item">
                            <i class="fas fa-share-alt"></i> Share Invoice
                        </button>
                    </div>
                </div>
            </td>
        `;
        tbody.appendChild(row);
        
        // Add click event listener to toggle dropdown
        const dropdown = row.querySelector('.dropdown-toggle');
        dropdown.addEventListener('click', (e) => {
            e.stopPropagation();
            const menu = row.querySelector('.dropdown-menu');
            // Close all other open dropdowns
            document.querySelectorAll('.dropdown-menu.show').forEach(m => {
                if (m !== menu) m.classList.remove('show');
            });
            menu.classList.toggle('show');
        });
    });

    document.body.appendChild(shareMenu);
    shareMenu.style.top = `${window.innerHeight / 2}px`;
    shareMenu.style.left = `${window.innerWidth / 2}px`;

    document.addEventListener('click', () => {
        shareMenu.remove();
    });
}

// ... (rest of the code remains the same)

function displayInvoices(invoices) {
    const tbody = document.getElementById('invoiceList');
    tbody.innerHTML = '';
    
    // Add a select all checkbox in the header
    const headerRow = document.createElement('tr');
    headerRow.innerHTML = `
        <th style="width: 30px;">
            <input type="checkbox" id="selectAllInvoices" onchange="toggleSelectAllInvoices(this)">
        </th>
        <th>Invoice #</th>
        <th>Date</th>
        <th>Customer</th>
        <th>Amount</th>
        <th>Status</th>
        <th>Actions</th>
    `;
    tbody.appendChild(headerRow);

    // Add the toggleSelectAllInvoices function
    window.toggleSelectAllInvoices = function(checkbox) {
        const checkboxes = document.querySelectorAll('.invoice-checkbox');
        checkboxes.forEach(cb => {
            cb.checked = checkbox.checked;
            const invoiceId = cb.getAttribute('data-invoice-id');
            if (checkbox.checked && !selectedInvoices.includes(invoiceId)) {
                selectedInvoices.push(invoiceId);
            } else if (!checkbox.checked) {
                const index = selectedInvoices.indexOf(invoiceId);
                if (index > -1) {
                    selectedInvoices.splice(index, 1);
                }
            }
        });
        updateBulkActionsVisibility();
    };

    // Sort by invoice number descending
    const sorted = [...invoices].sort((a, b) => {
        const ida = parseInt(a.invoiceId, 10) || 0;
        const idb = parseInt(b.invoiceId, 10) || 0;
        return idb - ida;
    });

    sorted.forEach(invoice => {
        const row = document.createElement('tr');
        const isSelected = selectedInvoices.includes(invoice.invoiceId);
        row.innerHTML = `
            <td style="text-align: center;">
                <input type="checkbox" class="invoice-checkbox" 
                       data-invoice-id="${invoice.invoiceId}" 
                       ${isSelected ? 'checked' : ''}
                       onchange="toggleInvoiceSelection('${invoice.invoiceId}', this)">
            </td>
            <td>${invoice.invoiceId || 'N/A'}</td>
            <td>${invoice.date || 'N/A'}</td>
            <td>${invoice.customerName || 'N/A'}</td>
            <td>₹${invoice.total ? parseFloat(invoice.total).toFixed(2) : '0.00'}</td>
            <td><span class="status-badge ${invoice.status === 'completed' ? 'status-completed' : 'status-pending'}">
                ${invoice.status === 'completed' ? 'Paid' : 'Pending'}
            </span></td>
            <td>
                <div class="action-buttons">
                    <button onclick="shareInvoice(${JSON.stringify(invoice).replace(/"/g, '&quot;')})" class="action-btn share-btn" title="Share">
                        <i class="fas fa-share-alt"></i>
                    </button>
                    <button onclick="printInvoice(${JSON.stringify(invoice).replace(/"/g, '&quot;')})" class="action-btn print-btn" title="Print">
                        <i class="fas fa-print"></i>
                    </button>
                    <button onclick="editInvoice('${invoice.invoiceId}')" class="action-btn edit-btn" title="Edit">
                        <i class="fas fa-edit"></i>
                    </button>
                    <button onclick="deleteInvoice('${invoice.invoiceId}')" class="action-btn delete-btn" title="Delete">
                        <i class="fas fa-trash"></i>
                    </button>
                    <button onclick="downloadInvoice(${JSON.stringify(invoice).replace(/"/g, '&quot;')})" class="action-btn" title="Download">
                        <i class="fas fa-download"></i>
                    </button>
                </div>
            </td>
        `;
        tbody.appendChild(row);
    });
}

function editInvoice(invoiceId) {
    // Convert invoiceId to number since it's stored as a number
    invoiceId = parseInt(invoiceId);
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices')) || [];
    const invoice = invoices.find(inv => inv.invoiceId === invoiceId);
    
    if (!invoice) {
        alert('Invoice not found');
        return;
    }

    // Switch to billing section
    showSection('billing');
    
    // Populate customer details
    document.getElementById('customerName').value = invoice.customerName;
    document.getElementById('customerPhone').value = invoice.customerPhone;
    
    // Set payment method if available
    if (invoice.paymentMethod && document.getElementById('paymentMethod')) {
        document.getElementById('paymentMethod').value = invoice.paymentMethod;
    }
    
    // Clear current bill items and populate with invoice items
    currentBillItems = [];
    invoice.items.forEach(item => {
        currentBillItems.push({...item}); // Create a copy of each item
    });
    
    // Update the bill table
    updateBillTable();
    
    // Store the invoice being edited
    currentEditingInvoice = invoice;
    
    // Update item select dropdown
    updateItemSelect();
    
    // Update section title to indicate edit mode
    document.querySelector('#billing h2').innerHTML = '<i class="fas fa-edit"></i> Edit Invoice #' + invoice.invoiceId;
    
    // Update the action buttons
    const billActions = document.querySelector('.bill-actions');
    billActions.innerHTML = `
        <button onclick="saveEditedInvoice()" class="primary">
            <i class="fas fa-save"></i> Save Changes
        </button>
        <button onclick="cancelEdit()" class="warning">
            <i class="fas fa-times"></i> Cancel
        </button>
    `;
    
    // Set edit mode
    document.getElementById('billing').dataset.editMode = 'true';
    document.getElementById('billing').dataset.editingInvoiceId = invoice.invoiceId;
    document.getElementById('billing').dataset.originalStatus = invoice.status;
}

function saveEditedInvoice() {
    if (!currentEditingInvoice) return;

    const customerName = document.getElementById('customerName').value;
    const customerPhone = document.getElementById('customerPhone').value;

    if (!customerName || !customerPhone) {
        alert('Please fill in customer details');
        return;
    }

    if (currentBillItems.length === 0) {
        alert('Please add items to the bill');
        return;
    }

    // Get the original status from the dataset or use the current status
    const originalStatus = document.getElementById('billing').dataset.originalStatus || currentEditingInvoice.status;
    
    // Generate the invoice using the existing invoice data
    const updatedInvoice = generateInvoice(originalStatus, currentEditingInvoice);
    
    // Show success message
    alert('Invoice #' + updatedInvoice.invoiceId + ' has been updated successfully!');
    
    // Reset edit mode
    cancelEdit();
    
    // Switch back to invoices section and refresh the list
    showSection('invoices');
    showInvoices();
}

function cancelEdit() {
    // Reset the form
    document.getElementById('customerName').value = '';
    document.getElementById('customerPhone').value = '';
    currentBillItems = [];
    currentEditingInvoice = null;
    updateBillTable();
    
    // Reset section title
    document.querySelector('#billing h2').innerHTML = '<i class="fas fa-file-invoice"></i> New Bill';
    
    // Reset the action buttons
    const billActions = document.querySelector('.bill-actions');
    billActions.innerHTML = `
        <button onclick="generateInvoice('Completed')" class="primary">
            <i class="fas fa-file-invoice-dollar"></i> Generate Paid Invoice
        </button>
        <button onclick="generateInvoice('Pending')" class="warning">
            <i class="fas fa-clock"></i> Save as Pending
        </button>
    `;
    
    // Clear edit mode
    document.getElementById('billing').dataset.editMode = 'false';
    document.getElementById('billing').dataset.editingInvoiceId = '';
    document.getElementById('billing').dataset.originalStatus = '';
    
    // Switch back to invoices section
    showSection('invoices');
    showInvoices();
}

function toggleInvoiceStatus(invoiceId) {
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices')) || [];
    const invoice = invoices.find(inv => inv.invoiceId === invoiceId);
    
    if (invoice) {
        const newStatus = invoice.status === 'Completed' ? 'Pending' : 'Completed';
        
        // Get current stock
        const stock = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock'));
        
        // If changing from Completed to Pending, add items back to stock
        if (invoice.status === 'Completed' && newStatus === 'Pending') {
            invoice.items.forEach(item => {
                const stockItem = stock.find(item => item.name === item.name);
                if (stockItem) {
                    stockItem.stock += item.quantity;
                }
            });
        }
        // If changing from Pending to Completed, remove items from stock
        else if (invoice.status === 'Pending' && newStatus === 'Completed') {
            // First verify we have enough stock
            for (const item of invoice.items) {
                const stockItem = stock.find(s => s.name === item.name);
                if (!stockItem || stockItem.stock < item.quantity) {
                    alert(`Not enough stock for ${item.name}. Cannot mark as completed.`);
                    return;
                }
            }
            // If we have enough stock, update it
            invoice.items.forEach(item => {
                const stockItem = stock.find(s => s.name === item.name);
                if (stockItem) {
                    stockItem.stock -= item.quantity;
                }
            });
        }
        
        // Update the invoice status
        invoice.status = newStatus;
        
        // Save changes
        localStorage.setItem(STORAGE_PREFIX + 'stock', JSON.stringify(stock));
        localStorage.setItem(STORAGE_PREFIX + 'invoices', JSON.stringify(invoices));
        
        // Refresh the display
        showInvoices();
        updateStockTable();
        
        // Show confirmation
        alert(`Invoice #${invoiceId} has been marked as ${newStatus}`);
    }
}

function deleteInvoice(invoiceId) {
    if (confirm('Are you sure you want to delete this invoice?')) {
        let invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices') || '[]');
        
        // Convert invoiceId to the same type as stored in the invoice object
        invoiceId = typeof invoiceId === 'string' ? parseInt(invoiceId, 10) : invoiceId;
        
        console.log('Deleting invoice ID:', invoiceId, 'Type:', typeof invoiceId);
        console.log('All invoices before deletion:', invoices);
        
        // Find the invoice to be deleted
        const deletedInvoice = invoices.find(inv => {
            const invId = typeof inv.invoiceId === 'string' ? parseInt(inv.invoiceId, 10) : inv.invoiceId;
            return invId === invoiceId;
        });
        
        if (deletedInvoice) {
            console.log('Found invoice to delete:', deletedInvoice);
            
            // Handle invoice counter update
            const deletedNumber = parseInt(deletedInvoice.invoiceId);
            if (!isNaN(deletedNumber)) {
                const currentCounter = parseInt(localStorage.getItem(STORAGE_PREFIX + 'invoiceCounter') || '1');
                if (deletedNumber >= currentCounter) {
                    localStorage.setItem(STORAGE_PREFIX + 'invoiceCounter', deletedNumber.toString());
                }
            }
            
            // Remove the invoice with proper type comparison
            invoices = invoices.filter(inv => {
                const invId = typeof inv.invoiceId === 'string' ? parseInt(inv.invoiceId, 10) : inv.invoiceId;
                return invId !== invoiceId;
            });
            
            console.log('Invoices after deletion:', invoices);
            
            // Update localStorage
            localStorage.setItem(STORAGE_PREFIX + 'invoices', JSON.stringify(invoices));
            
            // Refresh the UI
            showInvoices('all');
            updateDashboard();
            
            console.log('Invoice deleted successfully');
        } else {
            console.log('Invoice not found with ID:', invoiceId);
            alert('Invoice not found!');
        }
    }
}

function searchInvoices() {
    const searchTerm = document.getElementById('customerSearch').value.toLowerCase();
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices'));
    const filteredInvoices = invoices.filter(invoice => 
        invoice.customerName.toLowerCase().includes(searchTerm)
    );
    displayInvoices(filteredInvoices);
}

function filterByDate(date) {
    if (!date) {
        showInvoices('all');
        return;
    }
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices'));
    const filteredInvoices = invoices.filter(invoice => 
        invoice.date === new Date(date).toLocaleDateString('en-IN', {
            day: '2-digit',
            month: '2-digit',
            year: 'numeric'
        })
    );
    displayInvoices(filteredInvoices);
}

function filterStockByDate(date) {
    if (!date) return;
    const stockItems = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock'));
    const filteredItems = stockItems.filter(item => 
        item.lastUpdated === new Date(date).toLocaleDateString('en-IN', {
            day: '2-digit',
            month: '2-digit',
            year: 'numeric'
        })
    );
    displayStockItems(filteredItems);
}

// Dashboard
function resetAllSales() {
    if (confirm('Are you sure you want to reset all sales data? This will remove all invoices and returns but keep stock data.')) {
        localStorage.removeItem(STORAGE_PREFIX + 'invoices');
        localStorage.removeItem(STORAGE_PREFIX + 'returns');
        updateDashboard();
        if (document.getElementById('invoices').classList.contains('active')) {
            showInvoices('all');
        }
        if (document.getElementById('returnsSection') && !document.getElementById('returnsSection').classList.contains('hidden')) {
            displayReturns();
        }
        alert('All sales data has been reset successfully!');
    }
}

function resetSalesWithConfirmation(days) {
    const confirmMessage = `Are you sure you want to reset all sales from the last ${days} days? This cannot be undone!`;
    if (confirm(confirmMessage)) {
        resetSalesByDays(days);
    }
}

function resetSalesByDays(days) {
    const currentDate = new Date();
    const cutoffDate = new Date(currentDate);
    cutoffDate.setDate(cutoffDate.getDate() - days);
    
    // Get all invoices
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices')) || [];
    const returns = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'returns')) || [];
    
    // Filter out invoices older than cutoff date
    const remainingInvoices = invoices.filter(invoice => {
        const invoiceDate = new Date(invoice.date);
        return invoiceDate < cutoffDate;
    });
    
    // Filter out returns older than cutoff date
    const remainingReturns = returns.filter(returnItem => {
        const returnDate = new Date(returnItem.date);
        return returnDate < cutoffDate;
    });
    
    // Return items to stock for removed invoices
    const stock = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock')) || [];
    
    invoices.forEach(invoice => {
        const invoiceDate = new Date(invoice.date);
        if (invoiceDate >= cutoffDate) {
            invoice.items.forEach(item => {
                const stockItem = stock.find(s => s.name === item.name);
                if (stockItem) {
                    stockItem.quantity += item.quantity;
                    stockItem.lastUpdated = new Date().toLocaleDateString();
                }
            });
        }
    });
    
    // Adjust stock for removed returns
    returns.forEach(returnItem => {
        const returnDate = new Date(returnItem.date);
        if (returnDate >= cutoffDate) {
            returnItem.items.forEach(item => {
                const stockItem = stock.find(s => s.name === item.name);
                if (stockItem) {
                    stockItem.quantity -= item.quantity;
                    stockItem.lastUpdated = new Date().toLocaleDateString();
                }
            });
        }
    });
    
    // Save updated data
    localStorage.setItem(STORAGE_PREFIX + 'invoices', JSON.stringify(remainingInvoices));
    localStorage.setItem(STORAGE_PREFIX + 'returns', JSON.stringify(remainingReturns));
    localStorage.setItem(STORAGE_PREFIX + 'stock', JSON.stringify(stock));

    // Update displays
    updateDashboard();
    if (document.getElementById('stock').classList.contains('active')) {
        displayStockItems(stock);
    }
    if (document.getElementById('invoices').classList.contains('active')) {
        showInvoices('all');
    }
    if (document.getElementById('returnsSection') && !document.getElementById('returnsSection').classList.contains('hidden')) {
        displayReturns();
    }
    
    alert(`Sales data from the last ${days} days has been reset successfully!`);
}

function resetAllWithConfirmation() {
    const confirmMessage = 'Are you sure you want to reset ALL data? This will remove all invoices, returns, and reset stock to zero. This cannot be undone!';
    if (confirm(confirmMessage)) {
        localStorage.clear();
        location.reload();
    }
}

function updateDashboard() {
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices')) || [];
    const today = new Date();
    
    // Filter today's invoices
    const todayInvoices = invoices.filter(invoice => invoice.date === today.toLocaleDateString('en-IN', {
        day: '2-digit',
        month: '2-digit',
        year: 'numeric'
    }));
    
    // Calculate totals
    const dailySales = todayInvoices.reduce((sum, inv) => sum + inv.total, 0);
    const totalSales = invoices.reduce((sum, inv) => sum + inv.total, 0);
    
    // Calculate pending and paid payments
    const pendingPayments = invoices
        .filter(inv => inv.status === 'Pending')
        .reduce((sum, inv) => sum + inv.total, 0);
    const paidPayments = invoices
        .filter(inv => inv.status === 'Completed')
        .reduce((sum, inv) => sum + inv.total, 0);
        
    // Calculate total advance amount from all customers
    const customers = getCustomers();
    const totalAdvances = customers.reduce((sum, customer) => {
        const advances = customer.advances || [];
        const customerTotal = advances.reduce((custSum, adv) => custSum + parseFloat(adv.amount || 0), 0);
        return sum + customerTotal;
    }, 0);

    // Check for low stock items
    const stockItems = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock')) || [];
    const lowStockItems = stockItems.filter(item => item.stock < 10);
    const lowStockList = document.getElementById('lowStockItems');
    lowStockList.innerHTML = '';

    if (lowStockItems.length > 0) {
        lowStockItems.forEach(item => {
            const itemDiv = document.createElement('div');
            itemDiv.className = 'low-stock-item';
            const displayName = item.name;
            itemDiv.innerHTML = `<span class="item-name">${displayName}</span> <span class="stock-count">(${item.stock} ${item.unit})</span>`;
            lowStockList.appendChild(itemDiv);
        });
    } else {
        lowStockList.innerHTML = '<div class="no-low-stock">No low stock items</div>';
    }

    // Update dashboard display
    document.getElementById('dailySales').textContent = `₹${dailySales.toLocaleString('en-IN')}`;
    document.getElementById('dailyInvoices').textContent = todayInvoices.length;
    document.getElementById('totalSales').textContent = `₹${totalSales.toLocaleString('en-IN')}`;
    document.getElementById('totalInvoices').textContent = invoices.length;
    document.getElementById('pendingPayments').textContent = `₹${pendingPayments.toLocaleString('en-IN')}`;
    document.getElementById('paidPayments').textContent = `₹${paidPayments.toLocaleString('en-IN')}`;
    document.getElementById('totalAdvances').textContent = `₹${totalAdvances.toLocaleString('en-IN')}`;
}

function updateDashboardByDate(date) {
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices')) || [];
    
    if (!date) {
        updateDashboard();
        return;
    }

    const selectedDate = new Date(date).toLocaleDateString('en-IN', {
        day: '2-digit',
        month: '2-digit',
        year: 'numeric'
    });

    // Filter invoices for selected date
    const dayInvoices = invoices.filter(invoice => invoice.date === selectedDate);
    
    // Calculate metrics
    const dailyUnprocessedSales = dayInvoices.reduce((sum, inv) => sum + inv.total, 0);
    const totalSales = invoices.reduce((sum, inv) => sum + inv.total, 0);
    const pendingPayments = invoices
        .filter(inv => inv.status === 'Pending')
        .reduce((sum, inv) => sum + inv.total, 0);
    const paidPayments = invoices
        .filter(inv => inv.status === 'Completed')
        .reduce((sum, inv) => sum + inv.total, 0);

    // Update dashboard
    document.getElementById('dailySales').textContent = `₹${dailyUnprocessedSales.toLocaleString('en-IN')}`;
    document.getElementById('dailyInvoices').textContent = dayInvoices.length;
    document.getElementById('totalSales').textContent = `₹${totalSales.toLocaleString('en-IN')}`;
    document.getElementById('totalInvoices').textContent = invoices.length;
    document.getElementById('pendingPayments').textContent = `₹${pendingPayments.toLocaleString('en-IN')}`;
    document.getElementById('paidPayments').textContent = `₹${paidPayments.toLocaleString('en-IN')}`;
}

function viewTodaySales() {
    const today = new Date().toISOString().split('T')[0];
    document.getElementById('dashboardDate').value = today;
    updateDashboardByDate(today);
}

function resetDailySales() {
    const today = new Date().toLocaleDateString('en-IN', {
        day: '2-digit',
        month: '2-digit',
        year: 'numeric'
    });
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices')) || [];
    const processedSales = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'processedSales')) || [];
    
    // Find today's unprocessed invoices
    const todayInvoices = invoices.filter(invoice => invoice.date === today);
    const processedIds = processedSales.map(sale => sale.invoiceId);
    const unprocessedInvoices = todayInvoices.filter(invoice => !processedIds.includes(invoice.id));
    
    // Mark all unprocessed invoices as processed
    const newProcessedSales = unprocessedInvoices.map(invoice => ({
        invoiceId: invoice.id,
        date: today,
        amount: invoice.total,
        processedAt: new Date().toISOString()
    }));
    
    // Update localStorage
    localStorage.setItem(STORAGE_PREFIX + 'processedSales', JSON.stringify([...processedSales, ...newProcessedSales]));
    
    // Update dashboard
    viewTodaySales();
}

// Search and Filter Functions
function searchInvoices() {
    const searchTerm = document.getElementById('customerSearch').value.toLowerCase();
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices'));
    const filteredInvoices = invoices.filter(invoice => 
        invoice.customerName.toLowerCase().includes(searchTerm)
    );
    displayInvoices(filteredInvoices);
}

function filterByDate(date) {
    if (!date) {
        showInvoices('all');
        return;
    }
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices'));
    const filteredInvoices = invoices.filter(invoice => 
        invoice.date === new Date(date).toLocaleDateString('en-IN', {
            day: '2-digit',
            month: '2-digit',
            year: 'numeric'
        })
    );
    displayInvoices(filteredInvoices);
}

function filterStockByDate(date) {
    if (!date) return;
    const stockItems = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock'));
    const targetDate = new Date(date).toLocaleDateString('en-IN', {
        day: '2-digit',
        month: '2-digit',
        year: 'numeric'
    });
    const filteredItems = stockItems.filter(item => item.lastUpdated === targetDate);
    displayStockItems(filteredItems);
}

// Import Stock from Excel
function importStockFromExcel(event) {
    console.log('Import started...');
    const file = event.target.files[0];
    if (!file) {
        console.error('No file selected');
        return;
    }
    console.log('File selected:', file.name);

    const reader = new FileReader();
    reader.onload = function(e) {
        console.log('File read successfully');
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            
            // Get the first worksheet
            const firstSheetName = workbook.SheetNames[0];
            console.log('Processing sheet:', firstSheetName);
            const worksheet = workbook.Sheets[firstSheetName];
            
            // Convert to JSON
            const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
            console.log('Raw Excel data:', jsonData);
            
            if (jsonData.length < 2) {
                const errorMsg = 'Excel file is empty or has no data';
                console.error(errorMsg);
                alert(errorMsg);
                return;
            }

            // Get headers (first row)
            const headers = jsonData[0].map(h => h ? h.toString().trim() : '');
            console.log('Headers found:', headers);
            
            // Find required column indices based on the exact Excel format (case-insensitive)
            const itemIndex = headers.findIndex(h => h.toLowerCase() === 'item');
            const brandIndex = headers.findIndex(h => h.toLowerCase() === 'brand');
            const hsnCodeIndex = headers.findIndex(h => h.toString().toLowerCase() === 'hsn code');
            const priceGstIndex = headers.findIndex(h => h.toString().toLowerCase() === 'price gst');
            const priceIndex = headers.findIndex(h => h.toString().toLowerCase() === 'price');
            const unitIndex = headers.findIndex(h => h.toString().toLowerCase() === 'unit');
            const stockIndex = headers.findIndex(h => h.toString().toLowerCase() === 'stock');
            
            console.log('Column indices:', {itemIndex, brandIndex, hsnCodeIndex, priceGstIndex, priceIndex, unitIndex, stockIndex});
            
            // Check for required columns
            const missingColumns = [];
            if (itemIndex === -1) missingColumns.push('Item');
            if (priceGstIndex === -1) missingColumns.push('price gst');
            if (stockIndex === -1) missingColumns.push('Stock');
            
            if (missingColumns.length > 0) {
                const errorMsg = `Required columns not found: ${missingColumns.join(', ')}. Please ensure your Excel file has all required columns.`;
                console.error(errorMsg);
                alert(errorMsg);
                return;
            }
            
            // Process each row (skip header)
            const stockItems = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock') || '[]');
            const currentDate = new Date().toLocaleDateString('en-IN', {
                day: '2-digit',
                month: '2-digit',
                year: 'numeric'
            });
            
            console.log(`Processing ${jsonData.length - 1} rows...`);
            
            let updatedCount = 0;
            let addedCount = 0;
            let skippedCount = 0;
            
            // Debug: Log existing stock items
            console.log('Existing stock items:', stockItems);
            
            for (let i = 1; i < jsonData.length; i++) {
                const row = jsonData[i];
                
                // Skip empty rows or rows without item name
                if (!row || !row[itemIndex]) {
                    skippedCount++;
                    continue;
                }
                
                try {
                    // Get values from the row, handling potential undefined values
                    const name = String(row[itemIndex] || '').trim();
                    const brand = row[brandIndex] !== undefined ? String(row[brandIndex]).trim() : '';
                    const hsnCode = row[hsnCodeIndex] !== undefined ? String(row[hsnCodeIndex]).trim() : '';
                    const priceGst = parseFloat(String(row[priceGstIndex] || '0').replace(/[^0-9.-]+/g, ''));
                    const price = parseFloat(String(row[priceIndex] || '0').replace(/[^0-9.-]+/g, ''));
                    const unit = row[unitIndex] !== undefined ? String(row[unitIndex]).trim() : 'pcs';
                    const stock = parseInt(String(row[stockIndex] || '0').replace(/\D/g, '')) || 0;
                    
                    // Skip rows with invalid data
                    if (!name) {
                        console.warn(`Skipping row ${i+1} - Missing item name`);
                        skippedCount++;
                        continue;
                    }
                    
                    if (isNaN(priceGst) || priceGst < 0) {
                        console.warn(`Skipping row ${i+1} - Invalid price:`, priceGst);
                        skippedCount++;
                        continue;
                    }
                    
                    if (isNaN(stock) || stock < 0) {
                        console.warn(`Skipping row ${i+1} - Invalid stock:`, stock);
                        skippedCount++;
                        continue;
                    }
                    
                    // Find existing item (match by name and brand if available)
                    const existingItemIndex = stockItems.findIndex(item => 
                        item.name && item.name.toString().toLowerCase() === name.toLowerCase() && 
                        (brand ? (item.brand || '').toString().toLowerCase() === brand.toLowerCase() : true)
                    );
                    
                    console.log(`Row ${i+1}:`, {name, brand, hsnCode, priceGst, price, unit, stock, existingItemIndex});
                    
                    if (existingItemIndex !== -1) {
                        // Update existing item
                        const item = stockItems[existingItemIndex];
                        item.price = priceGst; // Update with price gst value
                        item.stock += stock; // Add to existing stock instead of replacing
                        item.lastUpdated = currentDate;
                        if (unit) item.unit = unit;
                        if (brand) item.brand = brand;
                        if (hsnCode) item.hsnCode = hsnCode;
                        updatedCount++;
                    } else {
                        // Add new item
                        stockItems.push({
                            name,
                            brand: brand || '',
                            hsnCode: hsnCode || '',
                            price: priceGst, // Using price gst as the price
                            unit: unit || 'pcs',
                            stock,
                            date: currentDate,
                            lastUpdated: currentDate
                        });
                        addedCount++;
                    }
                } catch (error) {
                    console.error(`Error processing row ${i+1}:`, error);
                    skippedCount++;
                }
            }
            
            // Log skipped rows if any
            if (skippedCount > 0) {
                console.log(`Skipped ${skippedCount} rows due to invalid or missing data`);
            }
            
            // Save back to local storage
            console.log('Saving updated stock items:', stockItems);
            localStorage.setItem(STORAGE_PREFIX + 'stock', JSON.stringify(stockItems));
            
            // Update the UI
            console.log('Updating stock table...');
            updateStockTable();
            
            // Show summary
            let message = [];
            if (updatedCount > 0) message.push(`✅ Updated stock levels for ${updatedCount} items`);
            if (addedCount > 0) message.push(`✅ Added ${addedCount} new items to stock`);
            if (skippedCount > 0) message.push(`⚠️ Skipped ${skippedCount} rows (invalid/missing data)`);
            
            if (message.length === 0) {
                message = ['ℹ️ No valid items were imported.'];
            }
            
            const totalStock = stockItems.reduce((sum, item) => sum + (parseInt(item.stock) || 0), 0);
            const summary = `${message.join('\n')}\n\nTotal unique items: ${stockItems.length}\nTotal stock quantity: ${totalStock}`;
            console.log('Import summary:', summary);
            alert(`📊 Import Summary:\n\n${summary}`);
            
        } catch (error) {
            console.error('Error importing Excel file:', error);
            alert('Error importing Excel file. Please check the file format and try again.');
        }
        
        // Reset file input
        event.target.value = '';
    };
    
    reader.onerror = function() {
        alert('Error reading the file');
        event.target.value = '';
    };
    
    reader.readAsArrayBuffer(file);
}

// Stock Search
function displayStockItems(items) {
    const tbody = document.getElementById('stockItems');
    tbody.innerHTML = '';

    if (items.length === 0) {
        const row = document.createElement('tr');
        row.innerHTML = '<td colspan="8" style="text-align: center;">No matching items found.</td>';
        tbody.appendChild(row);
        return;
    }

    const stockItems = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock') || '[]');
    
    items.forEach(item => {
        const row = document.createElement('tr');
        // Find the original index of the item in the stock array
        const originalIndex = stockItems.findIndex(i => i.name === item.name && i.brand === item.brand);
        
        row.innerHTML = `
            <td>${item.name || '-'}</td>
            <td>${item.brand || '-'}</td>
            <td>${item.hsnCode || '-'}</td>
            <td>₹${item.price ? Number(item.price).toFixed(2) : '0.00'}</td>
            <td>${item.unit || 'pcs'}</td>
            <td class="${item.stock <= 10 ? 'low-stock' : ''}">${item.stock || 0}</td>
            <td>${item.lastUpdated || item.date || '-'}</td>
            <td class="action-buttons">
                <button class="edit-btn" onclick="editStock(${originalIndex}, event)">
                    <i class="fas fa-edit"></i>
                </button>
                <button class="delete-btn" onclick="deleteStock(${originalIndex}, event)">
                    <i class="fas fa-trash"></i>
                </button>
            </td>
        `;
        tbody.appendChild(row);
    });
}

function searchStock() {
    const searchTerm = document.getElementById('stockSearch').value.toLowerCase();
    const stockItems = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock')) || [];
    
    if (!searchTerm.trim()) {
        displayStockItems(stockItems);
        return;
    }
    
    const filteredItems = stockItems.filter(item => 
        item.name.toLowerCase().includes(searchTerm) ||
        (item.brand && item.brand.toLowerCase().includes(searchTerm))
    );
    
    displayStockItems(filteredItems);
}

// Process Return functionality
function processReturn() {
    if (!currentReturnInvoice) {
        alert('No invoice selected for return');
        return;
    }
    
    const returnReason = document.getElementById('returnReason').value.trim();
    if (!returnReason) {
        alert('Please provide a reason for return');
        return;
    }
    
    // Get return quantities
    const returnItems = [];
    let totalReturnAmount = 0;
    const itemInputs = document.querySelectorAll('#returnItemsList input[type="number"]');
    let hasReturns = false;
    
    itemInputs.forEach(input => {
        const quantity = parseInt(input.value) || 0;
        if (quantity > 0) {
            hasReturns = true;
            const originalQuantity = parseInt(input.dataset.originalQuantity) || 0;
            if (quantity > originalQuantity) {
                alert(`Cannot return more than original quantity (${originalQuantity}) for ${input.dataset.itemName}`);
                return;
            }
            
            const itemPrice = parseFloat(input.dataset.itemPrice);
            returnItems.push({
                name: input.dataset.itemName,
                quantity: quantity,
                price: itemPrice
            });
            totalReturnAmount += quantity * itemPrice;
        }
    });
    
    if (!hasReturns) {
        alert('Please select items to return');
        return;
    }
    
    // Update stock - SUBTRACT from stock when items are returned
    const stock = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock'));
    returnItems.forEach(returnItem => {
        const stockItem = stock.find(item => item.name === returnItem.name);
        if (stockItem) {
            stockItem.stock -= returnItem.quantity; // Subtract from stock
            if (stockItem.stock < 0) {
                stockItem.stock = 0; // Prevent negative stock
            }
        }
    });
    localStorage.setItem(STORAGE_PREFIX + 'stock', JSON.stringify(stock));
    
    // Update invoice
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices'));
    const invoiceIndex = invoices.findIndex(inv => inv.id === currentReturnInvoice.id);
    if (invoiceIndex !== -1) {
        returnItems.forEach(returnItem => {
            const invoiceItem = invoices[invoiceIndex].items.find(item => item.name === returnItem.name);
            if (invoiceItem) {
                invoiceItem.quantity -= returnItem.quantity;
            }
        });
        invoices[invoiceIndex].total -= totalReturnAmount;
        localStorage.setItem(STORAGE_PREFIX + 'invoices', JSON.stringify(invoices));
    }
    
    // Record return
    const returns = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'returns'));
    returns.push({
        id: Date.now().toString(),
        invoiceId: currentReturnInvoice.id,
        customerName: currentReturnInvoice.customerName,
        customerPhone: currentReturnInvoice.customerPhone,
        customerAddress: currentReturnInvoice.customerAddress,
        customerEmail: currentReturnInvoice.customerEmail,
        reason: returnReason,
        date: new Date().toLocaleDateString(),
        total: totalReturnAmount
    });

    // Save updates
    localStorage.setItem(STORAGE_PREFIX + 'returns', JSON.stringify(returns));

    // Update UI
    alert(`Return processed successfully for Invoice #${currentReturnInvoice.invoiceId}`);
    showInvoices();
    updateStockTable();
    
    // Reset return form
    document.getElementById('returnReason').value = '';
    itemInputs.forEach(input => input.value = '0');
    currentReturnInvoice = null;
}

function processDirectReturn() {
    const customerName = document.getElementById('directReturnCustomerName').value;
    const customerPhone = document.getElementById('directReturnPhone').value;

    if (!customerName || !customerPhone) {
        alert('Please fill in all required fields');
        return;
    }
    
    const returnItems = [];
    const itemElements = document.querySelectorAll('#directReturnItemsList .return-item-row');
    let totalReturnAmount = 0;

    // Get current stock
    const stock = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock') || '[]');

    // Validate quantities
    let isValid = true;
    itemElements.forEach(item => {
        const select = item.querySelector('select');
        const quantity = parseInt(item.querySelector('input[type="number"]').value) || 0;
        if (select.selectedIndex > 0) {
            const selectedOption = select.options[select.selectedIndex];
            const itemName = selectedOption.value;
            const stockItem = stock.find(s => s.name === itemName);
            
            if (stockItem && quantity > stockItem.stock) {
                alert(`Cannot return more than available stock for ${itemName} (Available: ${stockItem.stock})`);
                isValid = false;
            }
        }
    });

    if (!isValid) return;

    itemElements.forEach(item => {
        const select = item.querySelector('select');
        const quantity = parseInt(item.querySelector('input[type="number"]').value) || 0;
        if (select.selectedIndex > 0) {
            const selectedOption = select.options[select.selectedIndex];
            const itemName = selectedOption.value;
            const price = parseFloat(selectedOption.getAttribute('data-price'));

            if (quantity > 0) {
                returnItems.push({
                    name: itemName,
                    quantity: quantity,
                    price: price
                });
                totalReturnAmount += quantity * price;

                // Update stock - SUBTRACT from stock when items are returned
                const stockItem = stock.find(s => s.name === itemName);
                if (stockItem) {
                    stockItem.stock -= quantity; // Subtract from stock
                    if (stockItem.stock < 0) {
                        stockItem.stock = 0; // Prevent negative stock
                    }
                }
            }
        }
    });

    if (returnItems.length === 0) {
        alert('Please add at least one item to return');
        return;
    }

    // Save updated stock
    localStorage.setItem(STORAGE_PREFIX + 'stock', JSON.stringify(stock));

    // Save return record
    const returns = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'returns') || '[]');
    const returnRecord = {
        id: Date.now(),
        date: new Date().toLocaleDateString('en-IN', {
            day: '2-digit',
            month: '2-digit',
            year: 'numeric'
        }),
        customerName,
        customerPhone,
        items: returnItems,
        total: totalReturnAmount,
        type: 'direct'
    };
    returns.push(returnRecord);
    localStorage.setItem(STORAGE_PREFIX + 'returns', JSON.stringify(returns));

    // Update UI
    updateStockTable();
    alert('Return processed successfully');
    
    // Clear only items list and total, keep customer info for potential additional returns
    const itemsList = document.getElementById('directReturnItemsList');
    itemsList.innerHTML = '';
    document.getElementById('directReturnTotal').textContent = '₹0';
    
    // Add a new empty item row with updated stock information
    addDirectReturnItem();
}

// Added proper cancel functionality for returns
function closeModal(modalId) {
    const modal = document.getElementById(modalId);
    if (modal) {
        // Reset all form fields
        const form = modal.querySelector('form');
        if (form) form.reset();
        
        // Reset return-specific fields
        if (modalId === 'returnModal') {
            document.getElementById('returnReason').value = '';
            const itemsList = document.getElementById('returnItemsList');
            if (itemsList) {
                const inputs = itemsList.querySelectorAll('input[type="number"]');
                inputs.forEach(input => input.value = '0');
            }
            currentReturnInvoice = null;
        }
        
        // Reset direct return fields
        if (modalId === 'directReturnModal') {
            document.getElementById('directReturnCustomerName').value = '';
            document.getElementById('directReturnPhone').value = '';
            document.getElementById('directReturnReason').value = '';
            const itemsList = document.getElementById('directReturnItemsList');
            if (itemsList) {
                itemsList.innerHTML = '';
            }
            document.getElementById('directReturnTotal').textContent = '₹0';
        }
        
        // Hide the modal
        modal.classList.add('hidden');
    }
}

function cancelReturn() {
    // Reset return form
    const returnReason = document.getElementById('returnReason');
    if (returnReason) returnReason.value = '';
    
    const itemsList = document.getElementById('returnItemsList');
    if (itemsList) {
        const inputs = itemsList.querySelectorAll('input[type="number"]');
        inputs.forEach(input => input.value = '0');
    }
    
    // Reset current return invoice
    currentReturnInvoice = null;
    
    // Close the modal
    closeModal('returnModal');
}

function cancelDirectReturn() {
    // Reset direct return form
    document.getElementById('directReturnCustomerName').value = '';
    document.getElementById('directReturnPhone').value = '';
    document.getElementById('directReturnReason').value = '';
    
    const itemsList = document.getElementById('directReturnItemsList');
    if (itemsList) {
        itemsList.innerHTML = '';
    }
    
    document.getElementById('directReturnTotal').textContent = '₹0';
    
    // Close the modal
    closeModal('directReturnModal');
}

function backupData() {
    const data = {
        stock: JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock')) || [],
        invoices: JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices')) || [],
        processedSales: JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'processedSales')) || [],
        returns: JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'returns')) || [],
        invoiceCounter: localStorage.getItem(STORAGE_PREFIX + 'invoiceCounter') || '1'
    };

    const backupStr = JSON.stringify(data);
    const blob = new Blob([backupStr], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    const date = new Date().toLocaleDateString('en-IN', {
        day: '2-digit',
        month: '2-digit',
        year: 'numeric'
    });
    link.href = url;
    link.download = `bhavya-paints-backup-${date}.json`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
}

function restoreData(file) {
    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            const data = JSON.parse(e.target.result);
            
            // Validate backup data structure
            if (!data.stock || !data.invoices || !data.processedSales || !data.returns || !data.invoiceCounter) {
                throw new Error('Invalid backup file format');
            }

            // Restore all data
            localStorage.setItem(STORAGE_PREFIX + 'stock', JSON.stringify(data.stock));
            localStorage.setItem(STORAGE_PREFIX + 'invoices', JSON.stringify(data.invoices));
            localStorage.setItem(STORAGE_PREFIX + 'processedSales', JSON.stringify(data.processedSales));
            localStorage.setItem(STORAGE_PREFIX + 'returns', JSON.stringify(data.returns));
            localStorage.setItem(STORAGE_PREFIX + 'invoiceCounter', data.invoiceCounter);

            alert('Data restored successfully!');
            location.reload(); // Refresh page to show restored data
        } catch (error) {
            alert('Error restoring data: ' + error.message);
        }
    };
    reader.readAsText(file);
}

// Generate a unique invoice ID or use manual input
function generateInvoiceId() {
    // Check for manual invoice number
    const manualInput = document.getElementById('manualInvoiceNumber');
    if (manualInput && manualInput.value.trim() !== '') {
        const manualNumber = manualInput.value.trim();
        // Extract the numeric part from the manual number
        const numberMatch = manualNumber.match(/\d+/);
        if (numberMatch) {
            const numberPart = parseInt(numberMatch[0]);
            // Update the counter to be one more than the manual number
            localStorage.setItem(STORAGE_PREFIX + 'invoiceCounter', (numberPart + 1).toString());
        }
        manualInput.value = ''; // Clear the input for next time
        return manualNumber; // Return the manual number as is
    }
    
    // Auto-generate sequential invoice number
    let counter = parseInt(localStorage.getItem(STORAGE_PREFIX + 'invoiceCounter') || '1');
    const nextNumber = counter.toString();
    
    // Increment and save for next time
    localStorage.setItem(STORAGE_PREFIX + 'invoiceCounter', (counter + 1).toString());
    
    return nextNumber; // Return just the number without 'INV-' prefix
}

// Function to edit an existing invoice
function renameInvoice(invoiceId, event = null) {
    // Close any open dropdown menus
    if (event) {
        event.stopPropagation();
        const dropdown = event.target.closest('.dropdown-menu');
        if (dropdown) dropdown.classList.remove('show');
    }
    
    // Convert invoiceId to number if it's a string
    const id = typeof invoiceId === 'string' ? parseInt(invoiceId, 10) : invoiceId;
    
    // Get all invoices
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices') || '[]');
    const invoiceIndex = invoices.findIndex(inv => inv.invoiceId === id || inv.id === id);
    
    if (invoiceIndex === -1) {
        alert('Invoice not found. It may have been deleted.');
        showInvoices(); // Refresh the invoice list
        return;
    }
    
    const currentInvoice = invoices[invoiceIndex];
    const currentNumber = currentInvoice.invoiceId || currentInvoice.id || '';
    
    const newNumber = prompt('Enter new invoice number:', currentNumber);
    
    if (newNumber === null || newNumber.trim() === '') {
        return; // User cancelled or entered empty
    }
    
    // Check if the new number already exists (excluding current invoice)
    const numberExists = invoices.some(inv => {
        const existingNumber = inv.invoiceId || inv.id;
        return existingNumber.toString() === newNumber.trim() && 
               existingNumber !== currentNumber;
    });
    
    if (numberExists) {
        alert('An invoice with this number already exists!');
        return;
    }
    
    // Update the invoice number
    invoices[invoiceIndex].invoiceNumber = newNumber.trim();
    localStorage.setItem(STORAGE_PREFIX + 'invoices', JSON.stringify(invoices));
    
    // Update the invoice counter if the new number is numeric and higher than current counter
    const numberMatch = newNumber.match(/\d+/);
    if (numberMatch) {
        const numberPart = parseInt(numberMatch[0]);
        const currentCounter = parseInt(localStorage.getItem(STORAGE_PREFIX + 'invoiceCounter') || '1');
        
        if (numberPart >= currentCounter) {
            localStorage.setItem(STORAGE_PREFIX + 'invoiceCounter', (numberPart + 1).toString());
        }
    }
    
    // Refresh the invoices list
    showInvoices();
    alert('Invoice number updated successfully!');
}

// Customer Management Functions
function getCustomers() {
    return JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'customers') || '[]');
}

function calculatePendingAmount(customerPhone) {
    if (!customerPhone) return { amount: '0.00', advance: '0.00', invoices: [] };
    
    try {
        const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices') || '[]');
        let totalPending = 0;
        let totalAdvance = 0;
        const pendingInvoices = [];
        
        if (!Array.isArray(invoices)) {
            console.error('Invalid invoices data format');
            return { amount: '0.00', advance: '0.00', invoices: [] };
        }
        
        invoices.forEach(invoice => {
            try {
                if (!invoice || invoice.customerPhone !== customerPhone) return;
                
                const isPending = invoice.status && 
                                (invoice.status.toString().toLowerCase() === 'pending');
                
                const invoiceAdvance = parseFloat(invoice.advance) || 0;
                
                // Always add to totalAdvance, regardless of invoice status
                totalAdvance += invoiceAdvance;
                
                if (isPending) {
                    const invoiceTotal = parseFloat(invoice.total) || 0;
                    const invoiceBalance = invoice.balance !== undefined ? 
                                         (parseFloat(invoice.balance) || 0) : 
                                         Math.max(0, (invoiceTotal - invoiceAdvance));
                    
                    totalPending += invoiceBalance;
                    
                    pendingInvoices.push({
                        id: invoice.invoiceId || 'N/A',
                        date: invoice.date || 'N/A',
                        amount: invoiceBalance.toFixed(2),
                        advance: invoiceAdvance.toFixed(2)
                    });
                }
            } catch (error) {
                console.error('Error processing invoice:', error);
                // Skip this invoice if there's an error
            }
        });
        
        return {
            amount: totalPending.toFixed(2),
            advance: totalAdvance.toFixed(2),
            invoices: pendingInvoices
        };
    } catch (error) {
        console.error('Error calculating pending amount:', error);
        return { amount: '0.00', advance: '0.00', invoices: [] };
    }
}

function saveCustomers(customers) {
    localStorage.setItem(STORAGE_PREFIX + 'customers', JSON.stringify(customers));
}

function displayCustomers() {
    const customers = getCustomers();
    const tbody = document.getElementById('customersTableBody');
    tbody.innerHTML = '';

    if (customers.length === 0) {
        const row = document.createElement('tr');
        row.innerHTML = `<td colspan="6" class="text-center">No customers found. Add your first customer to get started.</td>`;
        tbody.appendChild(row);
        return;
    }

    customers.forEach((customer, index) => {
        const pendingInfo = calculatePendingAmount(customer.phone);
        const hasPendingAmount = parseFloat(pendingInfo.amount) > 0;
        const row = document.createElement('tr');
        
        // Create pending invoices list
        let pendingInvoicesHtml = '';
        if (hasPendingAmount && pendingInfo.invoices.length > 0) {
            pendingInvoicesHtml = `<div class="pending-invoices">`;
            pendingInfo.invoices.forEach(inv => {
                pendingInvoicesHtml += `
                    <div class="pending-invoice">
                        <span>#${inv.id}</span>
                        <span>${inv.date}</span>
                        <span>₹${inv.amount}</span>
                    </div>`;
            });
            pendingInvoicesHtml += `</div>`;
        }
        
        row.innerHTML = `
            <td>${customer.name || 'N/A'}</td>
            <td>${customer.phone || '-'}</td>
            <td>${customer.address ? customer.address.substring(0, 30) + (customer.address.length > 30 ? '...' : '') : '-'}</td>
            <td class="${hasPendingAmount ? 'pending-amount' : 'no-pending'}">
                ₹${pendingInfo.amount} ${hasPendingAmount ? '(Pending)' : '(Clear)'}
                ${pendingInvoicesHtml}
            </td>
            <td class="${parseFloat(pendingInfo.advance) > 0 ? 'advance-amount' : ''}">
                ₹${parseFloat(pendingInfo.advance) > 0 ? pendingInfo.advance : '0.00'} ${parseFloat(pendingInfo.advance) > 0 ? '(Advance)' : ''}
            </td>
            <td class="actions">
                <button onclick="showAddAdvanceForCustomer('${customer.phone}')" class="btn-icon success" title="Add Advance">
                    <i class="fas fa-plus-circle"></i>
                </button>
                ${hasPendingAmount ? `
                    <button onclick="combinePendingInvoices('${customer.phone}')" class="btn-icon info" title="Combine Pending">
                        <i class="fas fa-compress-arrows-alt"></i>
                    </button>
                    <button onclick="markInvoicesAsCompleted('${customer.phone}')" class="btn-icon success" title="Mark as Paid">
                        <i class="fas fa-check-circle"></i>
                    </button>
                ` : ''}
                ${customer.advances?.length > 0 ? `
                    <button onclick="clearCustomerAdvance('${customer.phone}')" class="btn-icon warning" title="Clear Advance & Delete Invoices">
                        <i class="fas fa-eraser"></i>
                    </button>
                ` : ''}
                <button onclick="editCustomer(${index})" class="btn-icon" title="Edit">
                    <i class="fas fa-edit"></i>
                </button>
                <button onclick="deleteCustomer(${index})" class="btn-icon danger" title="Delete">
                    <i class="fas fa-trash"></i>
                </button>
            </td>
        `;
        tbody.appendChild(row);
    });
}

function showAddCustomerModal() {
    document.getElementById('customerId').value = '';
    document.getElementById('customerModalTitle').textContent = 'Add New Customer';
    document.getElementById('customerForm').reset();
    document.getElementById('customerModal').classList.remove('hidden');
}

function closeCustomerModal() {
    document.getElementById('customerModal').classList.add('hidden');
}

// Show Add Advance Modal
function showAddAdvanceModal() {
    const modal = document.getElementById('advanceModal');
    const customerSelect = document.getElementById('advanceCustomerSelect');
    const today = new Date().toISOString().split('T')[0];
    
    // Set default date to today
    document.getElementById('advanceDate').value = today;
    
    // Clear previous options and add default
    customerSelect.innerHTML = '<option value="">-- Select Customer --</option>';
    
    // Add customers to select
    const customers = getCustomers();
    if (customers.length === 0) {
        alert('No customers found. Please add a customer first.');
        return;
    }
    
    customers.forEach(customer => {
        const option = document.createElement('option');
        option.value = customer.phone;
        option.textContent = `${customer.name} (${customer.phone})`;
        customerSelect.appendChild(option);
    });
    
    // Show the modal
    modal.classList.remove('hidden');
}

// Close Advance Modal
function closeAdvanceModal() {
    document.getElementById('advanceModal').classList.add('hidden');
    document.getElementById('advanceForm').reset();
}

// Save Advance Amount
function saveAdvance(event) {
    event.preventDefault();
    
    // Get form elements
    const form = event.target;
    const customerPhone = form.querySelector('#advanceCustomerSelect').value;
    const amount = parseFloat(form.querySelector('#advanceAmount').value);
    const date = form.querySelector('#advanceDate').value;
    const note = form.querySelector('#advanceNote').value;
    
    // Validate form
    if (!form.checkValidity()) {
        event.stopPropagation();
        form.classList.add('was-validated');
        return;
    }
    
    if (!customerPhone || isNaN(amount) || amount <= 0) {
        alert('Please fill in all required fields with valid values.');
        return;
    }
    
    // Get customers
    const customers = getCustomers();
    const customerIndex = customers.findIndex(c => c.phone === customerPhone);
    
    if (customerIndex === -1) {
        alert('Customer not found!');
        return;
    }
    
    // Initialize advance array if it doesn't exist
    if (!customers[customerIndex].advances) {
        customers[customerIndex].advances = [];
    }
    
    // Add new advance
    const advance = {
        id: Date.now().toString(),
        amount: amount,
        date: date,
        note: note || '',
        timestamp: new Date().toISOString(),
        type: 'advance_payment' // Add type to identify advance payments
    };
    
    customers[customerIndex].advances.push(advance);
    
    // Also create a special invoice for the advance
    const invoice = {
        invoiceId: 'ADV-' + Date.now(),
        customerName: customers[customerIndex].name,
        customerPhone: customerPhone,
        date: date,
        items: [{
            name: 'Advance Payment',
            quantity: 1,
            price: amount,
            total: amount
        }],
        subtotal: amount,
        discount: 0,
        tax: 0,
        total: amount,
        paid: amount,
        balance: 0,
        advance: amount,
        status: 'Paid',
        type: 'advance',
        timestamp: new Date().toISOString()
    };
    
    // Save the invoice
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices') || '[]');
    invoices.push(invoice);
    localStorage.setItem(STORAGE_PREFIX + 'invoices', JSON.stringify(invoices));
    
    // Save the customer data
    saveCustomers(customers);
    
    // Close modal and refresh display
    closeAdvanceModal();
    displayCustomers();
    
    // Show success message
    alert(`Successfully added ₹${amount.toFixed(2)} advance for ${customers[customerIndex].name}`);
}

// Show all advance payments
function showAdvancePayments() {
    // Hide other sections and show invoices
    document.getElementById('regularCustomersSection').classList.add('hidden');
    document.querySelector('.invoice-list').classList.remove('hidden');
    
    // Get all customers
    const customers = getCustomers();
    const tbody = document.getElementById('invoiceItems');
    tbody.innerHTML = '';
    
    // Add a header for advance payments
    const header = document.createElement('tr');
    header.innerHTML = `
        <th>Date</th>
        <th>Customer</th>
        <th>Phone</th>
        <th>Amount</th>
        <th>Note</th>
        <th>Actions</th>
    `;
    tbody.appendChild(header);
    
    // Process each customer's advances
    customers.forEach(customer => {
        if (!customer.advances || customer.advances.length === 0) return;
        
        // Sort advances by date (newest first)
        const sortedAdvances = [...customer.advances].sort((a, b) => {
            const dateA = a.date ? new Date(a.date) : new Date(a.timestamp);
            const dateB = b.date ? new Date(b.date) : new Date(b.timestamp);
            return dateB - dateA;
        });
        
        // Calculate total advance for tooltip
        const totalAdvance = sortedAdvances.reduce((sum, adv) => sum + parseFloat(adv.amount || 0), 0);
        
        // Create tooltip content
        let tooltipContent = `<div class="advance-tooltip">
            <div class="tooltip-header">
                <strong>${customer.name || 'Customer'}'s Advance History</strong>
                <div class="total-advance">Total: ₹${totalAdvance.toLocaleString('en-IN', {minimumFractionDigits: 2})}</div>
            </div>
            <div class="advance-history">`;
        
        sortedAdvances.forEach(adv => {
            const date = adv.date || new Date(adv.timestamp).toLocaleDateString();
            tooltipContent += `
                <div class="advance-item">
                    <span class="advance-date">${date}</span>
                    <span class="advance-amt">₹${parseFloat(adv.amount).toLocaleString('en-IN', {minimumFractionDigits: 2})}</span>
                    ${adv.note ? `<div class="advance-note">${adv.note}</div>` : ''}
                </div>`;
        });
        
        tooltipContent += `
            </div>
        </div>`;
        
        // Add a row for the customer showing their latest advance
        const latestAdvance = sortedAdvances[0];
        const row = document.createElement('tr');
        row.className = 'customer-advance-row';
        row.innerHTML = `
            <td>${latestAdvance.date || new Date(latestAdvance.timestamp).toLocaleDateString()}</td>
            <td>${customer.name || 'N/A'}</td>
            <td>${customer.phone || 'N/A'}</td>
            <td class="advance-amount" onmouseover="showAdvanceTooltip(this, '${customer.phone}')" onmouseout="hideAdvanceTooltip()">
                ₹${parseFloat(totalAdvance).toLocaleString('en-IN')}
                <div class="tooltip-arrow"></div>
            </td>
            <td>${latestAdvance.note || ''}</td>
            <td class="actions-cell">
                <button onclick="printAdvanceReceipt('${customer.phone}', '${latestAdvance.id}')" class="btn-icon" title="Print Receipt">
                    <i class="fas fa-print"></i>
                </button>
            </td>
            <div id="tooltip-${customer.phone}" class="advance-tooltip" style="display: none;">
                ${tooltipContent}
            </div>
        `;
        tbody.appendChild(row);
    });
    
    // Update active tab
    document.querySelectorAll('.invoice-tabs button').forEach(btn => btn.classList.remove('active'));
    document.getElementById('advancePaymentsBtn').classList.add('active');
}

// Show advance tooltip
function showAdvanceTooltip(element, customerPhone) {
    // Hide any other open tooltips
    document.querySelectorAll('.advance-tooltip').forEach(tooltip => {
        tooltip.style.display = 'none';
    });
    
    const tooltip = document.getElementById(`tooltip-${customerPhone}`);
    if (!tooltip) return;
    
    // Position the tooltip
    const rect = element.getBoundingClientRect();
    tooltip.style.position = 'fixed';
    tooltip.style.left = `${rect.left + window.scrollX}px`;
    tooltip.style.top = `${rect.bottom + window.scrollY + 5}px`;
    tooltip.style.display = 'block';
    tooltip.style.zIndex = '1000';
}

// Hide advance tooltip
function hideAdvanceTooltip() {
    // Don't hide if mouse moves to tooltip
    const tooltips = document.querySelectorAll('.advance-tooltip');
    tooltips.forEach(tooltip => {
        tooltip.addEventListener('mouseover', () => {
            clearTimeout(tooltip.hideTimeout);
        });
        
        tooltip.addEventListener('mouseout', () => {
            tooltip.hideTimeout = setTimeout(() => {
                tooltip.style.display = 'none';
            }, 300);
        });
    });
}

// Confirm before clearing all advances
function confirmClearAllAdvances() {
    if (confirm('Are you sure you want to clear ALL advance payments? This action cannot be undone.')) {
        clearAllAdvances();
    }
}

// Clear all advance payments
function clearAllAdvances() {
    const customers = getCustomers();
    let hasAdvances = false;
    
    // Check if there are any advances to clear
    for (const customer of customers) {
        if (customer.advances && customer.advances.length > 0) {
            hasAdvances = true;
            break;
        }
    }
    
    if (!hasAdvances) {
        alert('No advance payments found to clear.');
        return;
    }
    
    // Clear all advances
    const updatedCustomers = customers.map(customer => {
        return {
            ...customer,
            advances: []
        };
    });
    
    // Save the updated customers
    saveCustomers(updatedCustomers);
    
    // Update the display
    displayCustomers();
    updateDashboard();
    
    // If we're on the advance payments tab, refresh that view
    if (document.getElementById('advancePaymentsBtn')?.classList.contains('active')) {
        showAdvancePayments();
    }
    
    alert('All advance payments have been cleared successfully.');
}

// Show invoice selection modal for returns
function showSelectInvoiceForReturn() {
    // Hide manual return form and show invoice selection
    document.getElementById('manualReturnForm').classList.add('hidden');
    document.getElementById('selectedInvoiceForReturn').classList.add('hidden');
    
    // Show invoice list with a special class for return selection
    const invoiceList = document.querySelector('.invoice-list');
    invoiceList.classList.add('select-invoice-mode');
    
    // Add a header for the invoice selection
    const header = document.createElement('div');
    header.className = 'section-header';
    header.innerHTML = `
        <h3>Select an Invoice for Return</h3>
        <button onclick="cancelInvoiceSelection()" class="secondary">
            <i class="fas fa-times"></i> Cancel
        </button>
    `;
    
    // Insert the header
    const existingHeader = document.querySelector('.select-invoice-mode .section-header');
    if (existingHeader) {
        existingHeader.remove();
    }
    invoiceList.insertBefore(header, invoiceList.firstChild);
    
    // Show the invoices section
    showSection('invoices');
    
    // Add click handler to invoice rows
    setTimeout(() => {
        document.querySelectorAll('.invoice-row').forEach(row => {
            row.onclick = function() {
                const invoiceId = this.getAttribute('data-invoice-id');
                if (invoiceId) {
                    selectInvoiceForReturn(invoiceId);
                }
            };
        });
    }, 100);
}

// Cancel invoice selection mode
function cancelInvoiceSelection() {
    document.querySelector('.invoice-list').classList.remove('select-invoice-mode');
    document.querySelector('.select-invoice-mode .section-header')?.remove();
    showSection('returns');
}

// Select an invoice for return
function selectInvoiceForReturn(invoiceId) {
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices') || '[]');
    const invoice = invoices.find(inv => inv.invoiceId === invoiceId);
    
    if (!invoice) {
        alert('Invoice not found!');
        return;
    }
    
    // Populate the return form with invoice details
    document.getElementById('selectedInvoiceNumber').textContent = invoice.invoiceId;
    document.getElementById('returnCustomerName').textContent = invoice.customerName || 'N/A';
    document.getElementById('returnInvoiceDate').textContent = invoice.date || 'N/A';
    document.getElementById('returnInvoiceTotal').textContent = invoice.total ? parseFloat(invoice.total).toFixed(2) : '0.00';
    
    // Populate items table
    const tbody = document.getElementById('returnItemsBody');
    tbody.innerHTML = '';
    
    if (invoice.items && invoice.items.length > 0) {
        invoice.items.forEach(item => {
            const row = document.createElement('tr');
            row.innerHTML = `
                <td>${item.name || 'N/A'}</td>
                <td>${item.brand || 'N/A'}</td>
                <td>${item.quantity || 0}</td>
                <td>₹${parseFloat(item.price || 0).toFixed(2)}</td>
                <td>₹${parseFloat(item.total || 0).toFixed(2)}</td>
                <td>
                    <input type="number" class="form-control return-qty" 
                           min="0" max="${item.quantity || 0}" 
                           value="0" 
                           data-item-name="${item.name || ''}"
                           data-item-price="${item.price || 0}">
                </td>
            `;
            tbody.appendChild(row);
        });
    }
    
    // Show the return form and hide the manual form
    document.getElementById('manualReturnForm').classList.add('hidden');
    document.getElementById('selectedInvoiceForReturn').classList.remove('hidden');
    
    // Show the returns section
    showSection('returns');
    
    // Remove the select invoice mode
    document.querySelector('.invoice-list')?.classList.remove('select-invoice-mode');
    document.querySelector('.select-invoice-mode .section-header')?.remove();
}

// Clear selected invoice
function clearSelectedInvoice() {
    document.getElementById('selectedInvoiceForReturn').classList.add('hidden');
    document.getElementById('manualReturnForm').classList.remove('hidden');
    document.getElementById('returnForm').reset();
}

// Show manual return form
function showManualReturnForm() {
    document.getElementById('selectedInvoiceForReturn').classList.add('hidden');
    document.getElementById('manualReturnForm').classList.remove('hidden');
    document.getElementById('manualReturnFields').classList.add('hidden');
    document.getElementById('returnForm').reset();
    
    // Populate invoice dropdown
    populateInvoiceDropdown();
}

// Populate invoice dropdown
function populateInvoiceDropdown() {
    const select = document.getElementById('invoiceSelect');
    select.innerHTML = '<option value="">-- Select an Invoice --</option>';
    
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices') || '[]');
    
    // Sort by date (newest first)
    invoices.sort((a, b) => {
        return new Date(b.date) - new Date(a.date);
    });
    
    invoices.forEach(invoice => {
        if (invoice.invoiceId && invoice.date) {
            const option = document.createElement('option');
            option.value = invoice.invoiceId;
            const date = new Date(invoice.date).toLocaleDateString();
            option.textContent = `${invoice.invoiceId} - ${invoice.customerName || 'Unknown'} - ${date} - ₹${parseFloat(invoice.total || 0).toFixed(2)}`;
            select.appendChild(option);
        }
    });
}

// Load invoice data when selected from dropdown
function loadInvoiceForReturn(invoiceId) {
    try {
        if (!invoiceId) {
            document.getElementById('manualReturnFields').classList.add('hidden');
            return;
        }
        
        const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices') || '[]');
        const invoice = invoices.find(inv => inv.invoiceId === invoiceId);
        
        if (!invoice) {
            throw new Error('Invoice not found!');
        }
        
        // Store the selected invoice for reference
        selectedReturnInvoice = {...invoice, originalItems: [...invoice.items]};
        
        // Update the UI to show the selected invoice
        document.getElementById('selectedInvoiceNumber').textContent = invoice.invoiceId;
        document.getElementById('returnCustomerName').textContent = invoice.customerName || 'Customer';
        document.getElementById('returnCustomerPhoneDisplay').textContent = invoice.customerPhone || 'N/A';
        document.getElementById('returnCustomerEmail').textContent = invoice.customerEmail || 'N/A';
        document.getElementById('returnCustomerAddress').textContent = invoice.customerAddress || 'N/A';
        
        // Format the invoice date
        const invoiceDate = invoice.date ? new Date(invoice.date) : new Date();
        document.getElementById('returnInvoiceDate').textContent = invoiceDate.toLocaleDateString('en-IN', {
            year: 'numeric',
            month: 'short',
            day: 'numeric',
            hour: '2-digit',
            minute: '2-digit'
        });
        
        // Update the invoice total
        const invoiceTotal = parseFloat(invoice.total || 0);
        document.getElementById('returnInvoiceTotal').textContent = invoiceTotal.toFixed(2);
        
        // Populate the return items table
        const tbody = document.getElementById('returnItemsBody');
        tbody.innerHTML = '';
        
        if (invoice.items && invoice.items.length > 0) {
            invoice.items.forEach((item, index) => {
                const row = document.createElement('tr');
                row.className = 'return-item-row';
                row.dataset.itemName = item.name;
                
                // Calculate max returnable quantity (original quantity minus any previously returned)
                const originalQty = parseFloat(item.quantity) || 0;
                const returnedQty = (invoice.returns || []).reduce((sum, ret) => {
                    const retItem = ret.items.find(i => i.name === item.name);
                    return sum + (retItem ? parseFloat(retItem.quantity) : 0);
                }, 0);
                
                const maxReturnableQty = Math.max(0, originalQty - returnedQty);
                
                // Skip items that have already been fully returned
                if (maxReturnableQty <= 0) {
                    return;
                }
                
                const itemPrice = parseFloat(item.price) || 0;
                const itemTotal = itemPrice * originalQty;
                
                row.innerHTML = `
                    <td>${item.name || 'Unknown Item'}</td>
                    <td>${item.brand || 'N/A'}</td>
                    <td class="text-right">${originalQty}</td>
                    <td class="text-right">₹${itemPrice.toFixed(2)}</td>
                    <td class="text-right">₹${itemTotal.toFixed(2)}</td>
                    <td class="text-center">
                        <input type="number" 
                               class="return-qty form-control" 
                               min="0" 
                               max="${maxReturnableQty}" 
                               value="0" 
                               data-item-name="${item.name}" 
                               data-item-brand="${item.brand || ''}" 
                               data-item-price="${itemPrice}"
                               onchange="updateReturnTotal()"
                               style="width: 80px; text-align: center; padding: 5px;">
                    </td>
                `;
                
                tbody.appendChild(row);
            });
            
            // Add event listener for the "Other" reason option
            document.getElementById('returnReason').addEventListener('change', function() {
                const otherReasonContainer = document.getElementById('otherReasonContainer');
                if (this.value === 'Other') {
                    otherReasonContainer.style.display = 'block';
                } else {
                    otherReasonContainer.style.display = 'none';
                }
            });
            
            // Show the return form
            document.getElementById('selectedInvoiceForReturn').classList.remove('hidden');
            
            // Scroll to the return form
            document.getElementById('selectedInvoiceForReturn').scrollIntoView({ behavior: 'smooth' });
            
        } else {
            throw new Error('No items found in this invoice');
        }
        
    } catch (error) {
        console.error('Error loading invoice for return:', error);
        alert(error.message || 'An error occurred while loading the invoice');
        clearSelectedInvoice();
    }
}

// Search invoices by phone number
function searchInvoicesByPhone() {
    const phone = document.getElementById('returnCustomerPhone').value.trim();
    if (!phone) {
        alert('Please enter a phone number');
        return;
    }

    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices') || '[]');
    const customerInvoices = invoices.filter(invoice => 
        invoice.customerPhone === phone || invoice.phone === phone
    );

    const resultsDiv = document.getElementById('invoiceSearchResults');
    const invoiceList = document.getElementById('returnInvoiceList');
    
    if (customerInvoices.length === 0) {
        invoiceList.innerHTML = '<div class="no-results">No invoices found for this phone number</div>';
        resultsDiv.classList.remove('hidden');
        return;
    }

    // Sort by date (newest first)
    customerInvoices.sort((a, b) => new Date(b.date) - new Date(a.date));

    // Display invoices
    invoiceList.innerHTML = customerInvoices.map(invoice => `
        <div class="invoice-item" onclick="selectInvoiceForReturn('${invoice.invoiceId}')">
            <div class="invoice-header">
                <span class="invoice-number">Invoice #${invoice.invoiceId}</span>
                <span class="invoice-date">${new Date(invoice.date).toLocaleDateString()}</span>
                <span class="invoice-total">₹${parseFloat(invoice.total || 0).toFixed(2)}</span>
            </div>
            <div class="invoice-customer">
                ${invoice.customerName || 'Customer'}
            </div>
        </div>
    `).join('');

    resultsDiv.classList.remove('hidden');
}

// Select an invoice for return
function selectInvoiceForReturn(invoiceId) {
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices') || '[]');
    const invoice = invoices.find(inv => inv.invoiceId === invoiceId);
    
    if (!invoice) {
        alert('Invoice not found!');
        return;
    }

    // Store the selected invoice
    selectedReturnInvoice = {...invoice, originalItems: [...invoice.items]};
    
    // Show the selected invoice
    document.getElementById('selectedInvoiceNumber').textContent = invoiceId;
    document.getElementById('invoiceSearchResults').classList.add('hidden');
    document.getElementById('selectedInvoiceForReturn').classList.remove('hidden');
    
    // Display invoice items for return selection
    const itemsContainer = document.createElement('div');
    itemsContainer.className = 'return-items';
    
    itemsContainer.innerHTML = `
        <h4>Select items to return:</h4>
        <table class="data-table">
            <thead>
                <tr>
                    <th>Select</th>
                    <th>Item</th>
                    <th>Quantity</th>
                    <th>Price</th>
                    <th>Total</th>
                </tr>
            </thead>
            <tbody id="returnItemsList">
                ${invoice.items.map((item, index) => `
                    <tr>
                        <td>
                            <input type="checkbox" id="returnItem_${index}" 
                                   onchange="updateReturnQuantity(${index}, this.checked)">
                        </td>
                        <td>${item.name}</td>
                        <td>
                            <input type="number" id="returnQty_${index}" 
                                   min="1" max="${item.quantity}" value="1" 
                                   class="qty-input" disabled>
                        </td>
                        <td>₹${parseFloat(item.price || 0).toFixed(2)}</td>
                        <td>₹${(item.price * item.quantity).toFixed(2)}</td>
                    </tr>
                `).join('')}
            </tbody>
        </table>
        <div class="form-actions">
            <button onclick="processReturn()" class="primary" id="processReturnBtn" disabled>
                <i class="fas fa-check"></i> Process Return
            </button>
            <button onclick="clearSelectedInvoice()" class="secondary">
                <i class="fas fa-times"></i> Cancel
            </button>
        </div>
    `;
    
    const cardBody = document.querySelector('#selectedInvoiceForReturn .card-body');
    cardBody.innerHTML = '';
    cardBody.appendChild(itemsContainer);
}

// Update return quantity field state
function updateReturnQuantity(index, isChecked) {
    const qtyInput = document.getElementById(`returnQty_${index}`);
    qtyInput.disabled = !isChecked;
    
    // Enable/disable process return button based on selection
    const hasSelectedItems = Array.from(document.querySelectorAll('#returnItemsList input[type="checkbox"]'))
        .some(cb => cb.checked);
    document.getElementById('processReturnBtn').disabled = !hasSelectedItems;
}

// Process the return
function processReturn() {
    if (!selectedReturnInvoice) return;
    
    const checkboxes = document.querySelectorAll('#returnItemsList input[type="checkbox"]:checked');
    if (checkboxes.length === 0) {
        alert('Please select at least one item to return');
        return;
    }
    
    if (!confirm('Are you sure you want to process this return?')) {
        return;
    }
    
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices') || '[]');
    const invoiceIndex = invoices.findIndex(inv => inv.invoiceId === selectedReturnInvoice.invoiceId);
    
    if (invoiceIndex === -1) {
        alert('Error: Original invoice not found!');
        return;
    }
    
    const invoice = invoices[invoiceIndex];
    let totalReturnAmount = 0;
    
    // Process each selected item for return
    checkboxes.forEach(checkbox => {
        const index = parseInt(checkbox.id.split('_')[1]);
        const qtyInput = document.getElementById(`returnQty_${index}`);
        const returnQty = parseInt(qtyInput.value) || 0;
        
        if (returnQty > 0 && returnQty <= invoice.items[index].quantity) {
            // Calculate return amount
            const item = invoice.items[index];
            const returnAmount = (item.price * returnQty);
            totalReturnAmount += returnAmount;
            
            // Update item quantity or remove if all are returned
            if (returnQty >= item.quantity) {
                invoice.items.splice(index, 1);
            } else {
                item.quantity -= returnQty;
                item.total = item.price * item.quantity;
            }
            
            // Add returned items back to stock
            const stock = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock') || '[]');
            const stockItem = stock.find(s => s.name === item.name);
            
            if (stockItem) {
                // Update existing stock item
                stockItem.quantity = (parseFloat(stockItem.quantity) + returnQty).toString();
                
                // Update last updated timestamp
                stockItem.lastUpdated = new Date().toISOString();
                
                // Add a note about the return
                if (!stockItem.notes) stockItem.notes = [];
                stockItem.notes.unshift({
                    type: 'return',
                    date: new Date().toISOString(),
                    quantity: returnQty,
                    fromInvoice: selectedReturnInvoice.invoiceId,
                    notes: 'Return from customer: ' + (invoice.customerName || invoice.customerPhone)
                });
                
                // Sort stock items by name for consistency
                stock.sort((a, b) => a.name.localeCompare(b.name));
                
                // Save updated stock
                localStorage.setItem(STORAGE_PREFIX + 'stock', JSON.stringify(stock));
                
                // Update the stock display if we're on the stock page
                if (document.getElementById('stock') && !document.getElementById('stock').classList.contains('hidden')) {
                    updateStockTable();
                }
            } else {
                // If item doesn't exist in stock, add it as a new stock item
                stock.push({
                    name: item.name,
                    quantity: returnQty.toString(),
                    price: item.price.toString(),
                    unit: item.unit || 'pcs',
                    category: item.category || 'Returned Items',
                    lastUpdated: new Date().toISOString(),
                    notes: [{
                        type: 'return',
                        date: new Date().toISOString(),
                        quantity: returnQty,
                        fromInvoice: selectedReturnInvoice.invoiceId,
                        notes: 'Return from customer: ' + (invoice.customerName || invoice.customerPhone)
                    }]
                });
                
                // Sort and save
                stock.sort((a, b) => a.name.localeCompare(b.name));
                localStorage.setItem(STORAGE_PREFIX + 'stock', JSON.stringify(stock));
                
                // Update the stock display if we're on the stock page
                if (document.getElementById('stock') && !document.getElementById('stock').classList.contains('hidden')) {
                    updateStockTable();
                }
            }
        }
    });
    
    // Update invoice total
    invoice.total = invoice.items.reduce((sum, item) => sum + (parseFloat(item.total) || 0), 0);
    
    // Save the updated invoice
    localStorage.setItem(STORAGE_PREFIX + 'invoices', JSON.stringify(invoices));
    
    // Create a return record
    const returns = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'returns') || '[]');
    const returnRecord = {
        returnId: 'R' + Date.now(),
        originalInvoiceId: invoice.invoiceId,
        date: new Date().toISOString(),
        items: Array.from(checkboxes).map(checkbox => {
            const index = parseInt(checkbox.id.split('_')[1]);
            const qtyInput = document.getElementById(`returnQty_${index}`);
            const returnQty = parseInt(qtyInput.value) || 0;
            const originalItem = selectedReturnInvoice.originalItems[index];
            return {
                name: originalItem.name,
                quantity: returnQty,
                price: originalItem.price,
                total: originalItem.price * returnQty
            };
        }),
        total: totalReturnAmount,
        customerName: invoice.customerName,
        customerPhone: invoice.customerPhone || invoice.phone
    };
    
    returns.push(returnRecord);
    localStorage.setItem(STORAGE_PREFIX + 'returns', JSON.stringify(returns));
    
    // Show success message and reset
    alert(`Return processed successfully. Total amount returned: ₹${totalReturnAmount.toFixed(2)}`);
    clearSelectedInvoice();
    
    // Update UI
    showSection('returns');
    updateDashboard();
}

// Update the total return amount based on selected quantities
function updateReturnTotal() {
    try {
        let total = 0;
        const returnQtyInputs = document.querySelectorAll('input.return-qty');
        
        returnQtyInputs.forEach(input => {
            const qty = parseFloat(input.value) || 0;
            const price = parseFloat(input.getAttribute('data-item-price') || 0);
            total += qty * price;
        });
        
        // Update the total display
        const totalElement = document.getElementById('returnTotalAmount');
        if (totalElement) {
            totalElement.textContent = total.toFixed(2);
        }
        
        return total;
    } catch (error) {
        console.error('Error updating return total:', error);
        return 0;
    }
}

// Clear the selected invoice
function clearSelectedInvoice() {
    try {
        selectedReturnInvoice = null;
        document.getElementById('selectedInvoiceForReturn').classList.add('hidden');
        document.getElementById('returnCustomerPhone').value = '';
        document.getElementById('returnItemsBody').innerHTML = '';
        document.getElementById('returnReason').value = '';
        document.getElementById('returnOtherReason').value = '';
        document.getElementById('otherReasonContainer').style.display = 'none';
        document.getElementById('returnError').style.display = 'none';
        
        // Reset the form
        const form = document.querySelector('#selectedInvoiceForReturn form');
        if (form) form.reset();
        
    } catch (error) {
        console.error('Error clearing selected invoice:', error);
    }
}

// Process return from invoice
function processReturnFromInvoice() {
    try {
        const returnReason = document.getElementById('returnReason').value;
        const otherReason = document.getElementById('returnOtherReason').value;
        const errorElement = document.getElementById('returnError');
        const errorText = document.getElementById('returnErrorText');
        
        // Reset error state
        errorElement.style.display = 'none';
        
        // Validate reason
        if (!returnReason) {
            errorText.textContent = 'Please select a reason for return';
            errorElement.style.display = 'block';
            return;
        }
        
        if (returnReason === 'Other' && !otherReason.trim()) {
            errorText.textContent = 'Please specify the reason for return';
            errorElement.style.display = 'block';
            document.getElementById('returnOtherReason').focus();
            return;
        }
        
        // Get all items with return quantities
        const returnItems = [];
        const returnQtyInputs = document.querySelectorAll('input[type="number"].return-qty');
        
        returnQtyInputs.forEach(input => {
            const maxQty = parseInt(input.getAttribute('max')) || 0;
            const qty = parseInt(input.value) || 0;
            
            if (qty > 0) {
                if (qty > maxQty) {
                    throw new Error(`Return quantity cannot exceed the purchased quantity (${maxQty})`);
                }
                
                returnItems.push({
                    name: input.getAttribute('data-item-name') || '',
                    brand: input.getAttribute('data-item-brand') || '',
                    price: parseFloat(input.getAttribute('data-item-price') || 0),
                    quantity: qty,
                    total: parseFloat(input.getAttribute('data-item-price') || 0) * qty,
                    originalQty: maxQty
                });
            }
        });
        
        if (returnItems.length === 0) {
            errorText.textContent = 'Please select at least one item to return';
            errorElement.style.display = 'block';
            return;
        }
        
        // Calculate total return amount
        const totalReturn = returnItems.reduce((sum, item) => sum + item.total, 0);
        const invoiceId = document.getElementById('selectedInvoiceNumber').textContent;
        
        if (!invoiceId) {
            throw new Error('Invalid invoice selected');
        }
        
        // Create return record
        const returnRecord = {
            id: 'RTN-' + Date.now(),
            invoiceId: invoiceId,
            date: new Date().toISOString().split('T')[0],
            customerName: document.getElementById('returnCustomerName').textContent || 'Customer',
            customerPhone: document.getElementById('returnCustomerPhone').value,
            items: returnItems,
            total: parseFloat(totalReturn.toFixed(2)),
            reason: returnReason === 'Other' ? otherReason : returnReason,
            status: 'Completed',
            timestamp: new Date().toISOString(),
            processedBy: 'System' // You might want to track who processed this
        };
        
        // Save the return record
        const returns = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'returns') || '[]');
        returns.unshift(returnRecord); // Add to beginning to show most recent first
        localStorage.setItem(STORAGE_PREFIX + 'returns', JSON.stringify(returns));
        
        // Update stock (add returned items back to inventory)
        const stock = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock') || '[]');
        const stockUpdates = [];
        
        returnItems.forEach(item => {
            const stockItem = stock.find(s => s.name === item.name);
            if (stockItem) {
                const newQty = (parseFloat(stockItem.quantity) + item.quantity).toFixed(2);
                stockItem.quantity = newQty;
                stockUpdates.push(`${item.name}: +${item.quantity} (New Qty: ${newQty})`);
            } else {
                // If item not found in stock, add it
                stock.push({
                    name: item.name,
                    brand: item.brand,
                    quantity: item.quantity.toString(),
                    price: item.price.toString(),
                    lastUpdated: new Date().toISOString()
                });
                stockUpdates.push(`Added new item: ${item.name} (${item.quantity})`);
            }
        });
        
        localStorage.setItem(STORAGE_PREFIX + 'stock', JSON.stringify(stock));
        
        // Update the original invoice to mark items as returned
        const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices') || '[]');
        const invoiceIndex = invoices.findIndex(inv => inv.invoiceId === invoiceId);
        
        if (invoiceIndex !== -1) {
            const invoice = invoices[invoiceIndex];
            
            // Initialize returns array if it doesn't exist
            if (!invoice.returns) {
                invoice.returns = [];
            }
            
            // Add this return to the invoice's returns
            invoice.returns.push({
                id: returnRecord.id,
                date: returnRecord.date,
                amount: returnRecord.total,
                items: returnItems.map(item => ({
                    name: item.name,
                    quantity: item.quantity,
                    amount: item.total
                }))
            });
            
            // Update invoice status if fully returned
            const totalItems = invoice.items.reduce((sum, item) => sum + (parseInt(item.quantity) || 0), 0);
            const totalReturned = returnItems.reduce((sum, item) => sum + item.quantity, 0);
            
            if (totalReturned >= totalItems) {
                invoice.status = 'Returned';
            } else if (totalReturned > 0) {
                invoice.status = 'Partially Returned';
            }
            
            // Save the updated invoice
            localStorage.setItem(STORAGE_PREFIX + 'invoices', JSON.stringify(invoices));
        }
        
        // Show success message with details
        const successMessage = `Successfully processed return for ₹${totalReturn.toFixed(2)}\n\n` +
                             `Return ID: ${returnRecord.id}\n` +
                             `Invoice: ${invoiceId}\n` +
                             `Items returned: ${returnItems.length}\n` +
                             `Stock updated: ${stockUpdates.join(', ')}`;
        
        alert(successMessage);
        
        // Reset the form
        clearSelectedInvoice();
        
        // Update the UI
        updateDashboard();
        displayStock();
        
        // If we're in the returns section, refresh the view
        if (document.getElementById('returns') && !document.getElementById('returns').classList.contains('hidden')) {
            showReturnSection();
        }
        
    } catch (error) {
        console.error('Error processing return:', error);
        const errorElement = document.getElementById('returnError') || { style: {}, textContent: '' };
        errorElement.textContent = error.message || 'An error occurred while processing the return';
        errorElement.style.display = 'block';
        errorElement.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
}

// Close tooltip when clicking outside
document.addEventListener('click', (e) => {
    if (!e.target.closest('.advance-amount') && !e.target.closest('.advance-tooltip')) {
        document.querySelectorAll('.advance-tooltip').forEach(tooltip => {
            tooltip.style.display = 'none';
        });
    }
});

// Print advance receipt
function printAdvanceReceipt(customerPhone, advanceId) {
    const customers = getCustomers();
    const customer = customers.find(c => c.phone === customerPhone);
    if (!customer) return;
    
    const advance = customer.advances?.find(a => a.id === advanceId);
    if (!advance) return;
    
    const receiptWindow = window.open('', '_blank');
    const receiptContent = `
        <!DOCTYPE html>
        <html>
        <head>
            <title>Advance Receipt</title>
            <style>
                body { font-family: Arial, sans-serif; padding: 20px; }
                .header { text-align: center; margin-bottom: 20px; }
                .receipt { max-width: 400px; margin: 0 auto; }
                .details { margin: 20px 0; }
                .detail-row { display: flex; justify-content: space-between; margin: 5px 0; }
                .total { font-weight: bold; font-size: 1.2em; margin: 20px 0; text-align: right; }
                .footer { margin-top: 30px; text-align: center; font-size: 0.9em; color: #666; }
                @media print { button { display: none; } }
            </style>
        </head>
        <body>
            <div class="receipt">
                <div class="header">
                    <h2>Advance Payment Receipt</h2>
                    <p>${new Date(advance.timestamp).toLocaleString()}</p>
                </div>
                <div class="details">
                    <div class="detail-row"><span>Receipt #:</span> <span>ADV-${advance.id.slice(-6)}</span></div>
                    <div class="detail-row"><span>Customer:</span> <span>${customer.name || 'N/A'}</span></div>
                    <div class="detail-row"><span>Phone:</span> <span>${customer.phone || 'N/A'}</span></div>
                    <div class="detail-row"><span>Date:</span> <span>${advance.date || new Date(advance.timestamp).toLocaleDateString()}</span></div>
                    <div class="detail-row"><span>Note:</span> <span>${advance.note || 'Advance Payment'}</span></div>
                    <div class="total">
                        <div>Advance Amount:</div>
                        <div>₹${parseFloat(advance.amount).toLocaleString('en-IN', {minimumFractionDigits: 2})}</div>
                    </div>
                </div>
                <div class="footer">
                    <p>Thank you for your payment!</p>
                    <p>${new Date().getFullYear()} © Your Business Name</p>
                </div>
                <div style="text-align: center; margin-top: 20px;">
                    <button onclick="window.print()">Print Receipt</button>
                    <button onclick="window.close()">Close</button>
                </div>
            </div>
        </body>
        </html>
    `;
    
    receiptWindow.document.open();
    receiptWindow.document.write(receiptContent);
    receiptWindow.document.close();
}

// Show Add Advance for specific customer
function showAddAdvanceForCustomer(phone) {
    const modal = document.getElementById('advanceModal');
    const customerSelect = document.getElementById('advanceCustomerSelect');
    const today = new Date().toISOString().split('T')[0];
    
    // Set default date to today
    document.getElementById('advanceDate').value = today;
    
    // Clear previous options and add default
    customerSelect.innerHTML = '';
    
    // Add customers to select
    const customers = getCustomers();
    customers.forEach(customer => {
        const option = document.createElement('option');
        option.value = customer.phone;
        option.textContent = `${customer.name} (${customer.phone})`;
        if (customer.phone === phone) {
            option.selected = true;
        }
        customerSelect.appendChild(option);
    });
    
    // Show the modal
    modal.classList.remove('hidden');
    
    // Focus on the amount field
    document.getElementById('advanceAmount').focus();
}

function markInvoicesAsCompleted(phone) {
    if (!confirm('Are you sure you want to mark all pending invoices as paid for this customer?')) {
        return;
    }
    
    // Get all invoices
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices') || '[]');
    let updated = false;
    let updatedCount = 0;
    
    // Update all pending invoices to 'Completed' status
    const updatedInvoices = invoices.map(invoice => {
        // Check if invoice is pending for this customer
        const isPending = invoice.status && 
                         (invoice.status.toLowerCase() === 'pending' || 
                          invoice.status === 'Pending' || 
                          invoice.status === 'PENDING');
        
        if (invoice.customerPhone === phone && isPending) {
            updated = true;
            updatedCount++;
            // Create a new invoice object with updated status
            return { 
                ...invoice, 
                status: 'Completed',
                // Clear advance and balance when marking as paid
                advance: 0,
                balance: 0,
                // Ensure all required fields are included
                invoiceId: invoice.invoiceId,
                customerName: invoice.customerName,
                customerPhone: invoice.customerPhone,
                date: invoice.date,
                items: invoice.items || [],
                total: invoice.total || 0,
                paymentMethod: invoice.paymentMethod || 'cash' // Ensure payment method is set
            };
        }
        return invoice;
    });
    
    if (updated) {
        try {
            // Save updated invoices
            localStorage.setItem(STORAGE_PREFIX + 'invoices', JSON.stringify(updatedInvoices));
            
            // Refresh UI
            displayCustomers();
            
            // Navigate to invoices tab to show the updated list
            showSection('invoices');
            showInvoices('all');
            
            // Update dashboard safely
            try {
                updateDashboard();
            } catch (e) {
                console.warn('Could not update dashboard:', e);
            }
            
            alert(`Successfully marked ${updatedCount} pending invoice(s) as paid.`);
        } catch (error) {
            console.error('Error updating invoices:', error);
            alert('An error occurred while updating the invoices. Please check the console for details.');
        }
    } else {
        alert('No pending invoices found for this customer.');
    }
}

function combinePendingInvoices(phone) {
    if (!confirm('This will combine all pending invoices into a single invoice. The original invoices will be marked as combined. Continue?')) {
        return;
    }
    
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices') || '[]');
    const customerInvoices = invoices.filter(inv => 
        inv.customerPhone === phone && inv.status === 'pending' && inv.status !== 'combined'
    );
    
    if (customerInvoices.length === 0) {
        alert('No pending invoices found for this customer.');
        return;
    }
    
    if (customerInvoices.length === 1) {
        alert('Only one pending invoice exists. No need to combine.');
        return;
    }
    
    // Calculate combined totals, including any advance already paid
    const combinedTotal = customerInvoices.reduce((sum, inv) => sum + parseFloat(inv.total || 0), 0);
    const totalAdvance = customerInvoices.reduce((sum, inv) => sum + parseFloat(inv.advance || 0), 0);
    const balanceAmount = Math.max(0, combinedTotal - totalAdvance);
    
    // Create a new combined invoice with a reference to the original invoices
    const customer = customerInvoices[0]; // Use first invoice's customer details
    const newInvoice = {
        invoiceId: generateInvoiceId(),
        customerName: customer.customerName,
        customerPhone: customer.customerPhone,
        combinedFrom: customerInvoices.map(inv => ({
            invoiceId: inv.invoiceId,
            originalTotal: inv.total,
            originalDate: inv.date
        })),
        customerAddress: customer.customerAddress,
        date: new Date().toISOString().split('T')[0],
        items: [],
        subtotal: combinedTotal,
        tax: 0,
        discount: 0,
        total: combinedTotal,
        advance: totalAdvance,
        balance: balanceAmount,
        status: 'pending',
        paymentMethod: totalAdvance > 0 ? 'partial' : 'pending',
        notes: `Combined from ${customerInvoices.length} pending invoices`
    };
    
    // Combine all items from pending invoices
    customerInvoices.forEach(inv => {
        if (inv.items && Array.isArray(inv.items)) {
            inv.items.forEach(item => {
                // Check if item already exists in the new invoice
                const existingItem = newInvoice.items.find(i => 
                    i.name === item.name && i.brand === item.brand && i.unit === item.unit
                );
                
                if (existingItem) {
                    // If item exists, update quantity
                    existingItem.quantity = (parseFloat(existingItem.quantity) + parseFloat(item.quantity)).toString();
                    existingItem.total = (parseFloat(existingItem.quantity) * parseFloat(existingItem.price)).toFixed(2);
                } else {
                    // Add new item
                    newInvoice.items.push({...item});
                }
            });
        }
    });
    
    // Mark original invoices as 'combined' instead of deleting them
    const updatedInvoices = invoices.map(inv => {
        if (customerInvoices.some(ci => ci.invoiceId === inv.invoiceId)) {
            return { 
                ...inv, 
                status: 'combined', 
                combinedInto: newInvoice.invoiceId,
                combinedDate: new Date().toISOString()
            };
        }
        return inv;
    });
    
    // Add the new combined invoice
    updatedInvoices.push(newInvoice);
    
    // Save to localStorage
    localStorage.setItem(STORAGE_PREFIX + 'invoices', JSON.stringify(updatedInvoices));
    
    // Update the display to show the combined status
    updateDashboard();
    
    // Show success message
    alert(`Successfully combined ${customerInvoices.length} pending invoices into a new invoice.`);
    
    // Refresh the display
    displayCustomers();
}



function saveCustomer(event) {
    event.preventDefault();
    
    const customerId = document.getElementById('customerId').value;
    const name = document.getElementById('modalCustomerName').value.trim();
    const phone = document.getElementById('modalCustomerPhone').value.trim();
    const address = document.getElementById('modalCustomerAddress').value.trim();
    
    if (!name || !phone) {
        alert('Please fill in all required fields (Name and Phone)');
        return;
    }
    
    const customers = getCustomers();
    const customerData = { name, phone, address };
    
    if (customerId) {
        // Update existing customer
        const index = customers.findIndex(c => c.id === customerId);
        if (index !== -1) {
            customers[index] = { ...customers[index], ...customerData };
        }
    } else {
        // Add new customer
        customerData.id = Date.now().toString();
        customerData.createdAt = new Date().toISOString();
        customers.push(customerData);
    }
    
    saveCustomers(customers);
    closeCustomerModal();
    displayCustomers();
    
    // Update customer dropdown in billing if on billing page
    if (document.getElementById('billing').classList.contains('hidden') === false) {
        updateCustomerDropdown();
    }
}

// Clear customer advance without deleting invoices
function clearCustomerAdvance(phone) {
    if (!confirm('This will clear all advance payments for this customer. Continue?')) {
        return;
    }
    
    try {
        // Get customers and find the one to clear
        const customers = getCustomers();
        const customerIndex = customers.findIndex(c => c.phone === phone);
        
        if (customerIndex === -1) {
            throw new Error('Customer not found');
        }
        
        // Clear advances
        customers[customerIndex].advances = [];
        
        // Save changes
        saveCustomers(customers);
        
        // Update UI
        displayCustomers();
        updateDashboard();
        
        alert('Advance cleared successfully');
    } catch (error) {
        console.error('Error clearing advance:', error);
        alert('Error: ' + error.message);
    }
}

function editCustomer(index) {
    const customers = getCustomers();
    if (index < 0 || index >= customers.length) return;
    
    const customer = customers[index];
    const customerForm = document.getElementById('customerForm');
    
    // Set form action to 'update' and store customer index
    customerForm.setAttribute('data-action', 'update');
    customerForm.setAttribute('data-index', index);
    
    // Fill the form with customer data
    document.getElementById('customerId').value = customer.id;
    document.getElementById('customerModalTitle').textContent = 'Edit Customer';
    document.getElementById('modalCustomerName').value = customer.name || '';
    document.getElementById('modalCustomerPhone').value = customer.phone || '';
    document.getElementById('modalCustomerAddress').value = customer.address || '';
    
    // Show the modal
    const customerModal = document.getElementById('customerModal');
    customerModal.classList.remove('hidden');
}

function deleteCustomer(index) {
    if (!confirm('Are you sure you want to delete this customer?')) return;
    
    const customers = getCustomers();
    if (index < 0 || index >= customers.length) return;
    
    customers.splice(index, 1);
    saveCustomers(customers);
    displayCustomers();
    
    // Update customer dropdown in billing if on billing page
    if (document.getElementById('billing').classList.contains('hidden') === false) {
        updateCustomerDropdown();
    }
}

function searchCustomers() {
    const searchTerm = document.getElementById('customerSearch').value.toLowerCase();
    const rows = document.querySelectorAll('#customersTableBody tr');
    
    rows.forEach(row => {
        const name = row.cells[0].textContent.toLowerCase();
        const phone = row.cells[1].textContent.toLowerCase();
        
        if (name.includes(searchTerm) || phone.includes(searchTerm)) {
            row.style.display = '';
        } else {
            row.style.display = 'none';
        }
    });
}

function updateCustomerDropdown() {
    const customers = getCustomers();
    const customerSelect = document.getElementById('customerSelect');
    
    if (!customerSelect) return;
    
    // Store the currently selected value
    const currentValue = customerSelect.value;
    
    // Clear existing options
    customerSelect.innerHTML = '';
    
    // Add default option
    const defaultOption = document.createElement('option');
    defaultOption.value = '';
    defaultOption.textContent = '-- Select Customer --';
    customerSelect.appendChild(defaultOption);
    
    // Sort customers by name for better usability
    const sortedCustomers = [...customers].sort((a, b) => {
        return (a.name || '').localeCompare(b.name || '');
    });
    
    // Add customer options with data attributes
    sortedCustomers.forEach(customer => {
        const option = document.createElement('option');
        option.value = customer.id;
        option.textContent = `${customer.name} (${customer.phone || 'No Phone'})`;
        option.setAttribute('data-name', customer.name || '');
        option.setAttribute('data-phone', customer.phone || '');
        option.setAttribute('data-address', customer.address || '');
        customerSelect.appendChild(option);
    });
    
    // Restore the selected value if it still exists
    if (currentValue) {
        customerSelect.value = currentValue;
    }
}

function fillCustomerDetails() {
    const customerSelect = document.getElementById('customerSelect');
    const selectedOption = customerSelect.options[customerSelect.selectedIndex];
    
    if (!selectedOption || !selectedOption.value) {
        // Clear the fields if no customer is selected
        document.getElementById('customerName').value = '';
        document.getElementById('customerPhone').value = '';
        document.getElementById('customerAddress').value = '';
        return;
    }
    
    // Get customer data from the selected option's data attributes
    const customerName = selectedOption.getAttribute('data-name') || '';
    const customerPhone = selectedOption.getAttribute('data-phone') || '';
    const customerAddress = selectedOption.getAttribute('data-address') || '';
    
    // Fill in the form fields
    document.getElementById('customerName').value = customerName;
    document.getElementById('customerPhone').value = customerPhone;
    document.getElementById('customerAddress').value = customerAddress;
    
    // If we don't have all the data in the option, try to get it from storage
    if (!customerName || !customerPhone) {
        const customers = getCustomers();
        const customer = customers.find(c => c.id === selectedOption.value);
        if (customer) {
            document.getElementById('customerName').value = customer.name || '';
            document.getElementById('customerPhone').value = customer.phone || '';
            document.getElementById('customerAddress').value = customer.address || '';
            
            // Update the option's data attributes for future reference
            selectedOption.setAttribute('data-name', customer.name || '');
            selectedOption.setAttribute('data-phone', customer.phone || '');
            selectedOption.setAttribute('data-address', customer.address || '');
        }
    }
}

// Initialize event listeners
document.addEventListener('DOMContentLoaded', () => {
    showSection('dashboard');
    updateDashboard();
    updateStockTable();
    document.addEventListener('click', closeDropdownOutside);

    const settingsSection = document.querySelector('.settings-section');
    if (settingsSection) {
        const backupButton = document.createElement('button');
        backupButton.textContent = 'Backup Data';
        backupButton.onclick = backupData;
        backupButton.className = 'settings-button';
        settingsSection.appendChild(backupButton);

        const restoreContainer = document.createElement('div');
        restoreContainer.className = 'restore-container';
        restoreContainer.style.marginTop = '10px';

        const fileInput = document.createElement('input');
        fileInput.type = 'file';
        fileInput.accept = '.json';
        fileInput.style.display = 'none';
        fileInput.onchange = (e) => {
            if (e.target.files.length > 0) {
                if (confirm('Are you sure you want to restore data from backup? This will replace all current data.')) {
                    restoreData(e.target.files[0]);
                }
            }
        };

        const restoreButton = document.createElement('button');
        restoreButton.textContent = 'Restore from Backup';
        restoreButton.onclick = () => fileInput.click();
        restoreButton.className = 'settings-button';

        restoreContainer.appendChild(fileInput);
        restoreContainer.appendChild(restoreButton);
        settingsSection.appendChild(restoreContainer);
    }
});

function showReturnSection() {
    showSection('returns');
    updateReturnItemsTable();
    updateReturnsHistory();
}

let selectedReturnItem = null;

function toggleReturnDropdown() {
    const dropdown = document.querySelector('.return-items');
    dropdown.classList.toggle('hidden');
}

function updateReturnItemsList(searchQuery = '') {
    const stockItems = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock'));
    const itemsList = document.getElementById('returnItemsList');
    itemsList.innerHTML = '';

    const filteredItems = searchQuery 
        ? stockItems.filter(item => 
            item.name.toLowerCase().includes(searchQuery.toLowerCase()) ||
            (item.brand && item.brand.toLowerCase().includes(searchQuery.toLowerCase()))
          )
        : stockItems;

    filteredItems.forEach((item, index) => {
        const div = document.createElement('div');
        div.className = 'select-option';
        div.innerHTML = `${item.name} ${item.brand ? `(${item.brand})` : ''}`;
        div.onclick = () => selectReturnItem(index);
        itemsList.appendChild(div);
    });
}

function filterReturnItems() {
    const searchQuery = document.getElementById('returnItemSearch').value;
    updateReturnItemsList(searchQuery);
}

function selectReturnItem(index) {
    const stockItems = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock'));
    const item = stockItems[index];
    selectedReturnItem = { ...item, index };

    // Update selected item display
    document.querySelector('.select-selected').textContent = item.name;
    document.getElementById('selectedItemName').textContent = item.name;
    document.getElementById('selectedItemBrand').textContent = item.brand || '-';
    document.getElementById('selectedItemPrice').textContent = item.price;
    document.getElementById('selectedItemStock').textContent = item.stock;
    document.getElementById('selectedItemUnit').textContent = item.unit;
    
    // Show item details and set max return quantity
    document.getElementById('selectedItemDetails').classList.remove('hidden');
    document.getElementById('returnQuantity').max = item.stock;
    
    // Hide dropdown
    document.querySelector('.return-items').classList.add('hidden');
}

function processSelectedItemReturn() {
    if (!selectedReturnItem) {
        alert('Please select an item first');
        return;
    }

    // Get customer information
    const customerName = document.getElementById('returnCustomerName').value.trim();
    const customerPhone = document.getElementById('returnCustomerPhone').value.trim();
    const returnReason = document.getElementById('returnReason').value;
    const otherReason = document.getElementById('returnOtherReason').value.trim();
    const returnQuantity = parseInt(document.getElementById('returnQuantity').value);

    // Validate all required fields
    if (!customerName || !customerPhone) {
        alert('Please enter customer name and phone number');
        return;
    }

    if (!returnReason) {
        alert('Please select a reason for return');
        return;
    }

    if (returnReason === 'Other' && !otherReason) {
        alert('Please specify the reason for return');
        return;
    }

    if (isNaN(returnQuantity) || returnQuantity < 1 || returnQuantity > selectedReturnItem.stock) {
        alert('Please enter a valid return quantity');
        return;
    }

    const stockItems = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock'));
    const item = stockItems[selectedReturnItem.index];

    // Update stock
    item.stock += returnQuantity;
    item.lastUpdated = new Date().toLocaleDateString();
    
    // Save to returns history
    const returns = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'returns'));
    returns.push({
        customerName,
        customerPhone,
        itemName: item.name,
        brand: item.brand,
        quantity: returnQuantity,
        unit: item.unit,
        date: new Date().toLocaleDateString(),
        price: item.price,
        reason: returnReason === 'Other' ? otherReason : returnReason
    });

    // Save updates
    localStorage.setItem(STORAGE_PREFIX + 'stock', JSON.stringify(stockItems));
    localStorage.setItem(STORAGE_PREFIX + 'returns', JSON.stringify(returns));

    // Update UI
    alert(`Successfully processed return for ${returnQuantity} ${item.unit}(s) of ${item.name}`);
    updateReturnItemsList();
    updateReturnsHistory();
    updateStockTable();
    
    // Reset form
    resetReturnForm();
}

function resetReturnForm() {
    // Reset selection
    selectedReturnItem = null;
    document.querySelector('.select-selected').textContent = 'Select Item';
    document.getElementById('selectedItemDetails').classList.add('hidden');
    
    // Reset customer information
    document.getElementById('returnCustomerName').value = '';
    document.getElementById('returnCustomerPhone').value = '';
    
    // Reset return details
    document.getElementById('returnQuantity').value = '1';
    document.getElementById('returnReason').value = '';
    document.getElementById('returnOtherReason').value = '';
    document.getElementById('returnOtherReason').classList.add('hidden');
}

function updateReturnsHistory() {
    const returns = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'returns'));
    const tbody = document.getElementById('returnsHistoryTable');
    tbody.innerHTML = '';

    // Show last 10 returns
    returns.slice(-10).reverse().forEach(returnItem => {
        const row = document.createElement('tr');
        row.innerHTML = `
            <td>${returnItem.date}</td>
            <td>${returnItem.customerName}</td>
            <td>${returnItem.customerPhone}</td>
            <td>${returnItem.itemName}</td>
            <td>${returnItem.brand || '-'}</td>
            <td>${returnItem.quantity}</td>
            <td>${returnItem.unit}</td>
            <td>${returnItem.reason}</td>
        `;
        tbody.appendChild(row);
    });
}

// Mark a single invoice as paid
function markSingleInvoiceAsPaid(invoiceId) {
    if (!confirm('Are you sure you want to mark this invoice as paid?')) {
        return;
    }
    
    const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices') || '[]');
    const updatedInvoices = invoices.map(invoice => {
        if (invoice.invoiceId == invoiceId) {
            return { 
                ...invoice, 
                status: 'Completed',
                invoiceId: invoice.invoiceId,
                customerName: invoice.customerName,
                customerPhone: invoice.customerPhone,
                date: invoice.date,
                items: invoice.items || [],
                total: invoice.total || 0
            };
        }
        return invoice;
    });
    
    try {
        localStorage.setItem(STORAGE_PREFIX + 'invoices', JSON.stringify(updatedInvoices));
        
        // Refresh the invoices list to show the updated status
        const currentFilter = document.querySelector('.invoice-filters button.active')?.dataset.filter || 'all';
        showInvoices(currentFilter);
        
        // Also update the customer list to reflect the change in pending amount
        displayCustomers();
        
        // Update dashboard safely
        try {
            updateDashboard();
        } catch (e) {
            console.warn('Could not update dashboard:', e);
        }
        
        alert('Invoice marked as paid successfully.');
    } catch (error) {
        console.error('Error updating invoice:', error);
        alert('An error occurred while updating the invoice. Please check the console for details.');
    }
}

// Generate invoice as an image
async function generateInvoiceImage(invoice) {
    const formattedDate = invoice.date;
    const paymentMethod = invoice.paymentMethod || 'Cash';
    const paymentMethodDisplay = paymentMethod.charAt(0).toUpperCase() + paymentMethod.slice(1).toLowerCase();
    const isDuplicate = false; // For shared invoices, we don't need the duplicate watermark

    // Create invoice HTML
    const invoiceDiv = document.createElement('div');
    invoiceDiv.style.width = '210mm';
    invoiceDiv.style.minHeight = '297mm'; // A4 height
    invoiceDiv.style.padding = '20px';
    invoiceDiv.style.backgroundColor = 'white';
    invoiceDiv.style.boxSizing = 'border-box';
    invoiceDiv.style.margin = '0 auto';
    invoiceDiv.style.fontSize = '14px';
    invoiceDiv.style.fontFamily = 'Arial, sans-serif';
    invoiceDiv.style.color = '#000';
    invoiceDiv.style.position = 'relative';
    
    invoiceDiv.innerHTML = `
        <style>
            @page { size: A4; margin: 15mm; }
            body { 
                margin: 0;
                padding: 20px;
                font-family: Arial, sans-serif;
                color: #000;
                font-size: 14px;
            }
            .header {
                text-align: center;
                margin-bottom: 20px;
            }
            .cash-memo {
                font-size: 20px;
                font-weight: bold;
                margin-bottom: 10px;
            }
            .company-name {
                font-size: 28px;
                font-weight: bold;
                margin: 10px 0;
            }
            .contact-info {
                font-size: 14px;
                margin: 5px 0;
            }
            .invoice-details {
                margin: 20px 0;
                font-size: 14px;
            }
            .invoice-details > div {
                margin: 5px 0;
            }
            table {
                width: 100%;
                border-collapse: collapse;
                margin: 20px 0;
            }
            th, td {
                border: 1px solid #000;
                padding: 10px;
                text-align: left;
            }
            th {
                background-color: #fff;
                font-size: 15px;
            }
            td {
                font-size: 14px;
            }
            td:first-child {
                width: 35%;
            }
            .total-amount {
                text-align: right;
                margin: 20px 0;
                font-size: 16px;
                font-weight: bold;
            }
            .footer {
                margin-top: 40px;
                text-align: center;
                font-size: 13px;
            }
            .contact-footer {
                margin-top: 10px;
                text-align: center;
                font-size: 13px;
            }
            .watermark {
                position: fixed;
                top: 50%;
                left: 50%;
                transform: translate(-50%, -50%) rotate(-45deg);
                font-size: 100px;
                opacity: 0.1;
                pointer-events: none;
                z-index: -1;
            }
            @media print {
                body { margin: 0; }
                button { display: none; }
            }
        </style>
        
        ${isDuplicate ? '<div class="watermark">DUPLICATE</div>' : ''}
        
        <div class="header">
            <div class="cash-memo">CASH MEMO / BILL</div>
            <div class="cash-memo">Rough Estimate</div>
        </div>
        
        <div class="invoice-details">
            <div><strong>Invoice #${invoice.invoiceId}</strong></div>
            <div><strong>Customer Name:</strong> ${invoice.customerName}</div>
            <div><strong>Phone:</strong> ${invoice.customerPhone || 'N/A'}</div>
            <div><strong>Date:</strong> ${formattedDate}</div>
            <div><strong>Payment Method:</strong> ${paymentMethodDisplay}</div>
        </div>

        <table>
            <thead>
                <tr>
                    <th>Item</th>
                    <th>Brand</th>
                    <th>Quantity</th>
                    <th>Unit</th>
                    <th>Price</th>
                    <th>Total</th>
                </tr>
            </thead>
            <tbody>
                ${invoice.items.map((item) => `
                    <tr>
                        <td>${item.colorCode ? `${item.name} (${item.colorCode})` : item.name}</td>
                        <td>${item.brand || '-'}</td>
                        <td>${item.quantity}</td>
                        <td>${item.unit}</td>
                        <td>₹${item.price}</td>
                        <td>₹${(item.quantity * item.price).toFixed(2)}</td>
                    </tr>
                `).join('')}
            </tbody>
        </table>

        <div style="margin-top: 20px; text-align: right; font-size: 14px; font-weight: bold;">
            <div style="padding: 10px; background-color: #f9f9f9; border: 1px solid #000; margin-bottom: 5px;">
                <strong>Total Amount:</strong> ₹${invoice.total.toFixed(2)}
            </div>
            ${invoice.advance > 0 ? `
                <div style="padding: 10px; background-color: #f0f8ff; border: 1px solid #000; margin-bottom: 5px; color: #0066cc;">
                    <strong>Advance Paid:</strong> ₹${invoice.advance.toFixed(2)}
                </div>
                <div style="padding: 10px; background-color: #f0fff0; border: 1px solid #000; margin-bottom: 5px; color: #008000;">
                    <strong>Balance Amount:</strong> ₹${(invoice.total - invoice.advance).toFixed(2)}
                </div>
            ` : ''}
        </div>

        <div class="footer">
            Thank you for shopping!
        </div>
        <div class="contact-footer">
            For any queries, please contact us at +91 9368333309
        </div>
    `;

    // Add to document temporarily
    document.body.appendChild(invoiceDiv);

    try {
        // Convert invoice to image using html2canvas
        const canvas = await html2canvas(invoiceDiv, {
            scale: 2,
            backgroundColor: '#ffffff',
            logging: false
        });

        // Remove temporary div
        document.body.removeChild(invoiceDiv);
        
        // Return the data URL
        return canvas.toDataURL('image/png');
    } catch (error) {
        console.error('Error generating invoice image:', error);
        document.body.removeChild(invoiceDiv);
        return null;
    }
}

// Share invoice via WhatsApp
async function shareOnWhatsApp(invoice) {
    try {
        // Show loading indicator
        const loadingIndicator = document.createElement('div');
        loadingIndicator.style.position = 'fixed';
        loadingIndicator.style.top = '50%';
        loadingIndicator.style.left = '50%';
        loadingIndicator.style.transform = 'translate(-50%, -50%)';
        loadingIndicator.style.backgroundColor = 'rgba(0,0,0,0.8)';
        loadingIndicator.style.color= 'white';
        loadingIndicator.style.padding = '15px 25px';
        loadingIndicator.style.borderRadius = '5px';
        loadingIndicator.style.zIndex = '10000';
        loadingIndicator.textContent = 'Generating invoice...';
        document.body.appendChild(loadingIndicator);

        // Generate invoice image
        const dataUrl = await generateInvoiceImage(invoice);
        
        // Remove loading indicator
        document.body.removeChild(loadingIndicator);
        
        if (!dataUrl) {
            throw new Error('Failed to generate invoice image');
        }

        // Create a temporary link to download the image
        const tempLink = document.createElement('a');
        tempLink.href = dataUrl;
        const fileName = `Invoice_${invoice.invoiceId}.png`;
        tempLink.download = fileName;
        document.body.appendChild(tempLink);
        
        // Trigger download
        tempLink.click();
        
        // Remove temporary link
        document.body.removeChild(tempLink);

        // Wait a moment for the download to start
        await new Promise(resolve => setTimeout(resolve, 1000));

        // Format the message
        const formattedDate = invoice.date;
        const text = `*Invoice #${invoice.invoiceId}*\n*Customer:* ${invoice.customerName}\n*Amount:* ₹${invoice.total}\n*Date:* ${formattedDate}\n\nThank you for shopping with Bhavya Paints!`;
        
        // Create WhatsApp share URL
        let whatsappUrl = `https://wa.me/`;
        
        // If phone number is available, use it, otherwise just open WhatsApp
        if (invoice.customerPhone) {
            whatsappUrl += `${invoice.customerPhone}?text=${encodeURIComponent(text)}`;
        } else {
            whatsappUrl += `?text=${encodeURIComponent(text)}`;
        }
        
        // Open WhatsApp
        window.open(whatsappUrl, '_blank');
    } catch (error) {
        console.error('Error sharing invoice:', error);
        alert('Error sharing invoice. Please try again.');
    }
}

// Share invoice with sharing options
async function shareInvoice(invoice, event = null) {
    try {
        // Close any open dropdown menus
        document.querySelectorAll('.dropdown-menu.show').forEach(menu => {
            menu.classList.remove('show');
        });
        
        // If invoice is a string, parse it back to an object
        const invoiceObj = typeof invoice === 'string' ? JSON.parse(invoice) : invoice;
        
        // Create share options dialog
        const shareDialog = document.createElement('div');
        shareDialog.style.position = 'fixed';
        shareDialog.style.top = '0';
        shareDialog.style.left = '0';
        shareDialog.style.width = '100%';
        shareDialog.style.height = '100%';
        shareDialog.style.backgroundColor = 'rgba(0,0,0,0.7)';
        shareDialog.style.display = 'flex';
        shareDialog.style.justifyContent = 'center';
        shareDialog.style.alignItems = 'center';
        shareDialog.style.zIndex = '10000';
        
        // Create share options content
        shareDialog.innerHTML = `
            <div style="background: white; padding: 20px; border-radius: 10px; width: 80%; max-width: 400px;">
                <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 20px;">
                    <h3 style="margin: 0;">Share Invoice</h3>
                    <button id="closeShareDialog" style="background: none; border: none; font-size: 20px; cursor: pointer;">&times;</button>
                </div>
                <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 15px;">
                    <button id="shareWhatsApp" style="background: #25D366; color: white; border: none; padding: 15px; border-radius: 5px; cursor: pointer; display: flex; flex-direction: column; align-items: center; justify-content: center; height: 100px;">
                        <i class="fab fa-whatsapp" style="font-size: 30px; margin-bottom: 10px;"></i>
                        <span>WhatsApp</span>
                    </button>
                    <button id="downloadInvoice" style="background: #4CAF50; color: white; border: none; padding: 15px; border-radius: 5px; cursor: pointer; display: flex; flex-direction: column; align-items: center; justify-content: center; height: 100px;">
                        <i class="fas fa-download" style="font-size: 30px; margin-bottom: 10px;"></i>
                        <span>Download</span>
                    </button>
                    <button id="printInvoice" style="background: #2196F3; color: white; border: none; padding: 15px; border-radius: 5px; cursor: pointer; display: flex; flex-direction: column; align-items: center; justify-content: center; height: 100px;">
                        <i class="fas fa-print" style="font-size: 30px; margin-bottom: 10px;"></i>
                        <span>Print</span>
                    </button>
                    <button id="copyInvoiceLink" style="background: #9C27B0; color: white; border: none; padding: 15px; border-radius: 5px; cursor: pointer; display: flex; flex-direction: column; align-items: center; justify-content: center; height: 100px;">
                        <i class="fas fa-link" style="font-size: 30px; margin-bottom: 10px;"></i>
                        <span>Copy Link</span>
                    </button>
                </div>
            </div>
        `;
        
        // Add to document
        document.body.appendChild(shareDialog);
        
        // Add event listeners
        document.getElementById('closeShareDialog').addEventListener('click', () => {
            document.body.removeChild(shareDialog);
        });
        
        document.getElementById('shareWhatsApp').addEventListener('click', () => {
            shareOnWhatsApp(invoiceObj);
            document.body.removeChild(shareDialog);
        });
        
        document.getElementById('downloadInvoice').addEventListener('click', () => {
            downloadInvoiceAsImage(invoiceObj);
            document.body.removeChild(shareDialog);
        });
        
        // Add print button handler
        document.getElementById('printInvoice').addEventListener('click', () => {
            printInvoice(invoiceObj);
            document.body.removeChild(shareDialog);
        });
        
        // Add copy link handler
        document.getElementById('copyInvoiceLink').addEventListener('click', () => {
            copyInvoiceLink(invoiceObj);
            document.body.removeChild(shareDialog);
        });
        
        // Close on outside click
        shareDialog.addEventListener('click', (e) => {
            if (e.target === shareDialog) {
                document.body.removeChild(shareDialog);
            }
        });
        
    } catch (error) {
        console.error('Error showing share options:', error);
        // Fallback to just WhatsApp sharing
        shareOnWhatsApp(invoice.invoiceId || invoice.id);
    }
}

// Download invoice as image
async function downloadInvoiceAsImage(invoice) {
    try {
        const dataUrl = await generateInvoiceImage(invoice);
        if (!dataUrl) {
            throw new Error('Failed to generate invoice image');
        }
        
        const tempLink = document.createElement('a');
        tempLink.href = dataUrl;
        tempLink.download = `Invoice_${invoice.invoiceId || invoice.id}.png`;
        document.body.appendChild(tempLink);
        tempLink.click();
        document.body.removeChild(tempLink);
    } catch (error) {
        console.error('Error downloading invoice:', error);
        alert('Error downloading invoice. Please try again.');
    }
}

// Download invoice as PDF
async function downloadInvoiceAsPDF(invoiceId) {
    try {
        const invoices = JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'invoices') || '[]');
        const invoice = invoices.find(inv => inv.invoiceId === invoiceId || inv.id === invoiceId);
        
        if (!invoice) {
            throw new Error('Invoice not found');
        }
        
        // Create a temporary container for the invoice
        const tempContainer = document.createElement('div');
        tempContainer.className = 'invoice-pdf-container';
        tempContainer.style.width = '210mm';
        tempContainer.style.padding = '20px';
        tempContainer.style.margin = '0 auto';
        tempContainer.style.backgroundColor = '#fff';
        
        // Generate the invoice HTML
        tempContainer.innerHTML = generateInvoiceHTML(invoice);
        
        // Add to document for rendering
        document.body.appendChild(tempContainer);
        
        // Use html2pdf to generate PDF
        const opt = {
            margin: 10,
            filename: `Invoice_${invoice.invoiceNumber || invoice.invoiceId || 'invoice'}.pdf`,
            image: { type: 'jpeg', quality: 0.98 },
            html2canvas: { 
                scale: 2,
                useCORS: true,
                logging: true,
                letterRendering: true
            },
            jsPDF: { 
                unit: 'mm', 
                format: 'a4', 
                orientation: 'portrait' 
            }
        };
        
        // Generate PDF
        await html2pdf().set(opt).from(tempContainer).save();
        
        // Clean up
        document.body.removeChild(tempContainer);
        
    } catch (error) {
        console.error('Error generating PDF:', error);
        alert('Failed to generate PDF. Please try again.');
    }
}

// Copy invoice details to clipboard
function copyInvoiceLink(invoice) {
    try {
        const text = `Invoice #${invoice.invoiceId || invoice.id}
Customer: ${invoice.customerName || 'N/A'}
Amount: ₹${invoice.totalAmount || '0.00'}
Date: ${new Date(invoice.date).toLocaleDateString()}`;
        
        navigator.clipboard.writeText(text).then(() => {
            showNotification('Invoice details copied to clipboard!', 'success');
        }).catch(err => {
            console.error('Failed to copy text: ', err);
            showNotification('Failed to copy invoice details', 'error');
        });
    } catch (error) {
        console.error('Error copying invoice link:', error);
        showNotification('Error copying invoice details', 'error');
    }
}

// Filter customers based on search term
function filterCustomers(searchTerm) {
    const customerSelect = document.getElementById('customerSelect');
    const customers = getCustomers();
    
    // Clear existing options except the first one
    while (customerSelect.options.length > 0) {
        customerSelect.remove(0);
    }
    
    // Add the default option
    const defaultOption = document.createElement('option');
    defaultOption.value = '';
    defaultOption.textContent = '-- Select Customer --';
    customerSelect.appendChild(defaultOption);
    
    if (!searchTerm) {
        // If no search term, show all customers
        updateCustomerDropdown();
        return;
    }
    
    // Filter customers based on search term (name or phone)
    const searchLower = searchTerm.toLowerCase();
    const filteredCustomers = customers.filter(customer => 
        (customer.name && customer.name.toLowerCase().includes(searchLower)) ||
        (customer.phone && customer.phone.includes(searchTerm))
    );
    
    // Add filtered customers to dropdown
    filteredCustomers.forEach(customer => {
        const option = document.createElement('option');
        option.value = customer.id;
        option.textContent = `${customer.name} (${customer.phone})`;
        option.setAttribute('data-name', customer.name || '');
        option.setAttribute('data-phone', customer.phone || '');
        option.setAttribute('data-address', customer.address || '');
        customerSelect.appendChild(option);
    });
}

// Toggle customer dropdown
function toggleCustomerDropdown() {
    const dropdown = document.getElementById('customerDropdown');
    const arrow = document.querySelector('.search-dropdown-arrow');
    
    if (dropdown.classList.contains('show')) {
        dropdown.classList.remove('show');
        arrow.style.transform = 'translateY(-50%)';
    } else {
        dropdown.classList.add('show');
        arrow.style.transform = 'translateY(-50%) rotate(180deg)';
        // Focus the search input when dropdown opens
        document.getElementById('customerSearchInput').focus();
        // Populate the list if empty
        if (document.getElementById('customerList').children.length === 0) {
            populateCustomerList('');
        }
    }
}

// Close dropdown when clicking outside
document.addEventListener('click', function(event) {
    const dropdown = document.getElementById('customerDropdown');
    const searchInput = document.querySelector('.search-input-wrapper');
    
    if (!searchInput.contains(event.target) && !dropdown.contains(event.target)) {
        dropdown.classList.remove('show');
        document.querySelector('.search-dropdown-arrow').style.transform = 'translateY(-50%)';
    }
});

// Filter customer list based on search input
function filterCustomerList(searchTerm) {
    populateCustomerList(searchTerm);
}

// Populate customer list in the dropdown
function populateCustomerList(searchTerm = '') {
    const customerList = document.getElementById('customerList');
    const customers = getCustomers();
    const searchLower = searchTerm.toLowerCase();
    
    // Filter customers based on search term (name or phone)
    const filteredCustomers = searchTerm 
        ? customers.filter(customer => 
            (customer.name && customer.name.toLowerCase().includes(searchLower)) ||
            (customer.phone && customer.phone.includes(searchTerm))
          )
        : customers;
    
    // Clear existing list
    customerList.innerHTML = '';
    
    if (filteredCustomers.length === 0) {
        const noResults = document.createElement('div');
        noResults.className = 'customer-option';
        noResults.textContent = 'No customers found';
        customerList.appendChild(noResults);
        return;
    }
    
    // Add customers to the list
    filteredCustomers.forEach(customer => {
        const option = document.createElement('div');
        option.className = 'customer-option';
        option.dataset.id = customer.id;
        
        const name = document.createElement('span');
        name.textContent = customer.name || 'Unnamed Customer';
        
        const phone = document.createElement('span');
        phone.className = 'phone';
        phone.textContent = customer.phone || 'No Phone';
        
        option.appendChild(name);
        option.appendChild(phone);
        
        option.addEventListener('click', function() {
            selectCustomer(customer);
        });
        
        customerList.appendChild(option);
    });
}

// Handle customer selection
function selectCustomer(customer) {
    // Update the hidden select element
    const customerSelect = document.getElementById('customerSelect');
    customerSelect.value = customer.id;
    
    // Update the search input display
    document.getElementById('customerSearch').value = customer.name || '';
    
    // Close the dropdown
    document.getElementById('customerDropdown').classList.remove('show');
    document.querySelector('.search-dropdown-arrow').style.transform = 'translateY(-50%)';
    
    // Fill customer details
    fillCustomerDetails();
}

// Initialize customer dropdown when the page loads
document.addEventListener('DOMContentLoaded', function() {
    updateCustomerDropdown();
});

// Generate HTML for invoice with customizable layout
function generateInvoiceHTML(invoice) {
    if (!invoice) return '';
    
    // Format date
    const invoiceDate = new Date(invoice.date || new Date());
    const formattedDate = invoiceDate.toLocaleDateString('en-IN', {
        year: 'numeric',
        month: 'long',
        day: 'numeric'
    });
    
    // Calculate totals if not already present
    const subtotal = invoice.subtotal || (invoice.items || []).reduce((sum, item) => 
        sum + ((item.price || 0) * (item.quantity || 0)), 0);
    const gstAmount = invoice.gstAmount || (invoice.gstNumber ? (subtotal * 0.18) : 0);
    const totalAmount = invoice.totalAmount || (subtotal + gstAmount);
    
    // Generate items HTML with better formatting
    const itemsHtml = (invoice.items || []).map((item, index) => `
        <tr class="item-row">
            <td class="text-center">${index + 1}</td>
            <td class="item-name">${item.name || 'Item'}</td>
            <td class="item-brand">${item.brand || '-'}</td>
            <td class="text-center">${item.quantity || 0} ${item.unit || 'pcs'}</td>
            <td class="text-right">₹${(item.price || 0).toFixed(2)}</td>
            <td class="text-right">₹${((item.price || 0) * (item.quantity || 0)).toFixed(2)}</td>
        </tr>
    `).join('');
    
    // Generate payment summary if available
    let paymentSummary = '';
    if (invoice.payments && invoice.payments.length > 0) {
        paymentSummary = `
            <div class="payment-summary">
                <h3>Payment Summary</h3>
                <div class="payment-list">
                    ${invoice.payments.map((payment, idx) => `
                        <div class="payment-item">
                            <span>Payment ${idx + 1}:</span>
                            <span>₹${payment.amount.toFixed(2)}</span>
                            <span class="payment-date">${new Date(payment.date).toLocaleDateString()}</span>
                        </div>
                    `).join('')}
                    <div class="payment-total">
                        <span>Total Paid:</span>
                        <span>₹${invoice.payments.reduce((sum, p) => sum + p.amount, 0).toFixed(2)}</span>
                    </div>
                    <div class="payment-balance">
                        <span>Balance Due:</span>
                        <span>₹${Math.max(0, totalAmount - invoice.payments.reduce((sum, p) => sum + p.amount, 0)).toFixed(2)}</span>
                    </div>
                </div>
            </div>
        `;
    }
    
    // Return complete HTML with improved layout
    return `
        <div class="invoice-container">
            <div class="invoice-header">
                <div class="company-info">
                    <h1>BHAVYA PAINTS</h1>
                    <p class="company-address">123 Paint Street, City, State - 123456</p>
                    <p class="company-details">
                        <span>GST: 22AAAAA0000A1Z5</span>
                        <span class="divider">|</span>
                        <span>Phone: +91 1234567890</span>
                        <span class="divider">|</span>
                        <span>Email: info@bhavyapaints.com</span>
                    </p>
                </div>
                <div class="invoice-info">
                    <h2>TAX INVOICE</h2>
                    <div class="invoice-meta">
                        <div class="meta-row">
                            <span class="meta-label">Invoice #:</span>
                            <span class="meta-value">${invoice.invoiceNumber || invoice.invoiceId || 'N/A'}</span>
                        </div>
                        <div class="meta-row">
                            <span class="meta-label">Date:</span>
                            <span class="meta-value">${formattedDate}</span>
                        </div>
                    </div>
                </div>
            </div>
            
            <div class="customer-info">
                <div class="customer-details">
                    <h3>Bill To:</h3>
                    <p class="customer-name">${invoice.customerName || 'Walk-in Customer'}</p>
                    ${invoice.customerAddress ? `<p class="customer-address">${invoice.customerAddress}</p>` : ''}
                    <div class="customer-contact">
                        ${invoice.customerPhone ? `<span class="contact-item"><i class="fas fa-phone"></i> ${invoice.customerPhone}</span>` : ''}
                        ${invoice.gstNumber ? `<span class="contact-item"><i class="fas fa-id-card"></i> GST: ${invoice.gstNumber}</span>` : ''}
                    </div>
                </div>
            </div>
            
            <div class="invoice-items-container">
                <table class="invoice-items">
                    <colgroup>
                        <col style="width: 5%;">
                        <col style="width: 35%;">
                        <col style="width: 20%;">
                        <col style="width: 10%;">
                        <col style="width: 15%;">
                        <col style="width: 15%;">
                    </colgroup>
                    <thead>
                        <tr>
                            <th class="text-center">#</th>
                            <th>Item Description</th>
                            <th>Brand</th>
                            <th class="text-center">Qty</th>
                            <th class="text-right">Rate (₹)</th>
                            <th class="text-right">Amount (₹)</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${itemsHtml || '<tr><td colspan="6" class="text-center">No items in this invoice</td></tr>'}
                    </tbody>
                    <tfoot>
                        <tr class="subtotal-row">
                            <td colspan="4" rowspan="3" class="terms-cell">
                                <div class="terms-container">
                                    <h4>Terms & Conditions:</h4>
                                    <ol class="terms-list">
                                        <li>Goods once sold will not be taken back.</li>
                                        <li>Payment to be made within 15 days from the invoice date.</li>
                                        <li>Subject to City Jurisdiction.</li>
                                        <li>Please quote the invoice number in all communications.</li>
                                    </ol>
                                </div>
                            </td>
                            <td class="text-right">Subtotal:</td>
                            <td class="text-right">₹${subtotal.toFixed(2)}</td>
                        </tr>
                        ${invoice.discount > 0 ? `
                        <tr class="discount-row">
                            <td class="text-right">Discount:</td>
                            <td class="text-right">-₹${invoice.discount.toFixed(2)}</td>
                        </tr>
                        ` : ''}
                        ${invoice.gstNumber ? `
                        <tr class="gst-row">
                            <td class="text-right">GST (18%):</td>
                            <td class="text-right">₹${gstAmount.toFixed(2)}</td>
                        </tr>
                        ` : ''}
                        <tr class="total-row">
                            <td class="text-right"><strong>Total:</strong></td>
                            <td class="text-right"><strong>₹${totalAmount.toFixed(2)}</strong></td>
                        </tr>
                    </tfoot>
                </table>
            </div>
            
            ${paymentSummary}
            
            <div class="invoice-footer">
                <div class="signature">
                    <div class="signature-line"></div>
                    <p>Authorized Signature</p>
                </div>
                <div class="thank-you">
                    <p>Thank you for your business!</p>
                    <p class="company-tagline">Your Trusted Paint Partner</p>
                </div>
            </div>
        </div>
        
        <style>
            /* Base Styles */
            body {
                font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
                line-height: 1.6;
                color: #333;
                margin: 0;
                padding: 0;
                background-color: #f9f9f9;
                -webkit-print-color-adjust: exact !important;
                print-color-adjust: exact !important;
            }
            
            /* Utility Classes */
            .text-center { text-align: center; }
            .text-right { text-align: right; }
            .text-left { text-align: left; }
            .divider {
                color: #999;
                margin: 0 8px;
            }
            
            /* Invoice Container */
            .invoice-container {
                max-width: 21cm;
                min-height: 29.7cm;
                margin: 0 auto;
                padding: 1.5cm;
                background: #fff;
                box-shadow: 0 0 20px rgba(0, 0, 0, 0.1);
                position: relative;
                box-sizing: border-box;
            }
            
            /* Header Styles */
            .invoice-header {
                display: flex;
                justify-content: space-between;
                margin-bottom: 20px;
                padding-bottom: 15px;
                border-bottom: 2px solid #eee;
            }
            
            .company-info h1 {
                margin: 0 0 5px 0;
                color: #2c3e50;
                font-size: 24px;
                font-weight: 700;
                letter-spacing: 0.5px;
            }
            
            .company-address {
                margin: 5px 0;
                color: #555;
                font-size: 14px;
            }
            
            .company-details {
                margin: 8px 0 0 0;
                font-size: 13px;
                color: #666;
            }
            
            .invoice-info {
                text-align: right;
            }
            
            .invoice-info h2 {
                margin: 0 0 10px 0;
                color: #2c3e50;
                font-size: 20px;
                font-weight: 600;
                text-transform: uppercase;
                letter-spacing: 1px;
            }
            
            .invoice-meta {
                text-align: right;
            }
            
            .meta-row {
                margin-bottom: 5px;
            }
            
            .meta-label {
                font-weight: 500;
                color: #555;
                margin-right: 5px;
            }
            
            .meta-value {
                font-weight: 600;
                color: #333;
            }
            
            /* Customer Info */
            .customer-info {
                margin-bottom: 25px;
                padding: 15px;
                background: #f8f9fa;
                border-radius: 5px;
                border-left: 4px solid #3498db;
            }
            
            .customer-details h3 {
                margin: 0 0 8px 0;
                color: #2c3e50;
                font-size: 16px;
                text-transform: uppercase;
                letter-spacing: 0.5px;
            }
            
            .customer-name {
                font-size: 16px;
                font-weight: 600;
                margin: 0 0 5px 0;
                color: #2c3e50;
            }
            
            .customer-address {
                margin: 5px 0;
                color: #555;
                font-size: 14px;
                line-height: 1.4;
            }
            
            .customer-contact {
                margin-top: 10px;
                display: flex;
                flex-wrap: wrap;
                gap: 15px;
            }
            
            .contact-item {
                display: flex;
                align-items: center;
                font-size: 13px;
                color: #555;
            }
            
            .contact-item i {
                margin-right: 5px;
                color: #3498db;
                font-size: 12px;
            }
            
            /* Invoice Items Table */
            .invoice-items-container {
                margin-bottom: 25px;
                overflow-x: auto;
            }
            
            .invoice-items {
                width: 100%;
                border-collapse: collapse;
                margin-bottom: 15px;
                table-layout: fixed;
            }
            
            .invoice-items th {
                background-color: #f2f4f7;
                color: #2c3e50;
                font-weight: 600;
                text-transform: uppercase;
                font-size: 12px;
                letter-spacing: 0.5px;
                padding: 10px 8px;
                border: 1px solid #e0e3e7;
                text-align: left;
            }
            
            .invoice-items td {
                padding: 10px 8px;
                border: 1px solid #e9ecef;
                vertical-align: top;
                font-size: 13px;
                line-height: 1.4;
            }
            
            .item-name {
                font-weight: 500;
                color: #2c3e50;
            }
            
            .item-brand {
                color: #555;
                font-size: 12.5px;
            }
            
            .item-row:hover {
                background-color: #f8fafc;
            }
            
            /* Table Footer */
            .invoice-items tfoot td {
                font-weight: 500;
                background-color: #f8f9fa;
                border-top: 2px solid #dee2e6;
            }
            
            .terms-cell {
                vertical-align: top;
                padding: 15px !important;
            }
            
            .terms-container {
                padding-right: 10px;
            }
            
            .terms-container h4 {
                margin: 0 0 8px 0;
                font-size: 13px;
                color: #2c3e50;
            }
            
            .terms-list {
                margin: 0;
                padding-left: 18px;
                font-size: 12px;
                color: #555;
                line-height: 1.5;
            }
            
            .terms-list li {
                margin-bottom: 3px;
            }
            
            .subtotal-row td {
                border-bottom: none !important;
            }
            
            .gst-row td {
                border-top: none !important;
                border-bottom: none !important;
            }
            
            .total-row td {
                border-top: 2px solid #dee2e6 !important;
                font-size: 14px;
                font-weight: 600;
                color: #2c3e50;
            }
            
            /* Payment Summary */
            .payment-summary {
                margin: 25px 0;
                padding: 15px;
                background: #f8fbfe;
                border: 1px solid #d0e3ff;
                border-radius: 5px;
            }
            
            .payment-summary h3 {
                margin: 0 0 15px 0;
                color: #2c3e50;
                font-size: 16px;
                font-weight: 600;
                padding-bottom: 8px;
                border-bottom: 1px solid #e0ecff;
            }
            
            .payment-list {
                display: flex;
                flex-direction: column;
                gap: 10px;
            }
            
            .payment-item {
                display: flex;
                justify-content: space-between;
                font-size: 13px;
                color: #444;
                padding: 5px 0;
                border-bottom: 1px dashed #e0e0e0;
            }
            
            .payment-date {
                color: #777;
                font-size: 12px;
            }
            
            .payment-total, .payment-balance {
                display: flex;
                justify-content: space-between;
                font-weight: 600;
                margin-top: 8px;
                padding-top: 8px;
                border-top: 1px solid #e0e0e0;
            }
            
            .payment-balance {
                color: #e74c3c;
                font-size: 14px;
                margin-top: 12px;
                padding-top: 10px;
                border-top: 1px solid #ffdbd8;
            }
            
            /* Footer */
            .invoice-footer {
                display: flex;
                justify-content: space-between;
                margin-top: 40px;
                padding-top: 20px;
                border-top: 1px solid #eee;
            }
            
            .signature {
                text-align: center;
                width: 200px;
            }
            
            .signature-line {
                height: 1px;
                background-color: #333;
                margin: 0 auto 10px;
                width: 80%;
            }
            
            .signature p {
                margin: 0;
                font-size: 13px;
                color: #555;
            }
            
            .thank-you {
                text-align: right;
            }
            
            .thank-you p {
                margin: 0 0 5px 0;
                font-size: 14px;
                color: #555;
                font-style: italic;
            }
            
            .company-tagline {
                font-weight: 500;
                color: #3498db !important;
                font-style: normal !important;
            }
            
            /* Print Styles */
            @media print {
                body {
                    background: none;
                    -webkit-print-color-adjust: exact;
                    print-color-adjust: exact;
                }
                
                .invoice-container {
                    width: 100%;
                    max-width: 100%;
                    padding: 1cm;
                    margin: 0;
                    box-shadow: none;
                    border: none;
                }
                
                .no-print {
                    display: none !important;
                }
                
                .page-break {
                    page-break-before: always;
                }
                
                @page {
                    size: A4;
                    margin: 1cm;
                }
            }
            
            /* Responsive Adjustments */
            @media (max-width: 768px) {
                .invoice-header {
                    flex-direction: column;
                    gap: 15px;
                }
                
                .invoice-info {
                    text-align: left;
                }
                
                .customer-contact {
                    flex-direction: column;
                    gap: 5px;
                }
                
                .invoice-footer {
                    flex-direction: column;
                    gap: 20px;
                }
                
                .signature {
                    margin: 0 auto;
                }
                
                .thank-you {
                    text-align: center;
                }
            }
        </style>
    `;
}
// Add to script.js if not already present
if (typeof STORAGE_PREFIX === 'undefined') {
    const STORAGE_PREFIX = 'bhavyaPaints_';
}

// =========================
// Suppliers & Purchases Module (merged from suppliers.js)
// =========================

// State
let currentPurchaseItems = window.currentPurchaseItems || [];
let outsideClickHandlerBound = window.outsideClickHandlerBound || false;

// Utils (module-local)
function todayISO() {
  const d = new Date();
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  return `${yyyy}-${mm}-${dd}`; // for input[type=date]
}

function formatINDateFromISO(iso) {
  if (!iso) return new Date().toLocaleDateString('en-IN', { day: '2-digit', month: '2-digit', year: 'numeric' });
  const [y, m, d] = iso.split('-');
  return `${d}/${m}/${y}`;
}

function parseNumber(val, fallback = 0) {
  const n = parseFloat(val);
  return isNaN(n) ? fallback : n;
}

// Ensure required storage keys exist for suppliers module
(function initSuppliersStorage() {
  try {
    if (!localStorage.getItem(STORAGE_PREFIX + 'stock')) localStorage.setItem(STORAGE_PREFIX + 'stock', JSON.stringify([]));
    if (!localStorage.getItem(STORAGE_PREFIX + 'suppliers')) localStorage.setItem(STORAGE_PREFIX + 'suppliers', JSON.stringify([]));
    if (!localStorage.getItem(STORAGE_PREFIX + 'purchases')) localStorage.setItem(STORAGE_PREFIX + 'purchases', JSON.stringify([]));
  } catch (e) { /* ignore */ }
})();

// Suppliers
function getSuppliers() { return JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'suppliers') || '[]'); }
function setSuppliers(arr) { localStorage.setItem(STORAGE_PREFIX + 'suppliers', JSON.stringify(arr)); }

function addSupplier() {
  const name = document.getElementById('supplierName').value.trim();
  const phone = document.getElementById('supplierPhone').value.trim();
  const gst = (document.getElementById('supplierGST')?.value || '').trim();
  if (!name || !phone) { alert('Please enter supplier name and phone number'); return; }
  const suppliers = getSuppliers();
  if (suppliers.some(s => s.phone === phone)) { alert('A supplier with this phone already exists'); return; }
  suppliers.push({ id: phone, name, phone, gst, createdAt: new Date().toISOString() });
  setSuppliers(suppliers);
  resetSupplierForm();
  renderSuppliers();
  populateSupplierDropdowns();
}

function resetSupplierForm() {
  const n = document.getElementById('supplierName'); if (n) n.value = '';
  const p = document.getElementById('supplierPhone'); if (p) p.value = '';
  const g = document.getElementById('supplierGST'); if (g) g.value = '';
}

function deleteSupplier(phone) {
  if (!confirm('Delete this supplier?')) return;
  const suppliers = getSuppliers().filter(s => s.phone !== phone);
  setSuppliers(suppliers);
  renderSuppliers();
  populateSupplierDropdowns();
}

function renderSuppliers(filter = '') {
  const tbody = document.getElementById('supplierTable');
  if (!tbody) return;
  const q = (filter || document.getElementById('supplierSearch')?.value || '').toLowerCase();
  const suppliers = getSuppliers().filter(s => !q || s.name.toLowerCase().includes(q) || s.phone.toLowerCase().includes(q));
  tbody.innerHTML = '';
  if (suppliers.length === 0) {
    const tr = document.createElement('tr');
    tr.innerHTML = '<td colspan="3" class="muted">No suppliers found</td>';
    tbody.appendChild(tr);
    return;
  }
  suppliers.forEach(s => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${s.name}</td>
      <td>${s.phone}</td>
      <td>${s.gst || '-'}</td>
      <td class="nowrap">
        <button class="danger" onclick="deleteSupplier('${s.phone}')"><i class="fas fa-trash"></i></button>
      </td>
    `;
    tbody.appendChild(tr);
  });
}

function populateSupplierDropdowns() {
  const suppliers = getSuppliers();
  const purchaseSupplier = document.getElementById('purchaseSupplier');
  const historySupplier = document.getElementById('historySupplier');
  if (purchaseSupplier) {
    purchaseSupplier.innerHTML = '<option value="">-- Select Supplier --</option>' + suppliers.map(s => `<option value="${s.id}">${s.name} (${s.phone})</option>`).join('');
  }
  if (historySupplier) {
    historySupplier.innerHTML = '<option value="">All Suppliers</option>' + suppliers.map(s => `<option value="${s.id}">${s.name} (${s.phone})</option>`).join('');
  }
}

// Stock selection (custom dropdown with search)
function getStock() { return JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'stock') || '[]'); }
function setStock(arr) { localStorage.setItem(STORAGE_PREFIX + 'stock', JSON.stringify(arr)); }

function updateSupplierItemOptions() {
  const optionsContainer = document.getElementById('supplierItemOptions');
  const wrapper = document.getElementById('supplierItemSelect');
  if (!optionsContainer || !wrapper) return;
  const stock = getStock();
  optionsContainer.setAttribute('data-items', JSON.stringify(stock));
  optionsContainer.innerHTML = '';
  stock.forEach((item, index) => {
    const isOut = (parseNumber(item.stock, 0) <= 0);
    const displayName = item.brand ? `${item.name} (${item.brand})` : item.name;
    const stockStatus = isOut ? '(Out of Stock)' : `(In Stock: ${item.stock} ${item.unit || 'pcs'})`;
    const div = document.createElement('div');
    div.className = `select-option ${isOut ? 'out-of-stock' : ''}`;
    div.textContent = `${displayName} - ₹${item.price ?? 0} ${stockStatus}`;
    div.addEventListener('click', () => selectSupplierItem(index, div.textContent));
    optionsContainer.appendChild(div);
  });
}

function toggleSupplierItemDropdown() {
  const dropdown = document.querySelector('#supplierItemSelect .select-items');
  if (!dropdown) return;
  dropdown.classList.toggle('hidden');
  if (!dropdown.classList.contains('hidden')) {
    if (!outsideClickHandlerBound) {
      setTimeout(() => { document.addEventListener('click', closeSupplierItemDropdownOutside); outsideClickHandlerBound = true; }, 0);
    }
    const searchInput = document.getElementById('supplierItemSearch');
    if (searchInput) searchInput.focus();
  } else {
    if (outsideClickHandlerBound) {
      document.removeEventListener('click', closeSupplierItemDropdownOutside);
      outsideClickHandlerBound = false;
    }
  }
}

function closeSupplierItemDropdownOutside(e) {
  const wrapper = document.getElementById('supplierItemSelect');
  const dropdown = document.querySelector('#supplierItemSelect .select-items');
  if (!wrapper || !dropdown) return;
  if (!wrapper.contains(e.target)) {
    dropdown.classList.add('hidden');
    document.removeEventListener('click', closeSupplierItemDropdownOutside);
    outsideClickHandlerBound = false;
  }
}

function filterSupplierItems() {
  const optionsContainer = document.getElementById('supplierItemOptions');
  const search = (document.getElementById('supplierItemSearch')?.value || '').toLowerCase();
  if (!optionsContainer) return;
  const items = JSON.parse(optionsContainer.getAttribute('data-items') || '[]');
  optionsContainer.innerHTML = '';
  items.forEach((item, index) => {
    const name = (item.name || '').toLowerCase();
    const brand = (item.brand || '').toLowerCase();
    if (search && !name.includes(search) && !brand.includes(search)) return;
    const isOut = (parseNumber(item.stock, 0) <= 0);
    const displayName = item.brand ? `${item.name} (${item.brand})` : item.name;
    const stockStatus = isOut ? '(Out of Stock)' : `(In Stock: ${item.stock} ${item.unit || 'pcs'})`;
    const div = document.createElement('div');
    div.className = `select-option ${isOut ? 'out-of-stock' : ''}`;
    div.textContent = `${displayName} - ₹${item.price ?? 0} ${stockStatus}`;
    div.addEventListener('click', () => selectSupplierItem(index, div.textContent));
    optionsContainer.appendChild(div);
  });
}

function selectSupplierItem(index, displayText) {
  const selected = document.querySelector('#supplierItemSelect .select-selected');
  const dropdown = document.querySelector('#supplierItemSelect .select-items');
  if (!selected || !dropdown) return;
  selected.textContent = displayText;
  selected.setAttribute('data-index', String(index));
  dropdown.classList.add('hidden');
  if (outsideClickHandlerBound) {
    document.removeEventListener('click', closeSupplierItemDropdownOutside);
    outsideClickHandlerBound = false;
  }
}

// Purchase building
function addItemToPurchase() {
  const selected = document.querySelector('#supplierItemSelect .select-selected');
  const qty = parseNumber(document.getElementById('itemQty').value, 0);
  const price = document.getElementById('itemPrice').value ? parseNumber(document.getElementById('itemPrice').value, 0) : null;
  if (!selected || !selected.getAttribute('data-index') || qty <= 0) { alert('Please select an item and enter a valid quantity'); return; }
  const stockIndex = parseInt(selected.getAttribute('data-index'), 10);
  const stock = getStock();
  const baseItem = stock[stockIndex];
  if (!baseItem) { alert('Selected item not found'); return; }
  const unitPrice = price !== null ? price : (parseNumber(baseItem.price, 0));
  const total = unitPrice * qty;
  currentPurchaseItems.push({ name: baseItem.name, brand: baseItem.brand, unit: baseItem.unit, quantity: qty, price: unitPrice, total });
  document.getElementById('itemQty').value = '';
  document.getElementById('itemPrice').value = '';
  selected.textContent = 'Select Item';
  selected.removeAttribute('data-index');
  renderPurchaseItems();
}

function removeItemFromPurchase(index) { currentPurchaseItems.splice(index, 1); renderPurchaseItems(); }

function renderPurchaseItems() {
  const tbody = document.getElementById('purchaseItems');
  const totalEl = document.getElementById('purchaseTotal');
  if (!tbody || !totalEl) return;
  tbody.innerHTML = '';
  let grand = 0;
  currentPurchaseItems.forEach((it, i) => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${it.name}</td>
      <td>${it.brand || '-'}</td>
      <td>${it.quantity}</td>
      <td>${it.unit || 'pcs'}</td>
      <td>₹${it.price.toFixed(2)}</td>
      <td>₹${it.total.toFixed(2)}</td>
      <td><button class="danger" onclick="removeItemFromPurchase(${i})"><i class="fas fa-times"></i></button></td>
    `;
    tbody.appendChild(tr);
    grand += it.total;
  });
  totalEl.textContent = grand.toFixed(2);
}

// Purchases persistence
function getPurchases() { return JSON.parse(localStorage.getItem(STORAGE_PREFIX + 'purchases') || '[]'); }
function setPurchases(arr) { localStorage.setItem(STORAGE_PREFIX + 'purchases', JSON.stringify(arr)); }

function savePurchase() {
  const invoiceNumber = document.getElementById('purchaseInvoiceNumber').value.trim();
  const dateISO = document.getElementById('purchaseDate').value;
  const supplierId = document.getElementById('purchaseSupplier').value;
  if (!invoiceNumber || !dateISO || !supplierId) { alert('Please fill Invoice #, Date and Supplier'); return; }
  if (currentPurchaseItems.length === 0) { alert('Please add at least one item to the purchase'); return; }
  const suppliers = getSuppliers();
  const supplier = suppliers.find(s => s.id === supplierId);
  const purchases = getPurchases();
  const stock = getStock();
  const purchase = {
    id: `P${Date.now()}`,
    invoiceNumber,
    date: formatINDateFromISO(dateISO),
    supplierId,
    supplierName: supplier ? supplier.name : '',
    supplierPhone: supplier ? (supplier.phone || '') : '',
    supplierGST: supplier ? (supplier.gst || '') : '',
    items: [...currentPurchaseItems],
    total: currentPurchaseItems.reduce((s, i) => s + i.total, 0),
    createdAt: new Date().toISOString()
  };
  currentPurchaseItems.forEach(pi => {
    const idx = stock.findIndex(x => x.name === pi.name && (x.brand || '') === (pi.brand || ''));
    if (idx !== -1) {
      stock[idx].stock = parseNumber(stock[idx].stock, 0) + parseNumber(pi.quantity, 0);
      stock[idx].lastUpdated = new Date().toLocaleDateString('en-IN', { day: '2-digit', month: '2-digit', year: 'numeric' });
    }
  });
  setPurchases([...purchases, purchase]);
  setStock(stock);
  clearPurchaseForm();
  renderPurchaseHistory();
  printPurchaseInvoice(purchase);
}

function printPurchaseInvoice(purchase) {
  try {
    const win = window.open('', '_blank', 'width=800,height=900');
    if (!win) { alert('Please allow popups to print the purchase invoice.'); return; }
    const styles = `
      <style>
        body { font-family: Arial, sans-serif; margin: 0; padding: 16px; }
        .header { text-align: center; margin-bottom: 10px; }
        .header h1 { margin: 0; font-size: 20px; }
        .meta { margin: 10px 0; }
        .meta div { margin: 3px 0; }
        table { width: 100%; border-collapse: collapse; margin-top: 10px; }
        th, td { border: 1px solid #ddd; padding: 8px; text-align: left; }
        th { background: #f5f5f5; }
        .total { text-align: right; margin-top: 10px; font-weight: bold; }
        .footer { margin-top: 20px; text-align: center; color: #666; font-size: 12px; }
        @media print { body { padding: 0; } }
      </style>`;
    const rows = purchase.items.map(it => `
      <tr>
        <td>${it.name}</td>
        <td>${it.brand || '-'}</td>
        <td>${it.quantity}</td>
        <td>${it.unit || 'pcs'}</td>
        <td>₹${Number(it.price).toFixed(2)}</td>
        <td>₹${Number(it.total).toFixed(2)}</td>
      </tr>`).join('');
    const html = `
      <html>
        <head>
          <title>Purchase Invoice - ${purchase.invoiceNumber}</title>
          ${styles}
        </head>
        <body>
          <div class="header">
            <h1>Purchase Invoice</h1>
            <div>Bhavya Paints</div>
          </div>
          <div class="meta">
            <div><strong>Invoice #:</strong> ${purchase.invoiceNumber}</div>
            <div><strong>Date:</strong> ${purchase.date}</div>
            <div><strong>Supplier:</strong> ${purchase.supplierName || purchase.supplierId}</div>
            ${purchase.supplierPhone ? `<div><strong>Supplier Phone:</strong> ${purchase.supplierPhone}</div>` : ''}
            ${purchase.supplierGST ? `<div><strong>Supplier GST:</strong> ${purchase.supplierGST}</div>` : ''}
          </div>
          <table>
            <thead>
              <tr>
                <th>Item</th>
                <th>Brand</th>
                <th>Qty</th>
                <th>Unit</th>
                <th>Price</th>
                <th>Total</th>
              </tr>
            </thead>
            <tbody>
              ${rows}
            </tbody>
          </table>
          <div class="total">Total Amount: ₹${Number(purchase.total).toFixed(2)}</div>
          <div class="footer">Thank you</div>
          <script>window.onload = function() { window.print(); }<\/script>
        </body>
      </html>`;
    win.document.open();
    win.document.write(html);
    win.document.close();
  } catch (e) {
    console.error('Error printing purchase invoice', e);
    alert('Purchase saved. Failed to open print dialog.');
  }
}

function clearPurchaseForm() {
  const inv = document.getElementById('purchaseInvoiceNumber'); if (inv) inv.value = '';
  const dateEl = document.getElementById('purchaseDate'); if (dateEl && !dateEl.value) dateEl.value = todayISO();
  const sel = document.getElementById('purchaseSupplier'); if (sel) sel.value = '';
  const selected = document.querySelector('#supplierItemSelect .select-selected');
  if (selected) { selected.textContent = 'Select Item'; selected.removeAttribute('data-index'); }
  currentPurchaseItems = [];
  renderPurchaseItems();
}

function renderPurchaseHistory() {
  const tbody = document.getElementById('purchaseHistoryTable');
  if (!tbody) return;
  const dateFilterISO = document.getElementById('historyDate')?.value || '';
  const supplierFilter = document.getElementById('historySupplier')?.value || '';
  const purchases = getPurchases();
  tbody.innerHTML = '';
  let filtered = purchases;
  if (dateFilterISO) {
    const target = formatINDateFromISO(dateFilterISO);
    filtered = filtered.filter(p => p.date === target);
  }
  if (supplierFilter) {
    filtered = filtered.filter(p => p.supplierId === supplierFilter);
  }
  if (filtered.length === 0) {
    const tr = document.createElement('tr');
    tr.innerHTML = '<td colspan="5" class="muted">No purchases found</td>';
    tbody.appendChild(tr);
    return;
  }
  filtered.sort((a,b) => (a.createdAt > b.createdAt ? -1 : 1));
  filtered.forEach(p => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${p.invoiceNumber}</td>
      <td>${p.date}</td>
      <td>${p.supplierName || p.supplierId}</td>
      <td>${p.items.length}</td>
      <td>₹${(p.total || 0).toFixed(2)}</td>
      <td><button class="primary" onclick="printPurchaseById('${p.id}')"><i class="fas fa-print"></i> Print</button></td>
    `;
    tbody.appendChild(tr);
  });
}

function printPurchaseById(purchaseId) {
  const purchases = getPurchases();
  const p = purchases.find(x => x.id === purchaseId);
  if (!p) { alert('Purchase not found'); return; }
  printPurchaseInvoice(p);
}

// Init on DOM ready
window.addEventListener('DOMContentLoaded', () => {
  const dateEl = document.getElementById('purchaseDate');
  if (dateEl && !dateEl.value) dateEl.value = todayISO();
  populateSupplierDropdowns();
  renderSuppliers();
  updateSupplierItemOptions();
  renderPurchaseItems();
  renderPurchaseHistory();
});

// Export filtered purchases' items to Excel
function exportPurchasesToExcel() {
  try {
    const dateFilterISO = document.getElementById('historyDate')?.value || '';
    const supplierFilter = document.getElementById('historySupplier')?.value || '';
    const purchases = getPurchases();
    const stock = getStock();
    let filtered = purchases;
    if (dateFilterISO) {
      const target = formatINDateFromISO(dateFilterISO);
      filtered = filtered.filter(p => p.date === target);
    }
    if (supplierFilter) {
      filtered = filtered.filter(p => p.supplierId === supplierFilter);
    }
    if (!filtered.length) { alert('No purchases found for the selected filters'); return; }
    const rows = [];
    filtered.forEach(p => {
      (p.items || []).forEach(it => {
        const stockItem = stock.find(s => s.name === it.name && (s.brand || '') === (it.brand || '')) || {};
        rows.push({
          'Invoice #': p.invoiceNumber,
          'Date': p.date,
          'Supplier': p.supplierName || p.supplierId || '',
          'Supplier GST': p.supplierGST || '',
          'Item': it.name || '',
          'Brand': it.brand || '',
          'HSN Code': stockItem.hsnCode || '',
          'Qty': it.quantity || 0,
          'Unit': it.unit || stockItem.unit || 'pcs',
          'Purchase Price (₹)': Number(it.price || 0),
          'Line Total (₹)': Number(it.total || 0),
        });
      });
    });
    if (!rows.length) { alert('No purchase items to export'); return; }
    const ws = XLSX.utils.json_to_sheet(rows, { skipHeader: false });
    ws['!cols'] = [ { wch: 12 }, { wch: 12 }, { wch: 22 }, { wch: 18 }, { wch: 28 }, { wch: 16 }, { wch: 12 }, { wch: 8 }, { wch: 8 }, { wch: 16 }, { wch: 16 } ];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Purchase Items');
    const dateTag = dateFilterISO ? dateFilterISO : new Date().toISOString().split('T')[0];
    const fileName = `Purchase_Items_${dateTag}.xlsx`;
    XLSX.writeFile(wb, fileName);
  } catch (err) {
    console.error('Error exporting purchases to Excel:', err);
    alert('Failed to export purchases.');
  }
}

// Expose to window for inline handlers
try {
  window.addSupplier = addSupplier;
  window.resetSupplierForm = resetSupplierForm;
  window.deleteSupplier = deleteSupplier;
  window.renderSuppliers = renderSuppliers;
  window.populateSupplierDropdowns = populateSupplierDropdowns;
  window.toggleSupplierItemDropdown = toggleSupplierItemDropdown;
  window.filterSupplierItems = filterSupplierItems;
  window.addItemToPurchase = addItemToPurchase;
  window.removeItemFromPurchase = removeItemFromPurchase;
  window.savePurchase = savePurchase;
  window.clearPurchaseForm = clearPurchaseForm;
  window.renderPurchaseHistory = renderPurchaseHistory;
  window.printPurchaseById = printPurchaseById;
  window.exportPurchasesToExcel = exportPurchasesToExcel;
} catch (e) { /* no-op */ }