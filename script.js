// Define charge descriptions
const chargeLabels = {
    chargePacking: "Packing Charges",
    chargeLoading: "Loading Charges",
    chargeTransport: "Transportation Charges",
    chargeUnloading: "Unloading Charges",
    chargeUnpacking: "Unpacking Charges",
    chargeInsurance: "Insurance Charges"
};

// Date Formatter
function formatDate(dateString) {
    if(!dateString) return "";
    if(dateString.includes('/') || dateString.includes('\\')) return dateString; // Already formatted by user typing
    const parts = dateString.split('-');
    if(parts.length === 3) return `${parts[2]}/${parts[1]}/${parts[0]}`;
    return dateString;
}

// Data bindings
const inputs = [
    'quoteNo', 'quoteDate', 'companyAddress', 'companyWebsite', 'companyEmail', 'clientName', 'originCity', 'destCity', 'clientPhone'
];

inputs.forEach(id => {
    document.getElementById(id).addEventListener('input', (e) => {
        let val = e.target.value;
        if (id === 'quoteDate') val = formatDate(val);
        
        const prevId = 'prev' + id.charAt(0).toUpperCase() + id.slice(1);
        const prevElement = document.getElementById(prevId);
        if (prevElement) {
            prevElement.innerText = val ? val : prevElement.getAttribute('data-default') || '-';
        }
    });

    // Save default values on load
    const prevId = 'prev' + id.charAt(0).toUpperCase() + id.slice(1);
    const prevElement = document.getElementById(prevId);
    if(prevElement && prevElement.innerText) {
        prevElement.setAttribute('data-default', prevElement.innerText);
    }
});

function calculateTotal() {
    let subtotal = 0;
    let chargesData = [];

    // Tally up charges
    Object.keys(chargeLabels).forEach(key => {
        const val = parseFloat(document.getElementById(key).value) || 0;
        if(val > 0) {
            subtotal += val;
            chargesData.push({
                desc: chargeLabels[key],
                amount: val
            });
        }
    });

    // Update Charges Table
    const tbody = document.getElementById('charges-tbody');
    tbody.innerHTML = '';
    
    if (chargesData.length === 0) {
        tbody.innerHTML = '<tr><td colspan="3" style="text-align:center; padding: 20px;">No charges added.</td></tr>';
    } else {
        chargesData.forEach((charge, index) => {
            let tr = document.createElement('tr');
            tr.innerHTML = `
                <td>${index + 1}</td>
                <td>${charge.desc}</td>
                <td class="text-right">₹ ${charge.amount.toFixed(2)}</td>
            `;
            tbody.appendChild(tr);
        });
    }

    // Taxes and discounts
    const gstPercent = parseFloat(document.getElementById('taxGst').value) || 0;
    const discount = parseFloat(document.getElementById('discountAmount').value) || 0;

    const gstAmount = subtotal * (gstPercent / 100);
    const grandTotal = subtotal + gstAmount - discount;

    // Update Footer Values
    document.getElementById('prevSubtotal').innerText = `₹ ${subtotal.toFixed(2)}`;
    document.getElementById('prevGstPercent').innerText = gstPercent;
    document.getElementById('prevGstAmount').innerText = `₹ ${gstAmount.toFixed(2)}`;
    document.getElementById('prevDiscountAmount').innerText = `₹ ${discount.toFixed(2)}`;
    document.getElementById('prevTotal').innerText = `₹ ${grandTotal.toFixed(2)}`;
}

// Initial calculation
calculateTotal();

// Add today's date automatically
document.getElementById('quoteDate').valueAsDate = new Date();
document.getElementById('quoteDate').dispatchEvent(new Event('input'));

// PDF Download
function downloadPDF() {
    const element = document.getElementById('printable-quote');
    
    // Save original styles
    const originalWidth = element.style.width;
    const originalPosition = element.style.position;
    
    // Force A4 width during capture to avoid mobile scaling issues
    element.style.width = '210mm';
    element.style.position = 'relative';

    const opt = {
        margin:       0,
        filename:     `Quotation_${document.getElementById('quoteNo').value || 'New'}.pdf`,
        image:        { type: 'jpeg', quality: 0.98 },
        html2canvas:  { 
            scale: 2, 
            useCORS: true, 
            logging: false,
            letterRendering: true,
            scrollX: 0,
            scrollY: 0
        },
        jsPDF:        { unit: 'mm', format: 'a4', orientation: 'portrait' },
        pagebreak:    { mode: ['avoid-all', 'css', 'legacy'] }
    };

    // New Promise-based handling to ensure layout is restored after capture
    html2pdf().set(opt).from(element).save().then(() => {
        element.style.width = originalWidth;
        element.style.position = originalPosition;
    }).catch(err => {
        console.error("PDF Error:", err);
        element.style.width = originalWidth;
        element.style.position = originalPosition;
    });
}

// Excel Export
function downloadExcel() {
    const wb = XLSX.utils.book_new();

    // Re-calculate totals
    let subtotal = 0;
    Object.keys(chargeLabels).forEach(key => {
        subtotal += parseFloat(document.getElementById(key).value) || 0;
    });
    const gstPercent = parseFloat(document.getElementById('taxGst').value) || 0;
    const gstAmount = subtotal * (gstPercent / 100);
    const discount = parseFloat(document.getElementById('discountAmount').value) || 0;
    const grandTotal = subtotal + gstAmount - discount;
    const xlsxDate = formatDate(document.getElementById('quoteDate').value);

    // Prepare headers (Relational database style)
    const headers = [
        "Quote No", "Date", "Client Name", "Phone No", 
        "Origin", "Destination", 
        "Packing Charges", "Loading Charges", "Transport Charges", 
        "Unloading Charges", "Unpacking Charges", "Insurance Charges",
        "Subtotal", "GST (%)", "GST Amount", "Discount", "Grand Total"
    ];

    // Prepare values aligned with headers
    const row = [
        document.getElementById('quoteNo').value,
        xlsxDate,
        document.getElementById('clientName').value,
        document.getElementById('clientPhone').value,
        document.getElementById('originCity').value,
        document.getElementById('destCity').value,
        document.getElementById('chargePacking').value || 0,
        document.getElementById('chargeLoading').value || 0,
        document.getElementById('chargeTransport').value || 0,
        document.getElementById('chargeUnloading').value || 0,
        document.getElementById('chargeUnpacking').value || 0,
        document.getElementById('chargeInsurance').value || 0,
        subtotal,
        gstPercent,
        gstAmount,
        discount,
        grandTotal
    ];

    const ws_data = [headers, row];
    const ws = XLSX.utils.aoa_to_sheet(ws_data);

    XLSX.utils.book_append_sheet(wb, ws, "Records");
    
    const fileName = `Quotation_Data_${document.getElementById('quoteNo').value || 'New'}.xlsx`;
    XLSX.writeFile(wb, fileName);
}

function togglePreview() {
    const body = document.body;
    const btnText = document.getElementById('toggle-text');
    
    if (body.classList.contains('show-preview')) {
        body.classList.remove('show-preview');
        btnText.innerText = 'View Preview';
    } else {
        body.classList.add('show-preview');
        btnText.innerText = 'Back to Edit';
    }
}
