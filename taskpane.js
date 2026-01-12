// Backend API URL - change this for production
const API_BASE = 'http://localhost:8000';

// Initialize Office.js
Office.onReady((info) => {
    if (info.host === Office.HostType.Outlook) {
        document.getElementById('extract-btn').addEventListener('click', extractShipmentData);
        document.getElementById('create-btn').addEventListener('click', createShipment);
        document.getElementById('reset-btn').addEventListener('click', resetForm);
        document.getElementById('new-btn').addEventListener('click', resetAll);
    }
});

// Store extracted data
let extractedData = null;

async function extractShipmentData() {
    showStatus('Extracting shipment data...', 'info');

    try {
        // Get current email item
        const item = Office.context.mailbox.item;

        // Get email details
        const subject = item.subject;
        const sender = item.from?.emailAddress || '';

        // Get body - use async method
        const bodyResult = await new Promise((resolve, reject) => {
            item.body.getAsync(Office.CoercionType.Text, (result) => {
                if (result.status === Office.AsyncResultStatus.Succeeded) {
                    resolve(result.value);
                } else {
                    reject(result.error);
                }
            });
        });

        // Call extraction API
        const response = await fetch(`${API_BASE}/extract`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
                subject: subject,
                sender: sender,
                body: bodyResult
            })
        });

        const result = await response.json();

        if (result.success && result.data) {
            extractedData = result.data;
            populateForm(result.data);
            showSection('form-section');
            showStatus(`Extracted with ${Math.round(result.data.confidence * 100)}% confidence`, 'success');
        } else {
            showStatus(`Extraction failed: ${result.error}`, 'error');
        }

    } catch (error) {
        console.error('Extraction error:', error);
        showStatus(`Error: ${error.message}`, 'error');
    }
}

function populateForm(data) {
    // Shipment type
    setFieldValue('shipment_type', data.shipment_type || 'order');

    // Origin
    if (data.origin) {
        setFieldValue('origin_company', data.origin.company);
        setFieldValue('origin_address', data.origin.address);
        setFieldValue('origin_city', data.origin.city);
        setFieldValue('origin_state', data.origin.state);
        setFieldValue('origin_zip', data.origin.zip);
    }

    // Destination
    if (data.destination) {
        setFieldValue('dest_company', data.destination.company);
        setFieldValue('dest_address', data.destination.address);
        setFieldValue('dest_city', data.destination.city);
        setFieldValue('dest_state', data.destination.state);
        setFieldValue('dest_zip', data.destination.zip);
        setFieldValue('dest_contact', data.destination.contact);
        setFieldValue('dest_phone', data.destination.phone);
    }

    // Cargo
    if (data.cargo) {
        setFieldValue('cargo_pallets', data.cargo.pallets);
        setFieldValue('cargo_cartons', data.cargo.cartons);
        setFieldValue('cargo_weight', data.cargo.weight);
        setFieldValue('cargo_dimensions', data.cargo.dimensions);
    }

    // Dates
    if (data.dates) {
        setFieldValue('pickup_date', formatDateForInput(data.dates.pickup_date));
        setFieldValue('delivery_date', formatDateForInput(data.dates.delivery_date));
        setFieldValue('delivery_time_window', data.dates.delivery_time_window);
    }

    // References
    if (data.references) {
        const refs = [
            ...(data.references.po_numbers || []),
            ...(data.references.customer_refs || [])
        ];
        setFieldValue('references', refs.join('\n'));
        setFieldValue('wave_number', data.references.wave_number);
    }

    // Instructions
    setFieldValue('loading_hours', data.loading_hours);
    setFieldValue('special_instructions', data.special_instructions || data.driver_instructions);
}

function setFieldValue(id, value) {
    const el = document.getElementById(id);
    if (el && value !== null && value !== undefined) {
        el.value = value;
    }
}

function formatDateForInput(dateStr) {
    if (!dateStr) return '';
    // Handle various date formats
    try {
        const d = new Date(dateStr);
        if (isNaN(d.getTime())) return dateStr;
        return d.toISOString().split('T')[0];
    } catch {
        return dateStr;
    }
}

async function createShipment() {
    showStatus('Creating shipment...', 'info');

    try {
        // Gather form data
        const shipmentData = {
            shipment_type: document.getElementById('shipment_type').value,
            origin: {
                company: document.getElementById('origin_company').value,
                address: document.getElementById('origin_address').value,
                city: document.getElementById('origin_city').value,
                state: document.getElementById('origin_state').value,
                zip: document.getElementById('origin_zip').value,
                country: 'USA'
            },
            destination: {
                company: document.getElementById('dest_company').value,
                address: document.getElementById('dest_address').value,
                city: document.getElementById('dest_city').value,
                state: document.getElementById('dest_state').value,
                zip: document.getElementById('dest_zip').value,
                contact: document.getElementById('dest_contact').value,
                phone: document.getElementById('dest_phone').value,
                country: 'USA'
            },
            cargo: {
                pallets: parseInt(document.getElementById('cargo_pallets').value) || null,
                cartons: parseInt(document.getElementById('cargo_cartons').value) || null,
                weight: parseFloat(document.getElementById('cargo_weight').value) || null,
                dimensions: document.getElementById('cargo_dimensions').value,
                weight_unit: 'lbs'
            },
            dates: {
                pickup_date: document.getElementById('pickup_date').value,
                delivery_date: document.getElementById('delivery_date').value,
                delivery_time_window: document.getElementById('delivery_time_window').value
            },
            references: {
                items: document.getElementById('references').value.split('\n').filter(r => r.trim()),
                wave_number: document.getElementById('wave_number').value
            },
            loading_hours: document.getElementById('loading_hours').value,
            special_instructions: document.getElementById('special_instructions').value
        };

        const response = await fetch(`${API_BASE}/create-shipment`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ shipment_data: shipmentData })
        });

        const result = await response.json();

        if (result.success) {
            document.getElementById('housebill-number').textContent = result.housebill;
            showSection('result-section');
            showStatus('Shipment created successfully!', 'success');
        } else {
            showStatus(`Failed to create shipment: ${result.error}`, 'error');
        }

    } catch (error) {
        console.error('Create shipment error:', error);
        showStatus(`Error: ${error.message}`, 'error');
    }
}

function resetForm() {
    document.querySelectorAll('#form-section input, #form-section textarea, #form-section select').forEach(el => {
        if (el.type === 'select-one') {
            el.selectedIndex = 0;
        } else {
            el.value = '';
        }
    });
    hideStatus();
}

function resetAll() {
    resetForm();
    extractedData = null;
    showSection('extract-section');
    hideStatus();
}

function showSection(sectionId) {
    document.querySelectorAll('section').forEach(s => s.classList.add('hidden'));
    document.getElementById(sectionId).classList.remove('hidden');
}

function showStatus(message, type) {
    const bar = document.getElementById('status-bar');
    bar.textContent = message;
    bar.className = `status-bar ${type}`;
    bar.classList.remove('hidden');
}

function hideStatus() {
    document.getElementById('status-bar').classList.add('hidden');
}
