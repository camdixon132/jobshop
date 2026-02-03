async function downloadPoPdf(url, fallbackName, workOrderIds) {
    try {
        const response = await fetch(url, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(workOrderIds)
        });

        if (!response.ok) {
            const errorText = await response.text();
            alert('Error generating PO: ' + errorText);
            return;
        }

        const blob = await response.blob();
        const contentDisposition = response.headers.get('Content-Disposition');
        let fileName = fallbackName;
        if (contentDisposition) {
            const match = contentDisposition.match(/filename\*?=(?:UTF-8''|")([^";]+)"?/i);
            if (match) {
                fileName = decodeURIComponent(match[1]);
            }
        }

        const url2 = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url2;
        a.download = fileName;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url2);
    } catch (err) {
        alert('Error downloading PO: ' + err.message);
    }
}

async function downloadBladesPo(workOrderIds) {
    await downloadPoPdf('/api/blades-po', 'Blades PO.pdf', workOrderIds);
}

async function downloadSbsmPo(workOrderIds) {
    await downloadPoPdf('/api/sbsm-po', 'SB PO.pdf', workOrderIds);
}

function downloadFromUrl(url, fallbackName) {
    const a = document.createElement('a');
    a.href = url;
    a.download = fallbackName || '';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
}
