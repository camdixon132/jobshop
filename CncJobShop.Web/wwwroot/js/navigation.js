// Navigation helpers for opening pages in new browser tabs
window.openInNewTab = function (url) {
    window.open(url, '_blank');
};

// File drop zone helper
window.initDropZone = function (dropZoneElement, inputFile) {
    // Prevent default drag behaviors on the document to avoid browser opening the file
    function preventDefaults(e) {
        e.preventDefault();
        e.stopPropagation();
    }

    ['dragenter', 'dragover', 'dragleave', 'drop'].forEach(eventName => {
        dropZoneElement.addEventListener(eventName, preventDefaults, false);
    });

    // Handle the drop
    dropZoneElement.addEventListener('drop', function (e) {
        let dt = e.dataTransfer;
        let files = dt.files;

        if (files.length > 0) {
            // Set the files on the input element
            inputFile.files = files;
            // Trigger the change event so Blazor picks it up
            let event = new Event('change', { bubbles: true });
            inputFile.dispatchEvent(event);
        }
    }, false);
};
