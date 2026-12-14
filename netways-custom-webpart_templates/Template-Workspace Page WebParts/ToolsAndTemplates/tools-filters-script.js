// Tools and Templates JavaScript

document.addEventListener('DOMContentLoaded', function() {
    initializeToolsAndTemplates();
});

function initializeToolsAndTemplates() {
    // Initialize radio button functionality
    initializeRadioButtons();
    
    // Initialize download buttons
    initializeDownloadButtons();
    
    // Initialize filters if they exist
    initializeFilters();
}

function initializeRadioButtons() {
    // Handle radio button changes
    document.addEventListener('change', function(e) {
        if (e.target.classList.contains('format-radio')) {
            const toolId = e.target.getAttribute('name').replace('format-', '');
            const selectedFormat = e.target.value;
            
            // Update download button state
            updateDownloadButton(toolId, selectedFormat);
            
            // Store selection for download
            storeFormatSelection(toolId, selectedFormat);
        }
    });
    
    // Set default selection (Word) for all cards
    const allRadioButtons = document.querySelectorAll('.format-radio[value="word"]');
    allRadioButtons.forEach(radio => {
        radio.checked = true;
        const toolId = radio.getAttribute('name').replace('format-', '');
        updateDownloadButton(toolId, 'word');
        storeFormatSelection(toolId, 'word');
    });
}

function updateDownloadButton(toolId, format) {
    const downloadBtn = document.querySelector(`[data-tool-id="${toolId}"].tools-download-btn`);
    if (downloadBtn) {
        // Enable the download button when a format is selected
        downloadBtn.disabled = false;
        downloadBtn.style.opacity = '1';
        
        // Update button text or icon based on format if needed
        const downloadText = downloadBtn.querySelector('.download-text');
        if (downloadText) {
            // Keep the same text, but you could customize it per format
            // downloadText.textContent = `Download ${format.toUpperCase()}`;
        }
    }
}

function storeFormatSelection(toolId, format) {
    // Store the format selection in a data attribute or local storage
    const card = document.querySelector(`[data-tool-id="${toolId}"].tools-card`);
    if (card) {
        card.setAttribute('data-selected-format', format);
    }
}

function initializeDownloadButtons() {
    document.addEventListener('click', function(e) {
        if (e.target.classList.contains('tools-download-btn') || 
            e.target.closest('.tools-download-btn')) {
            
            const downloadBtn = e.target.classList.contains('tools-download-btn') ? 
                e.target : e.target.closest('.tools-download-btn');
            
            const toolId = downloadBtn.getAttribute('data-tool-id');
            const selectedFormat = getSelectedFormat(toolId);
            
            if (selectedFormat) {
                handleDownload(toolId, selectedFormat);
            } else {
                // Show error message or prompt to select format
                showFormatSelectionError();
            }
        }
    });
}

function getSelectedFormat(toolId) {
    const card = document.querySelector(`[data-tool-id="${toolId}"].tools-card`);
    if (card) {
        return card.getAttribute('data-selected-format');
    }
    return null;
}

function handleDownload(toolId, format) {
    // Get the download URL from the card data or construct it
    const card = document.querySelector(`[data-tool-id="${toolId}"].tools-card`);
    if (!card) return;
    
    // You would typically get this from your data source
    const baseUrl = card.getAttribute('data-download-url') || '';
    const downloadUrl = constructDownloadUrl(baseUrl, format);
    
    if (downloadUrl) {
        // Create a temporary link and trigger download
        const link = document.createElement('a');
        link.href = downloadUrl;
        link.download = '';
        link.target = '_blank';
        link.rel = 'noopener noreferrer';
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        
        // Track download if needed
        trackDownload(toolId, format);
    } else {
        console.error('Download URL not available for tool:', toolId);
    }
}

function constructDownloadUrl(baseUrl, format) {
    // This function would construct the appropriate download URL based on format
    // For example:
    // - baseUrl: "https://example.com/template"
    // - format: "word" -> "https://example.com/template.docx"
    // - format: "excel" -> "https://example.com/template.xlsx"
    // - format: "pdf" -> "https://example.com/template.pdf"
    
    if (!baseUrl) return null;
    
    const formatExtensions = {
        'word': '.docx',
        'excel': '.xlsx',
        'pdf': '.pdf'
    };
    
    const extension = formatExtensions[format.toLowerCase()];
    if (extension) {
        return baseUrl + extension;
    }
    
    return baseUrl;
}

function trackDownload(toolId, format) {
    // Track download analytics if needed
    console.log(`Download tracked: Tool ${toolId}, Format: ${format}`);
    
    // You could send this to your analytics service
    // analytics.track('tool_downloaded', {
    //     tool_id: toolId,
    //     format: format,
    //     timestamp: new Date().toISOString()
    // });
}

function showFormatSelectionError() {
    // Show a user-friendly error message
    const errorMessage = document.createElement('div');
    errorMessage.className = 'tools-error-message';
    errorMessage.textContent = 'Please select a file format before downloading.';
    errorMessage.style.cssText = `
        position: fixed;
        top: 20px;
        right: 20px;
        background: #ff4444;
        color: white;
        padding: 12px 20px;
        border-radius: 8px;
        z-index: 1000;
        box-shadow: 0 4px 12px rgba(0,0,0,0.15);
    `;
    
    document.body.appendChild(errorMessage);
    
    // Remove after 3 seconds
    setTimeout(() => {
        if (errorMessage.parentNode) {
            errorMessage.parentNode.removeChild(errorMessage);
        }
    }, 3000);
}

function initializeFilters() {
    // Initialize any existing filter functionality
    const filterButtons = document.querySelectorAll('.filter-btn');
    const searchInput = document.querySelector('.search-input');
    
    // Filter functionality
    filterButtons.forEach(button => {
        button.addEventListener('click', function() {
            const filterValue = this.getAttribute('data-filter');
            applyFilter(filterValue);
        });
    });
    
    // Search functionality
    if (searchInput) {
        searchInput.addEventListener('input', function() {
            const searchTerm = this.value.toLowerCase();
            applySearch(searchTerm);
        });
    }
}

function applyFilter(filterValue) {
    const cards = document.querySelectorAll('.tools-card');
    
    cards.forEach(card => {
        const category = card.getAttribute('data-category');
        
        if (filterValue === 'all' || category === filterValue) {
            card.style.display = 'block';
            card.style.animation = 'fadeInUp 0.3s ease-out';
        } else {
            card.style.display = 'none';
        }
    });
    
    // Update active filter button
    document.querySelectorAll('.filter-btn').forEach(btn => {
        btn.classList.remove('active');
    });
    document.querySelector(`[data-filter="${filterValue}"]`).classList.add('active');
}

function applySearch(searchTerm) {
    const cards = document.querySelectorAll('.tools-card');
    
    cards.forEach(card => {
        const title = card.querySelector('.tools-title').textContent.toLowerCase();
        const isVisible = title.includes(searchTerm);
        
        card.style.display = isVisible ? 'block' : 'none';
        
        if (isVisible) {
            card.style.animation = 'fadeInUp 0.3s ease-out';
        }
    });
}

// Utility function to clear all filters
function clearAllFilters() {
    const cards = document.querySelectorAll('.tools-card');
    cards.forEach(card => {
        card.style.display = 'block';
        card.style.animation = 'fadeInUp 0.3s ease-out';
    });
    
    // Clear search input
    const searchInput = document.querySelector('.search-input');
    if (searchInput) {
        searchInput.value = '';
    }
    
    // Reset filter buttons
    document.querySelectorAll('.filter-btn').forEach(btn => {
        btn.classList.remove('active');
    });
    document.querySelector('[data-filter="all"]').classList.add('active');
}

// Export functions for external use if needed
window.ToolsAndTemplates = {
    clearAllFilters,
    applyFilter,
    applySearch,
    handleDownload
};