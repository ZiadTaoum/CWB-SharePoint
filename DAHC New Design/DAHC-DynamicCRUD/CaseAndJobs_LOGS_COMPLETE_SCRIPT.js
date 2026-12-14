(function() {
  'use strict';
  
  // Function to get Case ID from URL
  function getCaseIDFromUrl() {
    try {
      const urlParams = new URLSearchParams(window.location.search);
      let caseId = urlParams.get('CustomID') || urlParams.get('CaseID');
      
      if (!caseId) {
        // Also check hash
        const hash = window.location.hash.replace(/^#/, '');
        if (hash) {
          const hashParams = new URLSearchParams(hash.includes('?') ? hash.split('?')[1] : hash);
          caseId = hashParams.get('CustomID') || hashParams.get('CaseID');
        }
      }
      
      if (caseId) {
        const id = parseInt(caseId, 10);
        if (!isNaN(id) && id > 0) {
          return id;
        }
      }
    } catch (e) {
      console.warn('[CaseHistory] Error parsing Case ID from URL:', e);
    }
    return null;
  }
  
  // Function to update header with case details
  function updateCaseHeader(caseData) {
    const caseNumberEl = document.getElementById('case-number-placeholder');
    const caseTypeEl = document.getElementById('case-type-placeholder');
    const caseStatusEl = document.getElementById('case-status-placeholder');
    
    if (caseNumberEl) {
      caseNumberEl.textContent = caseData.CaseNumber || caseData.Id || 'N/A';
    }
    
    if (caseTypeEl) {
      caseTypeEl.textContent = caseData.Types || caseData.Type || 'N/A';
    }
    
    if (caseStatusEl) {
      const status = caseData.Status || 'N/A';
      caseStatusEl.textContent = status;
      
      // Update badge color based on status
      if (status.toLowerCase() === 'closed') {
        caseStatusEl.style.backgroundColor = '#fee2e2';
        caseStatusEl.style.color = '#991b1b';
      } else if (status.toLowerCase() === 'open' || status.toLowerCase() === 'in progress') {
        caseStatusEl.style.backgroundColor = '#dbeafe';
        caseStatusEl.style.color = '#1e40af';
      } else {
        caseStatusEl.style.backgroundColor = '#f3f4f6';
        caseStatusEl.style.color = '#374151';
      }
    }
  }
  
  // Function to fetch case details
  function loadCaseDetails(caseId) {
    // ⚠️ IMPORTANT: Replace "Cases" with your actual Case list name
    const caseListName = "Cases";
    
    // Get the current site URL
    const siteUrl = window._spPageContextInfo ? 
      window._spPageContextInfo.webAbsoluteUrl : 
      window.location.origin + window.location.pathname.split('/').slice(0, -2).join('/');
    
    // Build the REST API URL
    const apiUrl = `${siteUrl}/_api/web/lists/getByTitle('${caseListName}')/items(${caseId})?$select=Id,CaseNumber,Types,Status`;
    
    console.log('[CaseHistory] Fetching case details from:', apiUrl);
    
    fetch(apiUrl, {
      method: 'GET',
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-Type': 'application/json'
      },
      credentials: 'include'
    })
    .then(response => {
      if (!response.ok) {
        throw new Error(`HTTP error! status: ${response.status}`);
      }
      return response.json();
    })
    .then(data => {
      console.log('[CaseHistory] Case details loaded:', data);
      updateCaseHeader(data);
    })
    .catch(error => {
      console.error('[CaseHistory] Failed to load case details:', error);
      
      // Show error message in placeholders
      const caseNumberEl = document.getElementById('case-number-placeholder');
      const caseTypeEl = document.getElementById('case-type-placeholder');
      const caseStatusEl = document.getElementById('case-status-placeholder');
      
      if (caseNumberEl) caseNumberEl.textContent = 'N/A';
      if (caseTypeEl) caseTypeEl.textContent = 'N/A';
      if (caseStatusEl) caseStatusEl.textContent = 'N/A';
    });
  }
  
  // Function to transform spaces to hyphens in data-changed-field attributes
  function transformDataAttributes() {
    document.querySelectorAll('.history-value[data-changed-field]').forEach(function(el) {
      const originalValue = el.getAttribute('data-changed-field');
      if (originalValue && originalValue.includes(' ')) {
        // Transform spaces to hyphens and convert to lowercase
        const transformedValue = originalValue.replace(/\s+/g, '-').toLowerCase();
        el.setAttribute('data-changed-field', transformedValue);
        console.log('[CaseHistory] Transformed data-changed-field:', originalValue, '->', transformedValue);
      }
    });
  }

  function isRichTextFieldName(fieldLabel) {
    const value = String(fieldLabel || '').toLowerCase().replace(/\s+/g, '');
    const candidates = [
      'jobpurpose', 'description', 'body', 'arabicbody', 'arabicjobpurpose',
      'content', 'details', 'notesbody', 'notes', 'purpose'
    ];
    return candidates.some(function(k) {
      return value === k || value.endsWith(k) || value.includes(k);
    });
  }

  function renderRichTextValues() {
    document.querySelectorAll('.history-value[data-changed-field]').forEach(function(container) {
      const changedField = container.getAttribute('data-changed-field') || '';
      if (!isRichTextFieldName(changedField)) return;

      const valueText = container.querySelector('.history-value-text');
      if (!valueText) return;

      // If already rendered once, skip.
      if (container.querySelector('.history-richtext-content')) return;

      // The webpart renders {{ChangedValue}} as innerHTML, so the HTML tags are already
      // real DOM elements inside the span. We must read innerHTML (not textContent) to
      // get the raw HTML string back for sanitization and re-injection into a styled div.
      const raw = valueText.innerHTML || '';
      if (!raw || !raw.trim()) return;

      // Keep formatting tags/styles; strip only high-risk executable content.
      const safeHtml = raw
        .replace(/<script[\s\S]*?<\/script>/gi, '')
        .replace(/<iframe[\s\S]*?<\/iframe>/gi, '')
        .replace(/on\w+\s*=\s*"[^"]*"/gi, '')
        .replace(/on\w+\s*=\s*'[^']*'/gi, '')
        .replace(/javascript\s*:/gi, '');

      const rich = document.createElement('div');
      rich.className = 'history-richtext-content';
      rich.innerHTML = safeHtml;

      // Ensure bullets and spacing are visible even if page-level CSS resets list styles.
      rich.querySelectorAll('ul').forEach(function(ul) {
        ul.style.listStyleType = 'disc';
        ul.style.paddingInlineStart = '1.25rem';
        ul.style.margin = '0.4rem 0';
      });
      rich.querySelectorAll('ol').forEach(function(ol) {
        ol.style.listStyleType = 'decimal';
        ol.style.paddingInlineStart = '1.25rem';
        ol.style.margin = '0.4rem 0';
      });
      rich.querySelectorAll('li').forEach(function(li) {
        li.style.marginBottom = '0.2rem';
        li.style.display = 'list-item';
      });
      rich.querySelectorAll('p').forEach(function(p) {
        p.style.margin = '0.3rem 0';
      });
      // Force bold/italic — SharePoint global CSS can reset these to normal.
      rich.querySelectorAll('strong, b').forEach(function(el) {
        el.style.fontWeight = 'bold';
      });
      rich.querySelectorAll('em, i').forEach(function(el) {
        el.style.fontStyle = 'italic';
      });
      // Preserve explicit colors from editor content even if page CSS uses !important overrides.
      rich.querySelectorAll('[style*="color"], font[color]').forEach(function(el) {
        try {
          var explicitColor = '';
          if (el.tagName && el.tagName.toLowerCase() === 'font') {
            explicitColor = el.getAttribute('color') || '';
          }
          if (!explicitColor) {
            explicitColor = el.style.color || '';
          }
          if (explicitColor) {
            el.style.setProperty('color', explicitColor, 'important');
          }
        } catch (e) {
          // Ignore malformed styles and continue rendering.
        }
      });
      // Preserve inline color/font-size styles on spans (CKEditor stores these).
      // Nothing to do — they survive innerHTML as-is; just ensure the parent
      // does not have a color override that would hide them.
      rich.style.color = 'inherit';

      valueText.style.display = 'none';
      container.appendChild(rich);
    });
  }

  // Note: Document attachments are now handled by the webpart (DahcNetwaysDynamicListing)
  // The webpart automatically normalizes attachments from lookup fields and makes them
  // available as {{Attachments}} array in the template. No JavaScript needed!
  
  // Function to fetch document details from document library (REMOVED - handled by webpart)
  async function fetchDocumentDetails_OLD(documentLibraryName, documentIds) {
    if (!documentLibraryName || !documentIds || documentIds.length === 0) return [];
    
    try {
      const siteUrl = window._spPageContextInfo ? 
        window._spPageContextInfo.webAbsoluteUrl : 
        window.location.origin + window.location.pathname.split('/').slice(0, -2).join('/');
      
      // Build filter for multiple IDs
      const filterConditions = documentIds.map(id => `Id eq ${id}`).join(' or ');
      const apiUrl = `${siteUrl}/_api/web/lists/getByTitle('${documentLibraryName}')/items?$filter=${encodeURIComponent(filterConditions)}&$select=Id,File/Name,File/ServerRelativeUrl,File/Length&$expand=File`;
      
      const response = await fetch(apiUrl, {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'Content-Type': 'application/json'
        },
        credentials: 'include'
      });
      
      if (!response.ok) {
        throw new Error(`HTTP error! status: ${response.status}`);
      }
      
      const data = await response.json();
      
      return (data.value || []).map(function(item) {
        const file = item.File || {};
        // Construct absolute URL for download
        let fileUrl = '#';
        if (file.ServerRelativeUrl) {
          // ServerRelativeUrl is relative to site collection root
          // Get the site collection URL
          const siteCollectionUrl = window._spPageContextInfo ? 
            window._spPageContextInfo.siteAbsoluteUrl : 
            window.location.origin;
          fileUrl = siteCollectionUrl + (file.ServerRelativeUrl.startsWith('/') ? '' : '/') + file.ServerRelativeUrl;
        }
        
        return {
          id: item.Id,
          name: file.Name || 'Document',
          url: fileUrl,
          size: file.Length || 0,
          sizeFormatted: formatFileSize(file.Length || 0)
        };
      });
    } catch (error) {
      console.error('[CaseHistory] Error fetching document details:', error);
      return [];
    }
  }

  // Function to render document attachments from lookup field data (REMOVED - handled by webpart)
  async function renderDocumentAttachments_OLD() {
    // ⚠️ IMPORTANT: Replace "Case Attachments" with your actual document library name
    const documentLibraryName = "Case Attachments";
    
    // Find all history items with DocumentUploaded status
    const documentItems = Array.from(document.querySelectorAll('.case-history-item[data-status="DocumentUploaded"]'));
    
    if (documentItems.length === 0) return;
    
    // Collect all document IDs from lookup fields
    const documentIdMap = new Map(); // itemId -> [documentIds]
    
    documentItems.forEach(function(item) {
      const documentsContainer = item.querySelector('.history-documents-list');
      if (!documentsContainer) return;
      
      const itemId = documentsContainer.getAttribute('data-item-id');
      if (!itemId) return;
      
      // Read CaseAttachments from JSON script tag (preserved before normalization)
      const attachmentsScript = item.querySelector('.attachments-data[data-item-id="' + itemId + '"]');
      let documentIds = [];
      
      if (attachmentsScript) {
        const jsonText = attachmentsScript.textContent || attachmentsScript.innerHTML || '';
        // Check if it's still the placeholder (not replaced) or actual JSON
        if (jsonText && jsonText.trim() !== '' && jsonText !== '{{CaseAttachmentsJSON}}') {
          try {
            const parsed = JSON.parse(jsonText);
            if (Array.isArray(parsed)) {
              // If it's an array of lookup objects with Id property (from expanded lookup field)
              if (parsed.length > 0 && parsed[0] && typeof parsed[0] === 'object' && (parsed[0].Id || parsed[0].ID)) {
                documentIds = parsed.map(att => att.Id || att.ID || att.id).filter(id => id);
              } 
              // If it's already an array of IDs
              else if (parsed.length > 0 && typeof parsed[0] === 'number') {
                documentIds = parsed;
              }
            }
          } catch (e) {
            console.warn('[CaseHistory] Error parsing CaseAttachmentsJSON:', e, jsonText.substring(0, 100));
          }
        }
      }
      
      if (documentIds.length > 0) {
        documentIdMap.set(itemId, documentIds);
      }
    });
    
    // Fetch document details for all items
    const allDocumentIds = Array.from(documentIdMap.values()).flat();
    const uniqueDocumentIds = Array.from(new Set(allDocumentIds));
    
    if (uniqueDocumentIds.length === 0) {
      console.log('[CaseHistory] No document IDs found in lookup fields');
      return;
    }
    
    console.log('[CaseHistory] Fetching details for', uniqueDocumentIds.length, 'documents');
    const documentDetails = await fetchDocumentDetails(documentLibraryName, uniqueDocumentIds);
    const detailsMap = new Map(documentDetails.map(d => [d.id, d]));
    
    // Render documents for each item
    documentItems.forEach(function(item) {
      const documentsContainer = item.querySelector('.history-documents-list');
      if (!documentsContainer) return;
      
      const itemId = documentsContainer.getAttribute('data-item-id');
      if (!itemId) return;
      
      const documentIds = documentIdMap.get(itemId);
      if (!documentIds || documentIds.length === 0) return;
      
      const attachments = documentIds.map(id => detailsMap.get(id)).filter(Boolean);
      
      if (attachments.length > 0) {
        // Add class to show container (CSS controls visibility)
        documentsContainer.classList.add('has-documents');
        
        // Build HTML with semantic structure - all styling via CSS classes
        documentsContainer.innerHTML = attachments.map(function(att) {
          // Construct download URL - ensure it's absolute
          let downloadUrl = att.url;
          if (downloadUrl && !downloadUrl.startsWith('http')) {
            // If relative URL, make it absolute
            const siteCollectionUrl = window._spPageContextInfo ? 
              window._spPageContextInfo.siteAbsoluteUrl : 
              window.location.origin;
            downloadUrl = siteCollectionUrl + (downloadUrl.startsWith('/') ? '' : '/') + downloadUrl;
          }
          
          // Escape HTML in file name for security
          const escapedName = att.name.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#039;');
          
          return `
            <div class="history-document-item">
              <div class="history-document-icon-wrapper">
                <svg class="history-document-icon" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">
                  <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>
                  <polyline points="14 2 14 8 20 8" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>
                </svg>
              </div>
              <span class="history-document-name">${escapedName}</span>
              ${att.sizeFormatted ? '<span class="history-document-size">' + att.sizeFormatted + '</span>' : ''}
              <a href="${downloadUrl}" target="_blank" class="history-document-download" title="Download ${escapedName}" download="${escapedName}" aria-label="Download ${escapedName}">
                <span class="history-document-download-text">Download</span>
                <svg viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">
                  <path d="M8 11L3 6H6V1H10V6H13L8 11Z" fill="currentColor"/>
                </svg>
              </a>
            </div>
          `;
        }).join('');
        
        // Hide the text value if documents are shown (use CSS class instead of inline style)
        const valueText = item.querySelector('.history-value-text');
        if (valueText) {
          valueText.classList.add('hidden-when-documents-shown');
        }
      } else {
        // Remove class if no documents
        documentsContainer.classList.remove('has-documents');
      }
    });
  }
  
  // Wait for page to load and then fetch case details
  function init() {
    const caseId = getCaseIDFromUrl();
    
    if (caseId) {
      console.log('[CaseHistory] Case ID detected:', caseId);
      
      // Wait a bit for the header to be rendered
      if (document.getElementById('case-number-placeholder')) {
        loadCaseDetails(caseId);
      } else {
        // If header not ready, wait and retry
        setTimeout(function() {
          if (document.getElementById('case-number-placeholder')) {
            loadCaseDetails(caseId);
          } else {
            console.warn('[CaseHistory] Header placeholder not found, retrying...');
            setTimeout(function() {
              loadCaseDetails(caseId);
            }, 500);
          }
        }, 300);
      }
    } else {
      console.log('[CaseHistory] No Case ID found in URL');
      // Hide the case info section if no Case ID
      const caseInfoDiv = document.querySelector('.case-header-info');
      if (caseInfoDiv) {
        caseInfoDiv.style.display = 'none';
      }
    }
    
    // Transform data attributes after items are rendered
    transformDataAttributes();
    renderRichTextValues();
    
    // Note: Document attachments are now handled by the webpart (DahcNetwaysDynamicListing)
    // The webpart automatically normalizes attachments from lookup fields and makes them
    // available as {{Attachments}} array in the template. No JavaScript needed!
  }
  
  // Run when DOM is ready
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    // DOM already loaded
    init();
  }
  
  // Also try after a short delay to ensure web part is rendered
  setTimeout(init, 1000);
  
  // Transform data attributes multiple times to catch dynamically loaded items
  setTimeout(transformDataAttributes, 1500);
  setTimeout(transformDataAttributes, 2500);
  setTimeout(renderRichTextValues, 1500);
  setTimeout(renderRichTextValues, 2500);
})();

