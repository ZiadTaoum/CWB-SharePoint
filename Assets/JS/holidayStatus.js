(function() {
    function addHolidayStatusTags() {
        const holidayCards = document.querySelectorAll('.holiday-card');
        if (!holidayCards.length) return false;
        
        const today = new Date();
        today.setHours(0, 0, 0, 0);
        
        // Detect if page is Arabic
        const isArabic = document.documentElement.lang === 'ar' || 
                       document.documentElement.dir === 'rtl' ||
                       window.location.href.toLowerCase().includes('/arabic') ||
                       window.location.href.toLowerCase().includes('/ar/');
        
        let processedCount = 0;
        
        holidayCards.forEach((card) => {
            // Find the placeholder for the status tag
            const placeholder = card.querySelector('.holiday-status-placeholder');
            if (!placeholder) {
                return; // Placeholder not found, skip this card
            }
            
            // Skip if already processed (placeholder already has content)
            if (placeholder.querySelector('.holiday-status-tag')) {
                return;
            }
            
            const dateElement = card.querySelector('.holiday-date');
            if (!dateElement) {
                return; // Date element not found, skip this card
            }
            
            // Get visible date text (check for hide-ar or hide-en spans, or fallback to direct text)
            // hide-en = visible on Arabic pages, hide-ar = visible on English pages
            let dateText = '';
            const visibleDateSpan = dateElement.querySelector(isArabic ? '.hide-en' : '.hide-ar');
            
            if (visibleDateSpan) {
                // If there are hide-ar/hide-en spans, get the visible one
                dateText = (visibleDateSpan.textContent || visibleDateSpan.innerText || '').trim();
            } else {
                // Fallback: check if there are multiple spans (bilingual template)
                const allSpans = dateElement.querySelectorAll('span.hide-ar, span.hide-en');
                if (allSpans.length > 0) {
                    // Get the first non-empty span (should be the visible one)
                    for (let span of allSpans) {
                        const spanText = (span.textContent || span.innerText || '').trim();
                        if (spanText) {
                            dateText = spanText;
                            break;
                        }
                    }
                }
                
                // If still empty, get all text content
                if (!dateText) {
                    dateText = (dateElement.textContent || dateElement.innerText || '').trim();
                }
            }
            
            if (!dateText) {
                console.warn('Holiday card date text is empty. Card:', card, 'Date element:', dateElement);
                return;
            }
            
            let holidayDate = null;
            
            // Convert Arabic numerals to English FIRST (before any parsing)
            const arabicMap = {'٠':'0','١':'1','٢':'2','٣':'3','٤':'4','٥':'5','٦':'6','٧':'7','٨':'8','٩':'9'};
            const toEnglish = (str) => str.replace(/[٠-٩]/g, d => arabicMap[d]);
            
            // Convert the entire date text to English numerals for easier parsing
            // But keep the original for month name matching
            const dateTextEnglish = toEnglish(dateText);
            
            // Month name mappings (English and Arabic)
            const months = {
                'Jan': 0, 'Feb': 1, 'Mar': 2, 'Apr': 3, 'May': 4, 'Jun': 5,
                'Jul': 6, 'Aug': 7, 'Sep': 8, 'Oct': 9, 'Nov': 10, 'Dec': 11,
                'January': 0, 'February': 1, 'March': 2, 'April': 3, 'June': 5,
                'July': 6, 'August': 7, 'September': 8, 'October': 9, 'November': 10, 'December': 11,
                'يناير': 0, 'فبراير': 1, 'مارس': 2, 'أبريل': 3, 'مايو': 4, 'يونيو': 5,
                'يوليو': 6, 'أغسطس': 7, 'سبتمبر': 8, 'أكتوبر': 9, 'نوفمبر': 10, 'ديسمبر': 11
            };
            
            // Strategy 1: Look for numeric dates with separators (DD-MM-YYYY, MM/DD/YYYY, etc.)
            // Use English-converted text for this
            const numericMatch = dateTextEnglish.match(/(\d{1,4})[-\/](\d{1,2})[-\/](\d{2,4})/);
            if (numericMatch) {
                const [_, p1, p2, p3] = numericMatch;
                const n1 = parseInt(p1), n2 = parseInt(p2), n3 = parseInt(p3);
                
                if (n1 > 31 || p1.length === 4) {
                    // YYYY-MM-DD
                    holidayDate = new Date(n1, n2 - 1, n3);
                } else if (n3 > 31 || p3.length === 4) {
                    // DD-MM-YYYY or MM-DD-YYYY
                    const year = n3 < 100 ? 2000 + n3 : n3;
                    // Assume DD-MM-YYYY if day is > 12, otherwise could be either
                    holidayDate = n1 > 12 ? new Date(year, n2 - 1, n1) : new Date(year, n1 - 1, n2);
                }
            }
            
            // Strategy 2: Text month format (works for both English and Arabic)
            if (!holidayDate || isNaN(holidayDate.getTime())) {
                // Find month name (use original text to match Arabic month names)
                let monthIndex = -1;
                let monthName = '';
                for (const [name, idx] of Object.entries(months)) {
                    if (dateText.includes(name)) {
                        monthIndex = idx;
                        monthName = name;
                        break;
                    }
                }
                
                if (monthIndex >= 0) {
                    // Extract year (look for 4-digit number - now in English numerals)
                    // Pattern: 2xxx or 1xxx (for years 2000-2999 or 1000-1999)
                    const yearMatch = dateTextEnglish.match(/[12]\d{3}/);
                    
                    // Extract day - look for 1-2 digits before the month name
                    // First try to find digits before the month
                    const monthPos = dateText.indexOf(monthName);
                    let dayMatch = null;
                    
                    if (monthPos > 0) {
                        // Get text before month and extract day from it
                        const beforeMonth = dateTextEnglish.substring(0, monthPos).trim();
                        dayMatch = beforeMonth.match(/\d{1,2}(?=\s|$)/);
                    }
                    
                    // If no day found before month, try after month
                    if (!dayMatch && monthPos >= 0) {
                        const afterMonth = dateTextEnglish.substring(monthPos + monthName.length).trim();
                        dayMatch = afterMonth.match(/^\d{1,2}(?=\s|$)/);
                    }
                    
                    // Fallback: find any 1-2 digit number that could be a day
                    if (!dayMatch) {
                        dayMatch = dateTextEnglish.match(/\b(\d{1,2})\b/);
                    }
                    
                    if (yearMatch && dayMatch) {
                        const year = parseInt(yearMatch[0]);
                        const day = parseInt(dayMatch[0] || dayMatch[1]);
                        
                        if (year >= 2020 && year <= 2100 && day >= 1 && day <= 31) {
                            holidayDate = new Date(year, monthIndex, day);
                        }
                    }
                }
            }
            
            // Validate final date
            if (!holidayDate || isNaN(holidayDate.getTime())) {
                console.warn('Holiday date could not be parsed. Date text:', dateText, 'Card:', card);
                return;
            }
            
            holidayDate.setHours(0, 0, 0, 0);
            
            // Create and insert status tag into placeholder
            const statusTag = document.createElement('div');
            statusTag.className = 'holiday-status-tag';
            const statusSpan = document.createElement('span');
            
            if (holidayDate >= today) {
                statusSpan.className = 'status-upcoming';
                statusSpan.textContent = isArabic ? 'عطلة قادمة' : 'Upcoming Holiday';
            } else {
                statusSpan.className = 'status-past';
                statusSpan.textContent = isArabic ? 'عطلة سابقة' : 'Past Holiday';
            }
            
            statusTag.appendChild(statusSpan);
            placeholder.appendChild(statusTag);
            
            console.log('Holiday status tag added:', {
                date: dateText,
                parsedDate: holidayDate,
                status: holidayDate >= today ? 'upcoming' : 'past',
                isArabic: isArabic
            });
            
            processedCount++;
        });
        
        return processedCount > 0;
    }
    
    // Store observer reference to prevent multiple instances
    let observer = null;
    let isInitialized = false;
    
    // Initialize with MutationObserver to handle dynamic content
    const initializeHolidayStatus = () => {
        // Disconnect existing observer if any
        if (observer) {
            observer.disconnect();
            observer = null;
        }
        
        // Try immediate initialization first
        addHolidayStatusTags();
        
        // Only set up observer once
        if (isInitialized) {
            return;
        }
        isInitialized = true;
        
        // Set up MutationObserver to watch for holiday cards
        observer = new MutationObserver((mutations) => {
            let shouldProcess = false;
            
            mutations.forEach((mutation) => {
                mutation.addedNodes.forEach((node) => {
                    if (node.nodeType === 1) { // Element node
                        // Check if the added node is a holiday card or contains one
                        // But ignore if it's a status tag being added (to prevent loop)
                        if (node.classList && node.classList.contains('holiday-card')) {
                            shouldProcess = true;
                        } else if (node.querySelector && node.querySelector('.holiday-card') && 
                                   !node.classList.contains('holiday-status-tag') &&
                                   !node.querySelector('.holiday-status-tag')) {
                            shouldProcess = true;
                        }
                    }
                });
            });
            
            if (shouldProcess) {
                addHolidayStatusTags();
            }
        });
        
        // Start observing the document body for changes
        if (document.body) {
            observer.observe(document.body, {
                childList: true,
                subtree: true
            });
        }
        
        // Fallback: disconnect observer after 60 seconds to prevent memory leaks
        setTimeout(() => {
            if (observer) {
                observer.disconnect();
                observer = null;
                isInitialized = false;
            }
        }, 60000);
    };
    
    // Wait for DOM to be ready
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', initializeHolidayStatus);
    } else {
        initializeHolidayStatus();
    }
    
    // Also listen for jQuery ready if available
    if (typeof $ !== 'undefined') {
        $(document).ready(function() {
            if (!isInitialized) {
                initializeHolidayStatus();
            }
        });
    }
    
    // Re-initialize on SharePoint navigation events (reset flag to allow new observer)
    if (typeof window !== 'undefined' && window.location) {
        // Listen for popstate events (back/forward navigation)
        window.addEventListener('popstate', () => {
            isInitialized = false;
            setTimeout(initializeHolidayStatus, 100);
        });
        
        // Listen for hash changes (SPA navigation)
        window.addEventListener('hashchange', () => {
            isInitialized = false;
            setTimeout(initializeHolidayStatus, 100);
        });
    }
    
    // Also run after delays for dynamically loaded content
    setTimeout(addHolidayStatusTags, 1000);
    setTimeout(addHolidayStatusTags, 3000);
})();
