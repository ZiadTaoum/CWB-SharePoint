// Enhanced translation script with robust MutationObserver
(function() {
    'use strict';
    
    // Prevent multiple initializations globally
    if (window.translationScriptInitialized) {
        console.log('🌐 Translation script already initialized, skipping...');
        return;
    }
    window.translationScriptInitialized = true;
    
    let isInitialized = false;
    let observer = null;

    // Button visibility (show/hide based on URL) is handled by the SPFx HeaderFooter extension.

    // Click handlers
    const handleArabicClick = (e) => {
        console.log('🌐 Arabic button clicked!', e);
        e.preventDefault();
        e.stopPropagation();
        
        const currentUrl = window.location.href;
        let newUrl = "";

        if (currentUrl.toLowerCase().includes('/english')) {
            newUrl = currentUrl.replace(/\/english/i, '/Arabic');
            console.log('🌐 Switching to Arabic:', newUrl);
            window.location.assign(newUrl);
        } else {
            console.warn("🌐 Language segment not found in URL. No translation applied.");
        }
    };

    const handleEnglishClick = (e) => {
        console.log('🌐 English button clicked!', e);
        e.preventDefault();
        e.stopPropagation();
        
        const currentUrl = window.location.href;
        let newUrl = "";

        if (currentUrl.toLowerCase().includes('/arabic')) {
            newUrl = currentUrl.replace(/\/arabic/i, '/English');
            console.log('🌐 Switching to English:', newUrl);
            window.location.assign(newUrl);
        } else {
            console.warn("🌐 Language segment not found in URL. No translation applied.");
        }
    };

    // Function to attach event listeners to language buttons
    const attachLanguageListeners = () => {
        const arabicButton = document.getElementById('tr-ar');
        const englishButton = document.getElementById('tr-en');

        console.log('🌐 Looking for buttons - Arabic:', !!arabicButton, 'English:', !!englishButton, 'Initialized:', isInitialized);

        if (arabicButton && englishButton && !isInitialized) {
            // Remove existing listeners to avoid duplicates
            arabicButton.removeEventListener('click', handleArabicClick);
            englishButton.removeEventListener('click', handleEnglishClick);
            
            // Add new listeners
            arabicButton.addEventListener('click', handleArabicClick);
            englishButton.addEventListener('click', handleEnglishClick);
            
            console.log('🌐 Language toggle buttons initialized successfully');
            console.log('🌐 Button elements:', { arabicButton, englishButton });
            isInitialized = true;
            
            // Disconnect observer once initialized
            if (observer) {
                observer.disconnect();
                observer = null;
            }
            
            return true; // Success
        }
        return false; // Buttons not found or already initialized
    };

    // Initialize with MutationObserver
    const initializeTranslation = () => {
        // Try immediate initialization first
        if (attachLanguageListeners()) {
            return;
        }

        console.log('🌐 Language buttons not found, starting MutationObserver...');
        
        // Set up MutationObserver to watch for language buttons
        observer = new MutationObserver((mutations) => {
            // Only process if not already initialized
            if (isInitialized) {
                return;
            }
            
            mutations.forEach((mutation) => {
                if (mutation.type === 'childList' && mutation.addedNodes.length > 0) {
                    // Check if any added nodes contain our target elements
                    mutation.addedNodes.forEach((node) => {
                        if (node.nodeType === Node.ELEMENT_NODE && !isInitialized) {
                            const element = node;
                            // Check if this element or its children contain our buttons
                            if (element.id === 'tr-ar' || element.id === 'tr-en' || 
                                element.querySelector('#tr-ar') || element.querySelector('#tr-en')) {
                                console.log('🌐 MutationObserver detected language buttons');
                                attachLanguageListeners();
                            }
                        }
                    });
                }
            });
        });

        // Start observing the document body for changes
        observer.observe(document.body, {
            childList: true,
            subtree: true,
            attributes: false,
            characterData: false
        });

        // Fallback: disconnect observer after 30 seconds to prevent memory leaks
        setTimeout(() => {
            if (observer && !isInitialized) {
                console.warn('🌐 Language buttons not found after 30 seconds, disconnecting observer');
                observer.disconnect();
                observer = null;
            }
        }, 30000);
    };

    // Wait for DOM to be ready
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', initializeTranslation);
    } else {
        initializeTranslation();
    }

    // Also listen for jQuery ready if available
    if (typeof $ !== 'undefined') {
        $(document).ready(initializeTranslation);
    }

    // Re-initialize on SharePoint navigation events
    if (typeof window !== 'undefined' && window.location) {
        // Listen for popstate events (back/forward navigation)
        window.addEventListener('popstate', () => {
            console.log('🌐 Navigation detected, re-initializing translation...');
            // Reset initialization state and try again
            if (observer) {
                observer.disconnect();
                observer = null;
            }
            isInitialized = false;
            setTimeout(initializeTranslation, 100);
        });

        // Listen for hash changes (SPA navigation)
        window.addEventListener('hashchange', () => {
            console.log('🌐 Hash change detected, re-initializing translation...');
            if (observer) {
                observer.disconnect();
                observer = null;
            }
            isInitialized = false;
            setTimeout(initializeTranslation, 100);
        });
    }

    // RTL handling for Arabic pages
    const isArabic = window.location.href.toLowerCase().includes('/arabic');
    if (isArabic) {
        console.log('🌐 Arabic page detected, applying RTL styles...');
        
        const applyRTL = () => {
            const spCanvas = document.querySelector('.SPCanvas');
            if (!spCanvas) {
                // Use MutationObserver to wait for SPCanvas
                const rtlObserver = new MutationObserver(() => {
                    const canvas = document.querySelector('.SPCanvas');
                    if (canvas) {
                        rtlObserver.disconnect();
                        applyRTLStyles();
                    }
                });
                
                rtlObserver.observe(document.body, {
                    childList: true,
                    subtree: true
                });
                
                // Fallback timeout
                setTimeout(() => {
                    rtlObserver.disconnect();
                    applyRTLStyles();
                }, 5000);
                return;
            }
            
            applyRTLStyles();
        };

        const applyRTLStyles = () => {
            // Apply RTL direction
            document.documentElement.setAttribute("dir", "rtl");
            document.documentElement.setAttribute("lang", "ar");
            document.documentElement.classList.add("rtl");

            const body = document.body;
            body.setAttribute("dir", "rtl");
            body.setAttribute("lang", "ar");
            body.classList.add("ar");

            // Target known containers
            const rtlContainers = ['.header', '.SPCanvas', '.CanvasZone', '.ms-Grid', '#spPageCanvasContent'];
            rtlContainers.forEach(selector => {
                document.querySelectorAll(selector).forEach(el => {
                    el.setAttribute('dir', 'rtl');
                    el.classList.add('rtl');
                });
            });
            
            console.log('🌐 RTL styles applied successfully');
        };

        // Apply RTL after a short delay to ensure DOM is ready
        setTimeout(applyRTL, 300);
    }
})();
