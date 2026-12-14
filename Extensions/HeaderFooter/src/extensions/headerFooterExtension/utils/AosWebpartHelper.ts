/**
 * Utility to automatically add AOS (Animate On Scroll) attributes to SharePoint webparts
 */

import * as AOS from 'aos';

/**
 * SharePoint webpart container selectors
 * These are the common selectors for SharePoint webpart containers
 */
const WEBPART_SELECTORS = [
  '.ControlZone.ControlZone--clean', // Divs with both ControlZone and ControlZone--clean classes
  '[data-automation-id="CanvasControl"]' // CanvasControl elements (also present in webpart divs)
];

/**
 * Options for adding AOS to webparts
 */
export interface IAosWebpartOptions {
  /** AOS animation type (default: 'fade-up') */
  animation?: string;
  /** Delay in milliseconds (default: 0) */
  delay?: number;
  /** Duration in milliseconds (default: 800) */
  duration?: number;
  /** Whether to skip elements that already have data-aos attribute */
  skipExisting?: boolean;
  /** Custom selector to target specific webparts (optional) */
  customSelector?: string;
}

/**
 * Add AOS attributes to all SharePoint webpart containers
 * @param options Configuration options for AOS attributes
 * @returns Number of webparts that were updated
 */
export function addAosToWebparts(options: IAosWebpartOptions = {}): number {
  const {
    animation = 'fade-up',
    delay = 0,
    duration = 800,
    skipExisting = true,
    customSelector
  } = options;

  let count = 0;
  const selectors = customSelector ? [customSelector] : WEBPART_SELECTORS;

  selectors.forEach(selector => {
    const elements = document.querySelectorAll(selector);
    
    elements.forEach((element: Element) => {
      const htmlElement = element as HTMLElement;
      
      // Skip if already has data-aos and skipExisting is true
      if (skipExisting && htmlElement.hasAttribute('data-aos')) {
        return;
      }

      // Add AOS attributes
      htmlElement.setAttribute('data-aos', animation);
      
      if (delay > 0) {
        htmlElement.setAttribute('data-aos-delay', delay.toString());
      }
      
      if (duration !== 800) {
        htmlElement.setAttribute('data-aos-duration', duration.toString());
      }

      count++;
    });
  });

  // console.log(`✅ [AOS] Added data-aos to ${count} webpart(s)`);
  
  // Only refresh if AOS is already initialized AND we added new elements
  if (count > 0 && typeof AOS !== 'undefined' && AOS.refresh) {
    AOS.refresh();
  }
  
  return count;
}

/**
 * Watch for new webparts and automatically add AOS attributes
 * Uses MutationObserver to detect dynamically added webparts
 * @param options Configuration options for AOS attributes
 * @returns MutationObserver instance (can be used to disconnect later)
 */
export function watchAndAddAosToWebparts(
  options: IAosWebpartOptions = {}
): MutationObserver {
  // Add to existing webparts immediately
  addAosToWebparts(options);

  // Watch for new webparts
  const observer = new MutationObserver((mutations) => {
    let hasNewWebparts = false;

    mutations.forEach((mutation) => {
      if (mutation.addedNodes.length > 0) {
        mutation.addedNodes.forEach((node) => {
          if (node.nodeType === Node.ELEMENT_NODE) {
            const element = node as HTMLElement;
            
            // Check if the added node or its children match webpart selectors
            const selectors = options.customSelector 
              ? [options.customSelector] 
              : WEBPART_SELECTORS;
            
            selectors.forEach(selector => {
              if (element.matches && element.matches(selector)) {
                hasNewWebparts = true;
              }
              
              // Also check children
              const children = element.querySelectorAll(selector);
              if (children.length > 0) {
                hasNewWebparts = true;
              }
            });
          }
        });
      }
    });

    // If new webparts detected, add AOS attributes
    if (hasNewWebparts) {
      setTimeout(() => {
        addAosToWebparts(options);
        // AOS.refresh() is called inside addAosToWebparts
      }, 100);
    }
  });

  // Start observing
  observer.observe(document.body, {
    childList: true,
    subtree: true
  });

  // console.log('✅ [AOS] Watching for new webparts and adding AOS attributes');
  return observer;
}

/**
 * Remove AOS attributes from all webparts
 * @returns Number of webparts that were updated
 */
export function removeAosFromWebparts(): number {
  let count = 0;
  
  WEBPART_SELECTORS.forEach(selector => {
    const elements = document.querySelectorAll(selector);
    
    elements.forEach((element: Element) => {
      const htmlElement = element as HTMLElement;
      
      if (htmlElement.hasAttribute('data-aos')) {
        htmlElement.removeAttribute('data-aos');
        htmlElement.removeAttribute('data-aos-delay');
        htmlElement.removeAttribute('data-aos-duration');
        count++;
      }
    });
  });

  // console.log(`✅ [AOS] Removed AOS attributes from ${count} webpart(s)`);
  return count;
}

