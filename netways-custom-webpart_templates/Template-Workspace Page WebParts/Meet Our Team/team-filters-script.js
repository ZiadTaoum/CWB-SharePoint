/**
 * Meet Our Team Filter System
 * This script provides expandable accordion-style filtering for team members
 */

(function () {
    'use strict';

    // Wait for DOM to be ready
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', initTeamFilters);
    } else {
        initTeamFilters();
    }

    function initTeamFilters() {
        // Wait a bit for the webpart to render the items
        setTimeout(() => {
            const teamCards = document.querySelectorAll('.team-card');
            if (!teamCards.length) {
                console.log('No team cards found yet');
                return;
            }

            initializeFilterPanel();
            populateFilterOptions();
            attachFilterEvents();
            attachSearchEvents();
        }, 500);
    }

    function attachSearchEvents() {
        // Find the search input (it's rendered by React but we can still attach to it)
        const searchInput = document.querySelector('.search-input');
        if (searchInput) {
            searchInput.addEventListener('input', (e) => {
                applyFilters();
            });
            console.log('✅ Team search input event listener attached');
        }
    }

    function initializeFilterPanel() {
        const toggleBtn = document.getElementById('teamFiltersToggle');
        const filtersDropdown = document.getElementById('teamFiltersContent');

        if (!toggleBtn || !filtersDropdown) return;

        // Toggle main dropdown
        toggleBtn.addEventListener('click', (e) => {
            e.stopPropagation();
            const isOpen = filtersDropdown.classList.contains('open');
            
            if (isOpen) {
                filtersDropdown.classList.remove('open');
                toggleBtn.classList.remove('active');
            } else {
                filtersDropdown.classList.add('open');
                toggleBtn.classList.add('active');
            }
        });

        // Close dropdown when clicking outside
        document.addEventListener('click', (e) => {
            if (!filtersDropdown.contains(e.target) && !toggleBtn.contains(e.target)) {
                filtersDropdown.classList.remove('open');
                toggleBtn.classList.remove('active');
            }
        });

        // Initialize accordion headers
        const accordionHeaders = document.querySelectorAll('.accordion-header');
        accordionHeaders.forEach(header => {
            header.addEventListener('click', (e) => {
                e.stopPropagation();
                toggleAccordion(header);
            });
        });
    }

    function toggleAccordion(header) {
        const section = header.dataset.section;
        const content = header.nextElementSibling;
        const isOpen = content.classList.contains('open');

        if (isOpen) {
            content.classList.remove('open');
            header.classList.remove('active');
        } else {
            content.classList.add('open');
            header.classList.add('active');
        }
    }

    function populateFilterOptions() {
        const teamCards = document.querySelectorAll('.team-card');
        
        // Collect unique function values
        const functions = new Set();

        teamCards.forEach(card => {
            const functionValue = card.getAttribute('data-function');
            if (functionValue) functions.add(functionValue);
        });

        // Populate Function checkboxes
        const functionList = document.getElementById('functionList');
        if (functionList) {
            // Add "All" option
            functionList.innerHTML = `
                <label class="checkbox-item">
                    <input type="checkbox" value="All" class="filter-checkbox function-checkbox" data-filter="function" checked>
                    <span>All Functions</span>
                </label>
            `;
            
            Array.from(functions).sort().forEach(func => {
                const label = document.createElement('label');
                label.className = 'checkbox-item';
                label.innerHTML = `
                    <input type="checkbox" value="${func}" class="filter-checkbox function-checkbox" data-filter="function">
                    <span>${func}</span>
                `;
                functionList.appendChild(label);
            });
        }
    }

    function attachFilterEvents() {
        // All filter checkboxes
        const filterCheckboxes = document.querySelectorAll('.filter-checkbox');
        filterCheckboxes.forEach(checkbox => {
            checkbox.addEventListener('change', handleCheckboxChange);
        });

        // Clear filters button
        const clearBtn = document.getElementById('clearTeamFiltersBtn');
        if (clearBtn) {
            clearBtn.addEventListener('click', clearAllFilters);
        }
    }

    function handleCheckboxChange(event) {
        const checkbox = event.target;
        const filterType = checkbox.dataset.filter;
        const value = checkbox.value;

        // Get all checkboxes of the same type
        const allCheckboxes = document.querySelectorAll(`.${filterType}-checkbox`);
        const allCheckbox = Array.from(allCheckboxes).find(cb => cb.value === 'All');

        if (value === 'All') {
            // If "All" is checked, check all others
            allCheckboxes.forEach(cb => {
                cb.checked = checkbox.checked;
            });
        } else {
            // If any specific item is unchecked, uncheck "All"
            if (!checkbox.checked && allCheckbox) {
                allCheckbox.checked = false;
            }
            
            // If all specific items are checked, check "All"
            const specificCheckboxes = Array.from(allCheckboxes).filter(cb => cb.value !== 'All');
            const allSpecificChecked = specificCheckboxes.every(cb => cb.checked);
            if (allSpecificChecked && allCheckbox) {
                allCheckbox.checked = true;
            }
        }

        applyFilters();
    }

    function applyFilters() {
        const teamCards = document.querySelectorAll('.team-card');
        
        // Get search value
        const searchInput = document.querySelector('.search-input');
        const searchValue = searchInput ? searchInput.value.toLowerCase().trim() : '';
        
        // Get selected functions
        const selectedFunctions = getSelectedValues('function-checkbox');
        const allFunctionsSelected = selectedFunctions.includes('All') || selectedFunctions.length === 0;

        let visibleCount = 0;

        teamCards.forEach(card => {
            const cardFunction = card.getAttribute('data-function') || '';
            const cardJobTitle = card.getAttribute('data-job-title') || '';
            
            // Get all text content for search
            const cardName = (card.querySelector('.team-name')?.textContent || '').toLowerCase();
            const cardJob = (card.querySelector('.team-job-title')?.textContent || '').toLowerCase();
            const cardDescription = (card.querySelector('.team-description')?.textContent || '').toLowerCase();
            const cardEmail = (card.querySelector('.contact-email')?.textContent || '').toLowerCase();
            const cardPhone = (card.querySelector('.contact-phone')?.textContent || '').toLowerCase();
            const cardText = cardName + ' ' + cardJob + ' ' + cardDescription + ' ' + cardEmail + ' ' + cardPhone + ' ' + cardFunction.toLowerCase();

            // Check search match
            const matchesSearch = !searchValue || cardText.includes(searchValue);

            // Check function filter
            const matchesFunction = allFunctionsSelected || selectedFunctions.includes(cardFunction);

            const shouldShow = matchesSearch && matchesFunction;

            if (shouldShow) {
                card.style.display = '';
                visibleCount++;
            } else {
                card.style.display = 'none';
            }
        });

        // Show message if no results
        console.log(`Showing ${visibleCount} of ${teamCards.length} team members`);
    }

    function getSelectedValues(checkboxClass) {
        const checkboxes = document.querySelectorAll(`.${checkboxClass}:checked`);
        return Array.from(checkboxes).map(cb => cb.value);
    }

    function clearAllFilters() {
        // Check all "All" checkboxes
        const allCheckboxes = document.querySelectorAll('.filter-checkbox[value="All"]');
        allCheckboxes.forEach(checkbox => {
            checkbox.checked = true;
            // Trigger change event to update related checkboxes
            const changeEvent = new Event('change');
            checkbox.dispatchEvent(changeEvent);
        });

        // Show all team members
        const teamCards = document.querySelectorAll('.team-card');
        teamCards.forEach(card => {
            card.style.display = '';
        });
    }

})();
