/**
 * Clinical Trials Accordion Filter System
 * This script provides expandable accordion-style filtering
 */

(function () {
    'use strict';

    // Wait for DOM to be ready
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', initTrialsFilters);
    } else {
        initTrialsFilters();
    }

    function initTrialsFilters() {
        // Wait a bit for the webpart to render the items
        setTimeout(() => {
            const trialCards = document.querySelectorAll('.trial-card');
            if (!trialCards.length) {
                console.log('No trial cards found yet');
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
            console.log('✅ Search input event listener attached');
        }
    }

    function initializeFilterPanel() {
        const toggleBtn = document.getElementById('trialsFiltersToggle');
        const filtersDropdown = document.getElementById('trialsFiltersContent');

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
        const trialCards = document.querySelectorAll('.trial-card');
        
        // Collect unique values
        const therapeuticAreas = new Set();
        const pis = new Set();
        const phases = new Set();
        const sponsors = new Set();

        trialCards.forEach(card => {
            const area = card.getAttribute('data-therapeutic-area');
            const pi = card.getAttribute('data-pi');
            const phase = card.getAttribute('data-phase');
            const sponsor = card.getAttribute('data-sponsor');

            if (area) therapeuticAreas.add(area);
            if (pi) pis.add(pi);
            if (phase) phases.add(phase);
            if (sponsor) sponsors.add(sponsor);
        });

        // Populate Disease Area checkboxes
        const diseaseAreaList = document.getElementById('diseaseAreaList');
        if (diseaseAreaList) {
            // Add "All" option
            diseaseAreaList.innerHTML = `
                <label class="checkbox-item">
                    <input type="checkbox" value="All" class="filter-checkbox area-checkbox" data-filter="area" checked>
                    <span>All Areas</span>
                </label>
            `;
            
            Array.from(therapeuticAreas).sort().forEach(area => {
                const label = document.createElement('label');
                label.className = 'checkbox-item';
                label.innerHTML = `
                    <input type="checkbox" value="${area}" class="filter-checkbox area-checkbox" data-filter="area">
                    <span>${area}</span>
                `;
                diseaseAreaList.appendChild(label);
            });
        }

        // Populate PI checkboxes
        const piList = document.getElementById('piCheckboxList');
        if (piList) {
            // Add "All" option
            piList.innerHTML = `
                <label class="checkbox-item">
                    <input type="checkbox" value="All" class="filter-checkbox pi-checkbox" data-filter="pi" checked>
                    <span>All PIs</span>
                </label>
            `;
            
            Array.from(pis).sort().forEach(pi => {
                const label = document.createElement('label');
                label.className = 'checkbox-item';
                label.innerHTML = `
                    <input type="checkbox" value="${pi}" class="filter-checkbox pi-checkbox" data-filter="pi">
                    <span>${pi}</span>
                `;
                piList.appendChild(label);
            });
        }

        // Populate Phase checkboxes
        const phasesList = document.getElementById('phasesCheckboxList');
        if (phasesList) {
            Array.from(phases).sort().forEach(phase => {
                const label = document.createElement('label');
                label.className = 'checkbox-item';
                label.innerHTML = `
                    <input type="checkbox" value="${phase}" class="filter-checkbox phase-checkbox" data-filter="phase">
                    <span>${phase}</span>
                `;
                phasesList.appendChild(label);
            });
        }

        // Populate Sponsor checkboxes
        const sponsorList = document.getElementById('sponsorCheckboxList');
        if (sponsorList) {
            Array.from(sponsors).sort().forEach(sponsor => {
                const label = document.createElement('label');
                label.className = 'checkbox-item';
                label.innerHTML = `
                    <input type="checkbox" value="${sponsor}" class="filter-checkbox sponsor-checkbox" data-filter="sponsor">
                    <span>${sponsor}</span>
                `;
                sponsorList.appendChild(label);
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
        const clearBtn = document.getElementById('clearFiltersBtn');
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
        const trialCards = document.querySelectorAll('.trial-card');
        
        // Get search value
        const searchInput = document.querySelector('.search-input');
        const searchValue = searchInput ? searchInput.value.toLowerCase().trim() : '';
        
        // Get selected areas
        const selectedAreas = getSelectedValues('area-checkbox');
        const allAreasSelected = selectedAreas.includes('All') || selectedAreas.length === 0;

        // Get selected PIs
        const selectedPIs = getSelectedValues('pi-checkbox');
        const allPIsSelected = selectedPIs.includes('All') || selectedPIs.length === 0;

        // Get selected phases
        const selectedPhases = getSelectedValues('phase-checkbox');
        const allPhasesSelected = selectedPhases.includes('All') || selectedPhases.length === 0;

        // Get selected sponsors
        const selectedSponsors = getSelectedValues('sponsor-checkbox');
        const allSponsorsSelected = selectedSponsors.includes('All') || selectedSponsors.length === 0;

        // Get selected statuses
        const selectedStatuses = getSelectedValues('status-checkbox');
        const allStatusesSelected = selectedStatuses.includes('All') || selectedStatuses.length === 0;

        let visibleCount = 0;

        trialCards.forEach(card => {
            const cardArea = card.getAttribute('data-therapeutic-area') || '';
            const cardPI = card.getAttribute('data-pi') || '';
            const cardPhase = card.getAttribute('data-phase') || '';
            const cardSponsor = card.getAttribute('data-sponsor') || '';
            
            // Get status from badge
            const statusBadge = card.querySelector('.trial-status-badge');
            const cardStatus = statusBadge ? statusBadge.textContent.trim() : '';

            // Get all text content for search
            const cardTitle = (card.querySelector('.trial-title')?.textContent || '').toLowerCase();
            const cardDescription = (card.querySelector('.trial-description')?.textContent || '').toLowerCase();
            const cardText = cardTitle + ' ' + cardDescription + ' ' + cardPI.toLowerCase() + ' ' + cardArea.toLowerCase();

            // Check search match
            const matchesSearch = !searchValue || cardText.includes(searchValue);

            // Check all filter conditions
            const matchesArea = allAreasSelected || selectedAreas.includes(cardArea);
            const matchesPI = allPIsSelected || selectedPIs.includes(cardPI);
            const matchesPhase = allPhasesSelected || selectedPhases.includes(cardPhase);
            const matchesSponsor = allSponsorsSelected || selectedSponsors.includes(cardSponsor);
            const matchesStatus = allStatusesSelected || selectedStatuses.some(status => cardStatus.includes(status));

            const shouldShow = matchesSearch && matchesArea && matchesPI && matchesPhase && matchesSponsor && matchesStatus;

            if (shouldShow) {
                card.style.display = '';
                visibleCount++;
            } else {
                card.style.display = 'none';
            }
        });

        // Show message if no results
        console.log(`Showing ${visibleCount} of ${trialCards.length} trials`);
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

        // Show all trials
        const trialCards = document.querySelectorAll('.trial-card');
        trialCards.forEach(card => {
            card.style.display = '';
        });
    }

})();
