/**
 * Clinical Trial Infrastructure Filter System
 * This script provides accordion-style filtering for infrastructure listings
 */

(function () {
    'use strict';

    // Wait for DOM to be ready
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', initInfrastructureFilters);
    } else {
        initInfrastructureFilters();
    }

    function initInfrastructureFilters() {
        // Wait a bit for the webpart to render the items
        setTimeout(() => {
            const infrastructureCards = document.querySelectorAll('.infrastructure-card');
            if (!infrastructureCards.length) {
                console.log('No infrastructure cards found yet');
                return;
            }

            initializeFilterPanel();
            populateFilterOptions();
            attachFilterEvents();
        }, 500);
    }

    function initializeFilterPanel() {
        const toggleBtn = document.getElementById('infrastructureFiltersToggle');
        const filtersDropdown = document.getElementById('infrastructureFiltersContent');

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
        const accordionHeaders = document.querySelectorAll('#infrastructureFiltersContent .accordion-header');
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
        const infrastructureCards = document.querySelectorAll('.infrastructure-card');
        
        // Collect unique values
        const facilityTypes = new Set();
        const locations = new Set();
        const accessRestrictions = new Set();

        infrastructureCards.forEach(card => {
            const facilityType = card.getAttribute('data-facility-type');
            const location = card.getAttribute('data-location');
            const access = card.getAttribute('data-access');

            if (facilityType) facilityTypes.add(facilityType);
            if (location) locations.add(location);
            if (access) accessRestrictions.add(access);
        });

        // Populate Facility Type checkboxes
        const facilityTypeList = document.getElementById('facilityTypeList');
        if (facilityTypeList) {
            // Add "All" option
            facilityTypeList.innerHTML = `
                <label class="checkbox-item">
                    <input type="checkbox" value="All" class="filter-checkbox facility-type-checkbox" data-filter="facilityType" checked>
                    <span>All Types</span>
                </label>
            `;
            
            Array.from(facilityTypes).sort().forEach(type => {
                const label = document.createElement('label');
                label.className = 'checkbox-item';
                label.innerHTML = `
                    <input type="checkbox" value="${type}" class="filter-checkbox facility-type-checkbox" data-filter="facilityType">
                    <span>${type}</span>
                `;
                facilityTypeList.appendChild(label);
            });
        }

        // Populate Location checkboxes
        const locationList = document.getElementById('locationCheckboxList');
        if (locationList) {
            // Add "All" option
            locationList.innerHTML = `
                <label class="checkbox-item">
                    <input type="checkbox" value="All" class="filter-checkbox location-checkbox" data-filter="location" checked>
                    <span>All Locations</span>
                </label>
            `;
            
            Array.from(locations).sort().forEach(location => {
                const label = document.createElement('label');
                label.className = 'checkbox-item';
                label.innerHTML = `
                    <input type="checkbox" value="${location}" class="filter-checkbox location-checkbox" data-filter="location">
                    <span>${location}</span>
                `;
                locationList.appendChild(label);
            });
        }

        // Populate Access Restrictions checkboxes
        const accessList = document.getElementById('accessCheckboxList');
        if (accessList) {
            // Add "All" option
            accessList.innerHTML = `
                <label class="checkbox-item">
                    <input type="checkbox" value="All" class="filter-checkbox access-checkbox" data-filter="access" checked>
                    <span>All Access Levels</span>
                </label>
            `;
            
            Array.from(accessRestrictions).sort().forEach(access => {
                const label = document.createElement('label');
                label.className = 'checkbox-item';
                label.innerHTML = `
                    <input type="checkbox" value="${access}" class="filter-checkbox access-checkbox" data-filter="access">
                    <span>${access}</span>
                `;
                accessList.appendChild(label);
            });
        }
    }

    function attachFilterEvents() {
        // All filter checkboxes
        const filterCheckboxes = document.querySelectorAll('.infrastructure-filters-panel .filter-checkbox');
        filterCheckboxes.forEach(checkbox => {
            checkbox.addEventListener('change', handleCheckboxChange);
        });

        // Clear filters button
        const clearBtn = document.getElementById('clearInfrastructureFiltersBtn');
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
        const infrastructureCards = document.querySelectorAll('.infrastructure-card');
        
        // Get selected facility types
        const selectedFacilityTypes = getSelectedValues('facility-type-checkbox');
        const allFacilityTypesSelected = selectedFacilityTypes.includes('All') || selectedFacilityTypes.length === 0;

        // Get selected locations
        const selectedLocations = getSelectedValues('location-checkbox');
        const allLocationsSelected = selectedLocations.includes('All') || selectedLocations.length === 0;

        // Get selected access restrictions
        const selectedAccess = getSelectedValues('access-checkbox');
        const allAccessSelected = selectedAccess.includes('All') || selectedAccess.length === 0;

        let visibleCount = 0;

        infrastructureCards.forEach(card => {
            const cardFacilityType = card.getAttribute('data-facility-type') || '';
            const cardLocation = card.getAttribute('data-location') || '';
            const cardAccess = card.getAttribute('data-access') || '';

            // Check all filter conditions
            const matchesFacilityType = allFacilityTypesSelected || selectedFacilityTypes.includes(cardFacilityType);
            const matchesLocation = allLocationsSelected || selectedLocations.includes(cardLocation);
            const matchesAccess = allAccessSelected || selectedAccess.includes(cardAccess);

            const shouldShow = matchesFacilityType && matchesLocation && matchesAccess;

            if (shouldShow) {
                card.style.display = '';
                visibleCount++;
            } else {
                card.style.display = 'none';
            }
        });

        // Show message if no results
        console.log(`Showing ${visibleCount} of ${infrastructureCards.length} infrastructure facilities`);
    }

    function getSelectedValues(checkboxClass) {
        const checkboxes = document.querySelectorAll(`.${checkboxClass}:checked`);
        return Array.from(checkboxes).map(cb => cb.value);
    }

    function clearAllFilters() {
        // Check all "All" checkboxes
        const allCheckboxes = document.querySelectorAll('.infrastructure-filters-panel .filter-checkbox[value="All"]');
        allCheckboxes.forEach(checkbox => {
            checkbox.checked = true;
            // Trigger change event to update related checkboxes
            const changeEvent = new Event('change');
            checkbox.dispatchEvent(changeEvent);
        });

        // Show all infrastructure cards
        const infrastructureCards = document.querySelectorAll('.infrastructure-card');
        infrastructureCards.forEach(card => {
            card.style.display = '';
        });
    }

})();

