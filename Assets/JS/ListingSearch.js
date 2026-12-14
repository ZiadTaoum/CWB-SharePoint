function setupListingSearch({ apiUrl }) {
  const form = document.querySelector('.listing-search-form');
  const input = form?.querySelector('input[type="search"]');
  const resultsContainer = document.querySelector('.listing-search-results');

  if (!form || !input || !resultsContainer) {
    console.warn('⚠️ listing-search: Required elements not found.');
    return;
  }

  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    const query = input.value.trim();

    // Optional: show loading indicator
    resultsContainer.innerHTML = `<p class="text-center">🔍 Searching...</p>`;

    try {
      const response = await fetch(`${apiUrl}?search=${encodeURIComponent(query)}`, {
        method: 'GET',
        headers: {
          'Accept': 'application/json'
        }
      });

      if (!response.ok) throw new Error('Network response was not ok');

      const data = await response.json();
      if (!Array.isArray(data) || data.length === 0) {
        resultsContainer.innerHTML = `<p class="text-center">No results found.</p>`;
        return;
      }

      // Replace this with your actual template renderer if needed
      const html = data.map(item => `
        <div class="all-quick-link">
          <div class="all-quick-link-top d-flex justify-content-between w-100">
            <span class="quick-link-icon">
              <img src="${item.SVG}" alt="">
            </span>
            <span class="quick-link-fav" onclick="likeAndDislike(${item.ID})">
              <svg width="22" height="20" viewBox="0 0 22 20" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M18 12C19.49 10.54 21 8.79 21 6.5C21 5.04131 20.4205 3.64236 19.3891 2.61091C18.3576 1.57946 16.9587 1 15.5 1C13.74 1 12.5 1.5 11 3C9.5 1.5 8.26 1 6.5 1C5.04131 1 3.64236 1.57946 2.61091 2.61091C1.57946 3.64236 1 5.04131 1 6.5C1 8.8 2.5 10.55 4 12L11 19L18 12Z" stroke="#003366" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
            </span>
          </div>

          <a href="${item.Link}" class="all-quick-link-text hide-ar" style="color: #003366;">${item.Title}</a>
          <a href="${item.Link}" class="allquick-link-text hide-en" style="color: #003366;">${item.Arabic_Title}</a>
          <span class="d-none usersLiked" id="usersLiked${item.ID}">${item.UsersLiked}</span>
        </div>
      `).join('');

      resultsContainer.innerHTML = html;

    } catch (err) {
      console.error('❌ listing-search error:', err);
      resultsContainer.innerHTML = `<p class="text-danger text-center">Error loading results.</p>`;
    }
  });
}

// ✅ Auto-init this listing-search
setupListingSearch({
  apiUrl: "/sites/DubaiHealth/English/_api/web/lists/getbytitle('Quick Links')/items"
});
