$(document).ready(function () {
    const isArabic = window.location.href.toLowerCase().includes('/ar');
    if (!isArabic) return;

    let retryCount = 0;
    const maxRetries = 10;

    const applyRTL = () => {
        const spCanvas = document.querySelector('.SPCanvas');
        if (!spCanvas && retryCount < maxRetries) {
            retryCount++;
            setTimeout(applyRTL, 300); // Retry every 300ms
            return;
        }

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
    };

    setTimeout(applyRTL, 300); // Initial delay
});
