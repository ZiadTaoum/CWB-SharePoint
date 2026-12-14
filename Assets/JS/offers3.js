function initOffersCarousel() {
    // Select the carousel by ID
    var $carousel = $('#offersCarousel');
    if (!$carousel.length) return;

    // Ensure only the first item/indicator is active to avoid stacked items
    var $items = $carousel.find('.carousel-item');
    if ($items.length) {
        $items.removeClass('active');
        $items.first().addClass('active');
    }

    var $indicators = $carousel.find('.carousel-indicators [data-bs-target="#offersCarousel"], .carousel-indicators button');
    if ($indicators.length) {
        $indicators.removeClass('active').removeAttr('aria-current');
        $indicators.first().addClass('active').attr('aria-current', 'true');
    }


    // Initialize Bootstrap Carousel
    $carousel.carousel({
        interval: 3000,
        pause: 'hover',
        wrap: true
    });
}

// Initialize when DOM is ready
$(document).ready(function () {
    initOffersCarousel();
});