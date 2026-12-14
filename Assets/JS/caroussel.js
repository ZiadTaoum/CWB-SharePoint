function initCelebrateGallery() {
    // Select the carousel by ID
    var $carousel = $('#TeamCelebration');
    if (!$carousel.length) return;

    // Detect RTL or LTR
    var isRTL = $('html').attr('lang') === 'ar' || $('html').attr('dir') === 'rtl' || $('body').css('direction') === 'rtl';

    // Initialize Owl Carousel
    $carousel.owlCarousel({
        loop: false, // set true if you want infinite loop
        margin: 10,
        nav: false, // disable default nav
        dots: false,
        rtl: isRTL, // ✅ only true in Arabic
        responsive: {
            0: { items: 1 },
            600: { items: 2 },
            1000: { items: 5 },
        }
    });

    // Select the custom buttons by ID
    var $prevBtn = $('#prevBtnCel');
    var $nextBtn = $('#nextBtnCel');

    // Bind click events
    $prevBtn.off('click').on('click', function(e) {
        e.preventDefault();
        $carousel.trigger(isRTL ? 'next.owl.carousel' : 'prev.owl.carousel'); 
        // ✅ swap for RTL
    });

    $nextBtn.off('click').on('click', function(e) {
        e.preventDefault();
        $carousel.trigger(isRTL ? 'prev.owl.carousel' : 'next.owl.carousel'); 
        // ✅ swap for RTL
    });

}

// Initialize when DOM is ready
$(document).ready(function () {
    initCelebrateGallery();
});
