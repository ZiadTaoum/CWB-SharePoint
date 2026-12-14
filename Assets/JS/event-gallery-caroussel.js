function initEventGallery() { 
    var $carousel1 = $('#galleryTrack');
    if (!$carousel1.length){
        return;
    }  

    // Detect RTL or LTR
    var isRTL = $('html').attr('lang') === 'ar' || 
                $('html').attr('dir') === 'rtl' || 
                $('body').css('direction') === 'rtl';

    // Initialize Owl Carousel
    $carousel1.owlCarousel({
        loop: false,
        margin: 10,
        nav: false,
        rtl: isRTL,
        responsive: {
            0: { items: 1.5 }, 
            600: { items: 2 },
            1000: { items: 2 },
            1400: { items: 2 },
            2000: { items: 2 }
        }
    });

    // Custom buttons
    var $prevBtn1 = $('.event-gallery-arrow--left');
    var $nextBtn1 = $('.event-gallery-arrow--right');

    // Enable by default
    $prevBtn1.prop('disabled', false);
    $nextBtn1.prop('disabled', false);

    // Get Owl API
    var owl = $carousel1.data('owl.carousel');

    // Update button states
    function updateButtons() {
        var current = owl.current();
        var total = owl.items().length - owl.settings.items; // last index visible

        if (isRTL) {
            // RTL → reverse behavior
            $prevBtn1.prop('disabled', current === total);
            $nextBtn1.prop('disabled', current === 0);
        } else {
            $prevBtn1.prop('disabled', current === 0);
            $nextBtn1.prop('disabled', current === total);
        }
    }

    // Initial state
    updateButtons();

    // Prev Click
    $prevBtn1.off('click').on('click', function(e) {
        e.preventDefault();
        if ($(this).prop("disabled")) return;

        // RTL swap
        $carousel1.trigger(isRTL ? 'next.owl.carousel' : 'prev.owl.carousel');
    });

    // Next Click
    $nextBtn1.off('click').on('click', function(e) {
        e.preventDefault();
        if ($(this).prop("disabled")) return;

        // RTL swap
        $carousel1.trigger(isRTL ? 'prev.owl.carousel' : 'next.owl.carousel');
    });

    // When slide changes → update disabled state
    $carousel1.on('changed.owl.carousel', function() {
        updateButtons();
    });
}

// Initialize when DOM is ready
$(document).ready(function () {
    initEventGallery();
});
