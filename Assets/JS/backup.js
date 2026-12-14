function initEventGallery() {
    var $carousel1 = $('#galleryTrack');
    if (!$carousel1.length){
        return;
    }  

    // Detect RTL or LTR
    var isRTL = $('html').attr('lang') === 'ar' || $('html').attr('dir') === 'rtl' || $('body').css('direction') === 'rtl';

    // Initialize Owl Carousel
    $carousel1.owlCarousel({
        loop: false, // infinite loop
        margin: 10,
        nav: false, 
        rtl: isRTL, 
        responsive: {
            0: { items: 1 },
            600: { items: 2 },
            1000: { items: 2 }
        }
    });

    // Custom buttons
    var $prevBtn1 = $('.event-gallery-arrow--left');
    var $nextBtn1 = $('.event-gallery-arrow--right');

    // Make sure arrows are always enabled
    $prevBtn1.prop('disabled', false).removeAttr('disabled');
    $nextBtn1.prop('disabled', false).removeAttr('disabled');

    // Bind clicks with RTL-aware logic
    $prevBtn1.off('click').on('click', function(e) {
        e.preventDefault();
        $carousel1.trigger(isRTL ? 'next.owl.carousel' : 'prev.owl.carousel'); 
        // ✅ swap in RTL
    });

    $nextBtn1.off('click').on('click', function(e) {
        e.preventDefault();
        $carousel1.trigger(isRTL ? 'prev.owl.carousel' : 'next.owl.carousel'); 
        // ✅ swap in RTL
    });

    // Keep re-enabling in case something tries to disable
    $carousel1.on('changed.owl.carousel', function() {
        $prevBtn1.prop('disabled', false).removeAttr('disabled');
        $nextBtn1.prop('disabled', false).removeAttr('disabled');
    });
}

// Initialize when DOM is ready
$(document).ready(function () {
    initEventGallery();
});
