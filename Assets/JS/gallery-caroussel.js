function initEventGallery() {
    var $carousel1 = $('#galleryTrack');
    if (!$carousel1.length) return;

    var isRTL = $('html').attr('lang') === 'ar' ||
                $('html').attr('dir') === 'rtl' ||
                $('body').css('direction') === 'rtl';

    $carousel1.owlCarousel({
        loop: false,
        margin: 10,
        nav: false,
        rtl: isRTL,
        responsive: {
            0: { items: 1 },
            600: { items: 2 },
            1000: { items: 2 }
        }
    });

    var $prevBtn = $('.event-gallery-arrow--left');
    var $nextBtn = $('.event-gallery-arrow--right');

    // Enable by default
    $prevBtn.prop("disabled", false);
    $nextBtn.prop("disabled", false);

    // Helper function: update buttons state
    function updateButtons() {
        var carousel = $carousel1.data('owl.carousel');
        if (!carousel) return;

        var current = carousel.current();
        var total = carousel.items().length - carousel.settings.items; // last slide index

        if (isRTL) {
            // RTL reversing logic
            $prevBtn.prop("disabled", current === total); // prev goes forward
            $nextBtn.prop("disabled", current === 0);     // next goes backward
        } else {
            $prevBtn.prop("disabled", current === 0);
            $nextBtn.prop("disabled", current === total);
        }
    }

    // Initial check
    updateButtons();

    // Prev Click
    $prevBtn.off("click").on("click", function (e) {
        e.preventDefault();
        if ($(this).prop("disabled")) return;

        $carousel1.trigger(isRTL ? 'next.owl.carousel' : 'prev.owl.carousel');
    });

    // Next Click
    $nextBtn.off("click").on("click", function (e) {
        e.preventDefault();
        if ($(this).prop("disabled")) return;

        $carousel1.trigger(isRTL ? 'prev.owl.carousel' : 'next.owl.carousel');
    });

    // Update on change
    $carousel1.on("changed.owl.carousel", function () {
        updateButtons();
    });
}

$(document).ready(function () {
    initEventGallery();
});
