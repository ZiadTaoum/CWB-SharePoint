    class NewsSlider {
        constructor() {
            this.slider = document.getElementById('newsSlider');
            this.dots = document.querySelectorAll('.news-dot');
            this.currentSlide = 0;
            this.totalSlides = this.dots.length;
            this.autoSlideInterval = null;

            this.init();
        }

        init() {
            // Add click events to dots
            this.dots.forEach((dot, index) => {
                dot.addEventListener('click', () => this.goToSlide(index));
            });

            // Start auto-sliding
            this.startAutoSlide();

            // Pause auto-slide on hover
            this.slider.parentElement.addEventListener('mouseenter', () => this.stopAutoSlide());
            this.slider.parentElement.addEventListener('mouseleave', () => this.startAutoSlide());
        }

        goToSlide(slideIndex) {
            // Update current slide
            this.currentSlide = slideIndex;

            // Calculate transform value
            const translateX = -(slideIndex * 20); // 20% per slide

            // Apply transform
            this.slider.style.transform = `translateX(${translateX}%)`;

            // Update active dot
            this.updateActiveDot();
        }

        updateActiveDot() {
            this.dots.forEach((dot, index) => {
                if (index === this.currentSlide) {
                    dot.classList.add('active');
                } else {
                    dot.classList.remove('active');
                }
            });
        }

        nextSlide() {
            const nextIndex = (this.currentSlide + 1) % this.totalSlides;
            this.goToSlide(nextIndex);
        }

        startAutoSlide() {
            this.stopAutoSlide(); // Clear any existing interval
            this.autoSlideInterval = setInterval(() => {
                this.nextSlide();
            }, 4000); // Change slide every 4 seconds
        }

        stopAutoSlide() {
            if (this.autoSlideInterval) {
                clearInterval(this.autoSlideInterval);
                this.autoSlideInterval = null;
            }
        }
    }

    // Initialize the slider when the page loads
    document.addEventListener('DOMContentLoaded', () => {
        new NewsSlider();
    });