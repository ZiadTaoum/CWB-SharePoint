import * as React from 'react';
import styles from './LatestNewsBanner.module.scss';
import type { ILatestNewsBannerProps } from './ILatestNewsBannerProps';
import { useEffect, useState, useRef } from 'react';

interface INewsItem {
  Id: number;
  ArabicTitle: string;
  EnglishTitle: string;
  ArabicDescription: string;
  EnglishDescription: string;
  Image: string;
  NavigationLink: string;
  PublishDate: string;
  ShowInHomePage: boolean;
}

const LatestNewsBanner: React.FC<ILatestNewsBannerProps> = ({ sp, isArabic, listTitle }) => {
  const [newsItems, setNewsItems] = useState<INewsItem[]>([]);
  const [currentIndex, setCurrentIndex] = useState(0);
  const timerRef = useRef<NodeJS.Timeout | null>(null);

  useEffect(() => {
    const fetchNewsItems = async () => {
      try {
        const items: INewsItem[] = await sp.web.lists.getByTitle(listTitle).items
          .filter('ShowInHomePage eq 1')
          .orderBy('PublishDate', false)
          .select('Id,ArabicTitle,EnglishTitle,ArabicDescription,EnglishDescription,Image,NavigationLink,PublishDate,ShowInHomePage')();
        setNewsItems(items);
      } catch (err) {
        console.error('Failed to fetch news items', err);
      }
    };
    if (listTitle) {
      fetchNewsItems();
    }
  }, [sp, listTitle]);

  useEffect(() => {
    timerRef.current = setInterval(() => {
      setCurrentIndex((prev) => (prev === newsItems.length - 1 ? 0 : prev + 1));
    }, 7000);

    return () => {
      if (timerRef.current) clearInterval(timerRef.current);
    };
  }, [newsItems]);

  const handlePrev = () => {
    if (timerRef.current) clearInterval(timerRef.current);
    setCurrentIndex((prev) => (prev === 0 ? newsItems.length - 1 : prev - 1));
  };

  const handleNext = () => {
    if (timerRef.current) clearInterval(timerRef.current);
    setCurrentIndex((prev) => (prev === newsItems.length - 1 ? 0 : prev + 1));
  };

  const getSlideCounter = () => {
    const current = String(currentIndex + 1).padStart(2, '0');
    const total = String(newsItems.length).padStart(2, '0');
    return `${current}/${total}`;
  };

  const getNextIndex = () => {
    return currentIndex === newsItems.length - 1 ? 0 : currentIndex + 1;
  };

  if (newsItems.length === 0) {
    return null;
  }

  const nextIndex = getNextIndex();

  return (
    <section className={styles.latestNewsBanner}>
      <div className={styles.carouselContainer}>
        <div className={styles.active}>
          {/* Vertical preview image (left) */}
          <div className={styles.verticalImageContainer}>
            <img 
              src={newsItems[nextIndex]?.Image || "/api/placeholder/800/600"} 
              alt={isArabic ? newsItems[nextIndex]?.ArabicTitle : newsItems[nextIndex]?.EnglishTitle} 
              className={styles.verticalImage}
            />
          </div>
          
          {/* Main image with title (right) */}
          <div className={styles.imageContainer}>
          <h2 className={styles.title}>
              {isArabic ? newsItems[currentIndex]?.ArabicTitle : newsItems[currentIndex]?.EnglishTitle}
            </h2>
            <img 
              src={newsItems[currentIndex]?.Image || "/api/placeholder/800/600"} 
              alt={isArabic ? newsItems[currentIndex]?.ArabicTitle : newsItems[currentIndex]?.EnglishTitle} 
              className={styles.image}
            />

          </div>
        </div>
        
        <div className={styles.slideCounter}>
          {getSlideCounter()}
        </div>
        
        {newsItems.length > 1 && (
          <>
            <button 
              className={`${styles.navButton} ${styles.prevBtn}`}
              onClick={handlePrev}
              aria-label={isArabic ? 'السابق' : 'Previous'}
            >
              ‹
            </button>
            <button 
              className={`${styles.navButton} ${styles.nextBtn}`}
              onClick={handleNext}
              aria-label={isArabic ? 'التالي' : 'Next'}
            >
              ›
            </button>
          </>
        )}
        
        <div className={styles.pageIndicator}>
          {newsItems.map((_, idx) => (
            <div 
              key={idx} 
              className={`${styles.pageIndicatorDot} ${
                idx === currentIndex ? styles.pageIndicatorDotActive : ''
              }`}
            />
          ))}
        </div>
      </div>
    </section>
  );
};

export default LatestNewsBanner;