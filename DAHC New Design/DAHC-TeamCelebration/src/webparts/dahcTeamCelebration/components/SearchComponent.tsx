import * as React from 'react';
import styles from './SearchComponent.module.scss';

interface ISearchComponentProps {
  searchValue: string;
  onSearchChange: (value: string) => void;
  onSearchSubmit: (e: React.FormEvent) => void;
  placeholder?: string;
  searchPlaceholder?: string;
  searchAriaLabel?: string;
  searchAlt?: string;
  isArabic?: boolean;
  searchIconUrl?: string;
  variant?: 'default' | 'compact' | 'large';
}

const SearchComponent: React.FC<ISearchComponentProps> = ({
  searchValue,
  onSearchChange,
  onSearchSubmit,
  placeholder,
  searchPlaceholder = 'Search...',
  searchAriaLabel = 'Search',
  searchAlt = 'Search',
  isArabic = false,
  searchIconUrl,
  variant = 'default'
}) => {
  const defaultPlaceholder = isArabic ? 'ابحث عن...' : searchPlaceholder;
  const finalPlaceholder = placeholder || defaultPlaceholder;
  const ariaLabel = isArabic ? 'بحث' : searchAriaLabel;
  const altText = isArabic ? 'بحث' : searchAlt;

  return (
    <div className={`${styles.searchSection} ${variant !== 'default' ? styles[variant] : ''} search-section`}>
      <form
        className={`${styles.searchForm} search-form`}
        onSubmit={onSearchSubmit}
      >
        <input
          className={`${styles.searchInput} search-input`}
          type="search"
          placeholder={finalPlaceholder}
          value={searchValue}
          onChange={(e) => onSearchChange(e.target.value)}
          aria-label={finalPlaceholder}
        />
        <button
          type="submit"
          className={`${styles.searchButton} search-button`}
          aria-label={ariaLabel}
        >
          {searchIconUrl ? (
            <img
              src={searchIconUrl}
              alt={altText}
            />
          ) : (
            <svg width="18" height="18" viewBox="0 0 18 18" fill="none" xmlns="http://www.w3.org/2000/svg">
              <path d="M8.25 14.25C11.5637 14.25 14.25 11.5637 14.25 8.25C14.25 4.93629 11.5637 2.25 8.25 2.25C4.93629 2.25 2.25 4.93629 2.25 8.25C2.25 11.5637 4.93629 14.25 8.25 14.25Z" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round"/>
              <path d="M15.75 15.75L12.4875 12.4875" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round"/>
            </svg>
          )}
        </button>
      </form>
    </div>
  );
};

export default SearchComponent;

