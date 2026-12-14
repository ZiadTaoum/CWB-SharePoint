import * as React from 'react';

interface ISearchComponentProps {
  searchValue: string;
  onSearchChange: (value: string) => void;
  onSearchSubmit: (e: React.FormEvent) => void;
  placeholder?: string;
  isArabic?: boolean;
  searchIconUrl?: string;
  variant?: 'default' | 'compact' | 'large';
}

const SearchComponent: React.FC<ISearchComponentProps> = ({
  searchValue,
  onSearchChange,
  onSearchSubmit,
  placeholder,
  isArabic = false,
  searchIconUrl,
  variant = 'default'
}) => {
  const defaultPlaceholder = isArabic ? 'ابحث عن...' : 'Search For...';
  const finalPlaceholder = placeholder || defaultPlaceholder;
  const handleSubmit = (e: React.FormEvent): void => {
    e.preventDefault();
    e.stopPropagation();
    onSearchSubmit(e);
  };

  return (
    <div className={`search-section ${variant !== 'default' ? variant : ''}`} style={{ position: "relative" }}>
      <form
        className="search-form"
        onSubmit={handleSubmit}
        style={{ display: "flex", alignItems: "center", position: "relative" }}
      >
        <input
          className="search-input"
          type="search"
          placeholder={finalPlaceholder}
          value={searchValue}
          onChange={(e) => onSearchChange(e.target.value)}
          aria-label={finalPlaceholder}
          style={{
            width: "100%",
            padding: "8px 40px 8px 12px",
            border: "1px solid #ccc",
            borderRadius: "8px",
            fontSize: "14px"
          }}
        />
        <button
          type="button"
          className="search-button"
          aria-label={isArabic ? 'بحث' : 'Search'}
          style={{
            position: "absolute",
            right: isArabic ? "8px" : "auto",
            left: isArabic ? "auto" : "8px",
            background: "none",
            border: "none",
            cursor: "pointer",
            padding: "4px",
            display: "flex",
            alignItems: "center"
          }}
        >
          {searchIconUrl ? (
            <img
              src={searchIconUrl}
              alt={isArabic ? 'بحث' : 'Search'}
              style={{ width: "18px", height: "18px" }}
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

