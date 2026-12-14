import * as React from 'react';
import styles from './SearchComponent.module.scss';

export interface ISearchDateFilterOption {
  key: string;
  text: string;
}

interface ISearchComponentProps {
  searchValue: string;
  onSearchChange: (value: string) => void;
  onSearchSubmit: (e: React.FormEvent, value?: string) => void;
  placeholder?: string;
  isArabic?: boolean;
  searchIconUrl?: string;
  variant?: 'default' | 'compact' | 'large';
  // When true, typing does NOT trigger live filtering; the search only runs on
  // submit (Enter / button click). Used by redirect mode.
  disableLiveSearch?: boolean;
  // ── Date filter (optional) ───────────────────────────────────────
  enableDateFilter?: boolean;
  dateFieldOptions?: ISearchDateFilterOption[];
  selectedDateField?: string;
  onDateFieldChange?: (value: string) => void;
  dateFieldPlaceholder?: string;
  yearOptions?: ISearchDateFilterOption[];
  monthOptions?: ISearchDateFilterOption[];
  selectedYear?: string;
  selectedMonth?: string;
  onYearChange?: (value: string) => void;
  onMonthChange?: (value: string) => void;
  yearPlaceholder?: string;
  monthPlaceholder?: string;
}

// ── Custom dropdown (matches StaffIdeas BEM classes) ──────────────────────────
interface ICustomDropdownProps {
  options: ISearchDateFilterOption[];
  selected: string;
  placeholder: string;
  onChange: (value: string) => void;
  ariaLabel?: string;
}

const CustomDropdown: React.FC<ICustomDropdownProps> = ({ options, selected, placeholder, onChange, ariaLabel }) => {
  const [open, setOpen] = React.useState(false);
  const ref = React.useRef<HTMLDivElement>(null);

  // Close on outside click
  React.useEffect(() => {
    const handleClickOutside = (e: MouseEvent) => {
      if (ref.current && !ref.current.contains(e.target as Node)) {
        setOpen(false);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  const selectedLabel = options.find(o => o.key === selected)?.text || placeholder;
  const isPlaceholder = !selected;

  return (
    <div
      ref={ref}
      className={`custom-dropdown${open ? ' custom-dropdown--open' : ''}`}
    >
      <button
        type="button"
        className="custom-dropdown__button"
        onClick={() => setOpen(prev => !prev)}
        aria-expanded={open}
        aria-haspopup="listbox"
        aria-label={ariaLabel || placeholder}
      >
        <span className={`custom-dropdown__value${isPlaceholder ? ' custom-dropdown__value--placeholder' : ''}`}>
          {selectedLabel}
        </span>
        <span className="custom-dropdown__arrow">
          <svg width="12" height="8" viewBox="0 0 12 8" fill="none" xmlns="http://www.w3.org/2000/svg">
            <path d="M1 1.5L6 6.5L11 1.5" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round"/>
          </svg>
        </span>
      </button>
      {open && (
        <div className="custom-dropdown__menu">
          <ul className="custom-dropdown__list" role="listbox">
            {/* Clear / placeholder option */}
            <li
              className={`custom-dropdown__item${isPlaceholder ? ' custom-dropdown__item--selected' : ''}`}
              onClick={() => { onChange(''); setOpen(false); }}
              role="option"
              aria-selected={isPlaceholder}
            >
              {placeholder}
            </li>
            {options.map(opt => (
              <li
                key={opt.key}
                className={`custom-dropdown__item${selected === opt.key ? ' custom-dropdown__item--selected' : ''}`}
                onClick={() => { onChange(opt.key); setOpen(false); }}
                role="option"
                aria-selected={selected === opt.key}
              >
                {opt.text}
              </li>
            ))}
          </ul>
        </div>
      )}
    </div>
  );
};

const SearchComponent: React.FC<ISearchComponentProps> = ({
  searchValue,
  onSearchChange,
  onSearchSubmit,
  placeholder,
  isArabic = false,
  searchIconUrl,
  variant = 'default',
  disableLiveSearch = false,
  enableDateFilter = false,
  dateFieldOptions = [],
  selectedDateField = '',
  onDateFieldChange,
  dateFieldPlaceholder,
  yearOptions = [],
  monthOptions = [],
  selectedYear = '',
  selectedMonth = '',
  onYearChange,
  onMonthChange,
  yearPlaceholder,
  monthPlaceholder
}) => {
  const [value, setValue] = React.useState(searchValue || '');
  const debounceTimer = React.useRef<number | null>(null);

  const defaultPlaceholder = isArabic ? 'ابحث عن...' : 'Search For...';
  const finalPlaceholder = placeholder || defaultPlaceholder;
  // const finalDateFieldPlaceholder = dateFieldPlaceholder || (isArabic ? 'اختر حقل التاريخ' : 'Select date field');
  const finalYearPlaceholder = yearPlaceholder || (isArabic ? 'اختر السنة' : 'Select a year');
  const finalMonthPlaceholder = monthPlaceholder || (isArabic ? 'اختر الشهر' : 'Select a month');

  // Sync the external searchValue into local state ONLY when it genuinely
  // differs from what the user is currently typing. Echoing the user's own
  // value back (parent state catching up to our onSearchChange) would reset
  // the input and move the caret to the end / middle. We use the functional
  // updater so we can compare against the latest local value without adding it
  // as a dependency.
  React.useEffect(() => {
    const next = searchValue || '';
    setValue(prev => (prev === next ? prev : next));
  }, [searchValue]);

  React.useEffect(() => {
    return () => {
      if (debounceTimer.current !== null) {
        window.clearTimeout(debounceTimer.current);
      }
    };
  }, []);

  const scheduleSearch = (nextValue: string) => {
    if (debounceTimer.current !== null) {
      window.clearTimeout(debounceTimer.current);
    }

    debounceTimer.current = window.setTimeout(() => {
      debounceTimer.current = null;
      onSearchChange(nextValue);
    }, 250);
  };

  const handleChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const nextValue = e.target.value;
    setValue(nextValue);
    // In redirect mode we keep only the local input value updated and defer the
    // actual search to submit (Enter / button click).
    if (!disableLiveSearch) {
      scheduleSearch(nextValue);
    }
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();

    if (debounceTimer.current !== null) {
      window.clearTimeout(debounceTimer.current);
      debounceTimer.current = null;
    }

    // In redirect mode we must NOT push the value into parent state, otherwise
    // the list filters for a frame before the redirect navigates away. The
    // submit handler receives the value directly and performs the redirect.
    if (!disableLiveSearch) {
      onSearchChange(value);
    }
    onSearchSubmit(e, value);
  };

  const searchFormMarkup = (
    <form
      className={`${styles.searchForm} search-form`}
      onSubmit={handleSubmit}
    >
      <input
        className={`${styles.searchInput} search-input`}
        type="search"
        placeholder={finalPlaceholder}
        value={value}
        onChange={handleChange}
        aria-label={finalPlaceholder}
      />
      <button
        type="submit"
        className={`${styles.searchButton} search-button`}
        aria-label={isArabic ? 'بحث' : 'Search'}
      >
        {searchIconUrl ? (
          <img
            src={searchIconUrl}
            alt={isArabic ? 'بحث' : 'Search'}
          />
        ) : (
          <svg width="18" height="18" viewBox="0 0 18 18" fill="none" xmlns="http://www.w3.org/2000/svg">
            <path d="M8.25 14.25C11.5637 14.25 14.25 11.5637 14.25 8.25C14.25 4.93629 11.5637 2.25 8.25 2.25C4.93629 2.25 2.25 4.93629 2.25 8.25C2.25 11.5637 4.93629 14.25 8.25 14.25Z" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round"/>
            <path d="M15.75 15.75L12.4875 12.4875" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round"/>
          </svg>
        )}
      </button>
    </form>
  );

  if (!enableDateFilter) {
    return (
      <div className={`${styles.searchSection} ${variant !== 'default' ? styles[variant] : ''} search-section`}>
        {searchFormMarkup}
      </div>
    );
  }

  return (
    <div className={`${styles.searchSection} ${variant !== 'default' ? styles[variant] : ''} search-section search-section--with-date`}>
      <div className={`${styles.searchDateRow} row announcement_filter`}>
        <div className={`${styles.searchDateCol} ${styles.searchDateColSearch} col-md-4`}>
          {searchFormMarkup}
        </div>
        <div className={`${styles.searchDateCol} ${styles.searchDateColSelect} col-md-2`}>
          <CustomDropdown
            options={yearOptions}
            selected={selectedYear || ''}
            placeholder={finalYearPlaceholder}
            onChange={(val) => onYearChange && onYearChange(val)}
            ariaLabel={finalYearPlaceholder}
          />
        </div>
        <div className={`${styles.searchDateCol} ${styles.searchDateColSelect} col-md-2`}>
          <CustomDropdown
            options={monthOptions}
            selected={selectedMonth || ''}
            placeholder={finalMonthPlaceholder}
            onChange={(val) => onMonthChange && onMonthChange(val)}
            ariaLabel={finalMonthPlaceholder}
          />
        </div>
      </div>
    </div>
  );
};

export default SearchComponent;
