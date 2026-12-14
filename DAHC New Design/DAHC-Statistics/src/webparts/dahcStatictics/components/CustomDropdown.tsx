import * as React from 'react';
import styles from './DahcStatictics.module.scss';

type DropdownValue = string | number;

interface Option<T extends DropdownValue> {
  value: T;
  label: string;
}

interface CustomDropdownProps<T extends DropdownValue> {
  options: Option<T>[];
  value: T;
  onChange: (value: T) => void;
  label?: string;
  className?: string;
  disable: boolean;
}

const CustomDropdown = <T extends DropdownValue>({
  options,
  value,
  onChange,
  disable,
  label,
  className = ''
}: CustomDropdownProps<T>): React.ReactElement => {
  const [isOpen, setIsOpen] = React.useState(false);
  const dropdownRef = React.useRef<HTMLDivElement>(null);

  const selectedOption = options.find(opt => opt.value === value);

  React.useEffect(() => {
    const handleClickOutside = (event: MouseEvent) => {
      if (dropdownRef.current && !dropdownRef.current.contains(event.target as Node)) {
        setIsOpen(false);
      }
    };

    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, []);

  const handleSelect = (optionValue: T) => {
    onChange(optionValue);
    setIsOpen(false);
  };

  return (
    <div 
      className={`${styles.customDropdownContainer} ${className}`}
      ref={dropdownRef}
    >
      <div 
        className={styles.customDropdownButton}
        onClick={() => (disable) ? "": setIsOpen(!isOpen)}
        role="button"
        aria-expanded={isOpen}
        aria-haspopup="listbox"
      >
        <span className={styles.customDropdownLabel}>{selectedOption?.label}</span>
        <span className={`${styles.customDropdownArrow} ${isOpen ? styles.customDropdownArrowOpen : ''}`}>
          <svg width="12" height="8" viewBox="0 0 12 8" fill="none" xmlns="http://www.w3.org/2000/svg">
            <path d="M1 1.5L6 6.5L11 1.5" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
          </svg>
        </span>
      </div>
      {isOpen && (
        <ul className={styles.customDropdownMenu} role="listbox">
          {options.map(option => (
            <li 
              key={option.value}
              className={`${styles.customDropdownItem} ${option.value === value ? styles.customDropdownItemSelected : ''}`}
              onClick={() => handleSelect(option.value)}
              role="option"
              aria-selected={option.value === value}
            >
              {option.label}
            </li>
          ))}
        </ul>
      )}
    </div>
  );
};

export default CustomDropdown;
