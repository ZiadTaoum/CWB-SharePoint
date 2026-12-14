import * as React from 'react';

import * as strings from 'ImagePickerFieldFieldCustomizerStrings';
import styles from '../ImagePickerFieldFieldCustomizer.module.scss';

export interface IImagePickerItem {
  id: number;
  name: string;
  url: string;
  thumbnailUrl?: string;
}

export interface IImagePickerFieldHostProps {
  currentValue?: string;
  loadItems: () => Promise<IImagePickerItem[]>;
  onValueChange: (newValue?: string) => Promise<void>;
}

export const ImagePickerFieldHost: React.FC<IImagePickerFieldHostProps> = ({
  currentValue,
  loadItems,
  onValueChange
}: IImagePickerFieldHostProps) => {
  const [items, setItems] = React.useState<IImagePickerItem[]>([]);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [saving, setSaving] = React.useState<boolean>(false);
  const [error, setError] = React.useState<string | undefined>();
  const [selectedValue, setSelectedValue] = React.useState<string | undefined>(currentValue);

  React.useEffect(() => {
    setSelectedValue(currentValue);
  }, [currentValue]);

  React.useEffect(() => {
    let isActive = true;
    setLoading(true);
    setError(undefined);

    loadItems()
      .then((results) => {
        if (!isActive) {
          return;
        }
        setItems(results);
        setLoading(false);
      })
      .catch((ex: Error) => {
        if (!isActive) {
          return;
        }
        setError(ex?.message || strings.LoadImagesError);
        setLoading(false);
      });

    return () => {
      isActive = false;
    };
  }, [loadItems]);

  const handleChange = async (event: React.ChangeEvent<HTMLSelectElement>): Promise<void> => {
    const newValue = event.target.value || undefined;

    if (newValue === selectedValue) {
      return;
    }

    setSaving(true);
    setError(undefined);

    try {
      await onValueChange(newValue);
      setSelectedValue(newValue);
    } catch (ex) {
      const message = (ex as Error)?.message || strings.UpdateValueError;
      setError(message);
    } finally {
      setSaving(false);
    }
  };

  const renderDropdown = (): React.ReactNode => {
    if (loading) {
      return <span className={styles.message}>{strings.LoadingImages}</span>;
    }

    if (error) {
      return <span className={`${styles.message} ${styles.error}`}>{error}</span>;
    }

    if (!items.length) {
      return <span className={styles.message}>{strings.NoImagesFound}</span>;
    }

    return (
      <select
        className={styles.dropdown}
        value={selectedValue || ''}
        onChange={handleChange}
        disabled={saving}
      >
        <option value="">{strings.SelectPlaceholder}</option>
        {items.map((item) => (
          <option value={item.url} key={item.id}>
            {item.name}
          </option>
        ))}
      </select>
    );
  };

  const statusMessage = saving ? strings.Saving : undefined;

  return (
    <div className={styles.imagePickerField}>
      {renderDropdown()}
      {selectedValue && !loading && !error && (
        <img
          className={styles.preview}
          src={selectedValue}
          alt={strings.Title}
        />
      )}
      {statusMessage && <span className={styles.message}>{statusMessage}</span>}
    </div>
  );
};

export default ImagePickerFieldHost;

