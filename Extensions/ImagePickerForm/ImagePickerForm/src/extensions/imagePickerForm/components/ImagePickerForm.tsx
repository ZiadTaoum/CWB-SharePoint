import * as React from 'react';
import {
  PrimaryButton,
  DefaultButton,
  TextField,
  Spinner,
  SpinnerSize,
  MessageBar,
  MessageBarType,
  DatePicker,
  Toggle,
  ChoiceGroup,
  IChoiceGroupOption,
  Dialog,
  DialogType,
  DialogFooter
} from '@fluentui/react';
import { Log, FormDisplayMode } from '@microsoft/sp-core-library';
import { FormCustomizerContext } from '@microsoft/sp-listview-extensibility';
import { SPHttpClient } from '@microsoft/sp-http';

import * as strings from 'ImagePickerFormFormCustomizerStrings';

export interface IImagePickerFormProps {
  context: FormCustomizerContext;
  displayMode: FormDisplayMode;
  libraryTitle: string;
  imageFieldInternalName: string;
  onSave: () => void;
  onClose: () => void;
}

interface IImageOption {
  key: string;
  text: string;
  url: string;
  thumbnailUrl?: string;
}

interface IListField {
  InternalName: string;
  Title: string;
  TypeAsString: string;
  Required: boolean;
  ReadOnlyField: boolean;
  Hidden: boolean;
  Choices?: string[];
  DefaultValue?: string;
}

interface IImagePickerFormState {
  isSaving: boolean;
  isLoadingItem: boolean;
  isLoadingImages: boolean;
  isLoadingFields: boolean;
  itemError?: string;
  imagesError?: string;
  fieldsError?: string;
  fieldValue?: string;
  imageOptions: IImageOption[];
  listFields: IListField[];
  fieldValues: { [key: string]: unknown };
  showImagePickerDialog: boolean;
}

const LOG_SOURCE: string = 'ImagePickerForm';

export default class ImagePickerForm
  extends React.Component<IImagePickerFormProps, IImagePickerFormState> {

  public state: IImagePickerFormState = {
    isSaving: false,
    isLoadingItem: true,
    isLoadingImages: true,
    isLoadingFields: true,
    imageOptions: [],
    listFields: [],
    fieldValues: {},
    showImagePickerDialog: false
  };

  public async componentDidMount(): Promise<void> {
    Log.info(LOG_SOURCE, 'ImagePickerForm mounted');
    // Load fields first, then load item data (which depends on fields)
    const fields = await this._loadListFields();
    await Promise.all([
      this._loadListItem(fields),
      this._loadImages()
    ]);
  }

  public componentWillUnmount(): void {
    Log.info(LOG_SOURCE, 'ImagePickerForm unmounted');
  }

  public render(): React.ReactElement<IImagePickerFormProps> {
    if (this.state.itemError) {
      return (
        <MessageBar messageBarType={MessageBarType.error}>
          {this.state.itemError}
        </MessageBar>
      );
    }

    if (this.state.isLoadingFields || this.state.isLoadingItem) {
      return (
        <Spinner
          label="Loading form..."
          size={SpinnerSize.medium}
        />
      );
    }

    // Render form using SharePoint's default form structure and CSS classes
    return (
      <div className="ms-ListForm-wrapper">
        <form className="ms-ListForm-form" onSubmit={(e) => { 
          e.preventDefault(); 
          this._handleSave().catch((error) => {
            console.error('Error saving form:', error);
          });
        }}>
          <div className="ms-ListForm-body">
            {/* Render all default SharePoint fields */}
            {this._renderSharePointFields()}
            
            {/* Inject our custom image picker field */}
            {this._renderImagePicker()}
          </div>
          
          {/* SharePoint-style form footer */}
          <div className="ms-ListForm-footer">
            <div className="ms-ButtonGroup">
              <PrimaryButton
                text={strings.Save}
                onClick={this._handleSave}
                disabled={this.state.isSaving || this.props.displayMode === FormDisplayMode.Display}
                className="ms-Button ms-Button--primary"
              />
              <DefaultButton 
                text={strings.Cancel} 
                onClick={this.props.onClose}
                className="ms-Button ms-Button--default"
              />
            </div>
          </div>
        </form>
      </div>
    );
  }

  private _renderSharePointFields(): React.ReactNode {
    // Debug logging
    console.log('[ImagePickerForm] Rendering fields. Total fields:', this.state.listFields.length);
    console.log('[ImagePickerForm] Field names:', this.state.listFields.map(f => `${f.InternalName} (${f.Title}, Hidden: ${f.Hidden})`));
    
    // System fields and computed fields that should not be rendered in forms
    const systemFields = [
      'ID', 'ContentType', 'Attachments', 'Edit', 'LinkTitle', 'LinkTitleNoMenu',
      'DocIcon', 'ItemChildCount', 'FolderChildCount', 'AppAuthor', 'AppEditor',
      'Author', 'Editor', 'Created', 'Modified', 'FileSystemObjectType', 'GUID',
      'Modified_x0020_By', 'Created_x0020_By', 'File_x0020_Type', 'HTML_x0020_File_x0020_Type',
      'URLPath', 'Path', 'EncodedAbsUrl', 'BaseName', 'FileSizeDisplay', 'MetaInfo',
      'SortBehavior', 'FileLeafRef', 'FileRef', 'FileDirRef', 'FSObjType', 'CheckedOutUserId',
      'IsCheckedoutToLocal', 'ServerRedirectedEmbedUrl', 'ServerRedirectedEmbedUri',
      'ContentVersion', 'ComplianceAssetId', 'WikiField', 'Thumbnail', 'PromotedState',
      'FirstPublishedDate', 'LastPublishedDate', 'PublishStartDate', 'PublishEndDate'
    ];
    
    const fields = this.state.listFields.filter(f => {
      // Skip hidden fields
      if (f.Hidden) return false;
      
      // Skip system fields
      if (systemFields.includes(f.InternalName)) return false;
      
      // Skip fields starting with underscore (internal SharePoint fields)
      if (f.InternalName.startsWith('_')) return false;
      
      // Skip the image field (we render it separately)
      if (f.InternalName === this.props.imageFieldInternalName) return false;
      
      // Skip computed/lookup fields that are read-only and system-generated
      if (f.TypeAsString === 'Computed' && f.ReadOnlyField) return false;
      
      // Skip URL fields that are system-generated
      if (f.TypeAsString === 'URL' && (f.InternalName.includes('Url') || f.InternalName.includes('URL'))) {
        // Allow custom URL fields, but skip system ones
        if (systemFields.some(sf => f.InternalName.includes(sf))) return false;
      }
      
      return true;
    });

    console.log('[ImagePickerForm] Filtered fields count:', fields.length);
    console.log('[ImagePickerForm] Filtered field names:', fields.map(f => `${f.InternalName} (${f.Title})`));

    if (this.state.isLoadingFields) {
      return (
        <div className="ms-ListForm-field">
          <Spinner label="Loading fields..." size={SpinnerSize.small} />
        </div>
      );
    }

    if (this.state.fieldsError) {
      return (
        <div className="ms-ListForm-field">
          <MessageBar messageBarType={MessageBarType.error}>
            Error loading fields: {this.state.fieldsError}
          </MessageBar>
        </div>
      );
    }

    if (fields.length === 0) {
      return (
        <div className="ms-ListForm-field">
          <MessageBar messageBarType={MessageBarType.info}>
            No additional fields found. All fields may be hidden or system fields.
            <br />
            <small>Total fields loaded: {this.state.listFields.length}</small>
          </MessageBar>
        </div>
      );
    }

    return (
      <>
        {fields.map(field => this._renderSharePointField(field))}
      </>
    );
  }

  private _renderSharePointField(field: IListField): React.ReactNode {
    const value = this.state.fieldValues[field.InternalName];
    const isReadOnly = field.ReadOnlyField || this.props.displayMode === FormDisplayMode.Display;
    const fieldId = `field_${field.InternalName}`;

    // Use SharePoint's form field CSS classes
    return (
      <div key={field.InternalName} className="ms-ListForm-field">
        <div className="ms-ListForm-fieldLabel">
          <label htmlFor={fieldId} className="ms-Label">
            {field.Title}
            {field.Required && <span className="ms-Label-required" aria-label="required"> *</span>}
          </label>
        </div>
        <div className="ms-ListForm-fieldValue">
          {this._renderFieldInput(field, value, isReadOnly, fieldId)}
        </div>
      </div>
    );
  }

  private _renderFieldInput(field: IListField, value: unknown, isReadOnly: boolean, fieldId: string): React.ReactNode {
    switch (field.TypeAsString) {
      case 'Text':
      case 'Note':
      case 'URL':
        return (
          <TextField
            id={fieldId}
            value={value?.toString() || ''}
            onChange={(_, newValue) => this._handleFieldChange(field.InternalName, newValue)}
            readOnly={isReadOnly}
            multiline={field.TypeAsString === 'Note'}
            rows={field.TypeAsString === 'Note' ? 4 : 1}
            className="ms-TextField-field"
          />
        );

      case 'Number':
      case 'Currency':
        return (
          <TextField
            id={fieldId}
            type="number"
            value={value?.toString() || ''}
            onChange={(_, newValue) => this._handleFieldChange(field.InternalName, newValue ? parseFloat(newValue) : null)}
            readOnly={isReadOnly}
            className="ms-TextField-field"
          />
        );

      case 'DateTime': {
        let dateValue: Date | undefined;
        if (value) {
          if (value instanceof Date) {
            dateValue = value;
          } else if (typeof value === 'string') {
            dateValue = new Date(value);
          } else {
            dateValue = undefined;
          }
        }
        return (
          <DatePicker
            value={dateValue}
            onSelectDate={(date) => this._handleFieldChange(field.InternalName, date)}
            disabled={isReadOnly}
            className="ms-DatePicker"
          />
        );
      }

      case 'Boolean':
        return (
          <Toggle
            label=""
            checked={!!value}
            onChange={(_, checked) => this._handleFieldChange(field.InternalName, checked)}
            disabled={isReadOnly}
            className="ms-Toggle"
          />
        );

      case 'Choice': {
        const choiceOptions: IChoiceGroupOption[] = (field.Choices || []).map(choice => ({
          key: choice,
          text: choice
        }));
        const selectedKey = value ? (typeof value === 'string' ? value : String(value)) : undefined;
        return (
          <ChoiceGroup
            options={choiceOptions}
            selectedKey={selectedKey}
            onChange={(_, option) => this._handleFieldChange(field.InternalName, option?.key)}
            disabled={isReadOnly}
            className="ms-ChoiceFieldGroup"
          />
        );
      }

      default:
        return (
          <TextField
            id={fieldId}
            value={value?.toString() || ''}
            onChange={(_, newValue) => this._handleFieldChange(field.InternalName, newValue)}
            readOnly={isReadOnly}
            className="ms-TextField-field"
          />
        );
    }
  }


  private _renderImagePicker(): React.ReactNode {
    if (!this.props.libraryTitle) {
      return (
        <div className="ms-ListForm-field">
          <MessageBar messageBarType={MessageBarType.warning}>
            {strings.PhotoLibraryMissing}
          </MessageBar>
        </div>
      );
    }

    if (this.state.isLoadingImages) {
      return (
        <div className="ms-ListForm-field">
          <Spinner
            label={strings.LoadingImages}
            size={SpinnerSize.small}
          />
        </div>
      );
    }

    if (this.state.imagesError) {
      return (
        <div className="ms-ListForm-field">
          <MessageBar messageBarType={MessageBarType.error}>
            {this.state.imagesError}
          </MessageBar>
        </div>
      );
    }

    if (!this.state.imageOptions.length) {
      return (
        <div className="ms-ListForm-field">
          <MessageBar>
            {strings.NoImagesFound}
          </MessageBar>
        </div>
      );
    }

    const imageField = this.state.listFields.find(f => f.InternalName === this.props.imageFieldInternalName);
    const isReadOnly = imageField?.ReadOnlyField || this.props.displayMode === FormDisplayMode.Display;
    const selectedImage = this.state.fieldValue
      ? this.state.imageOptions.find((opt) => opt.url === this.state.fieldValue)
      : undefined;

    // Render using SharePoint's form field structure
    return (
      <>
        <div className="ms-ListForm-field">
          <div className="ms-ListForm-fieldLabel">
            <label htmlFor="image-picker-button" className="ms-Label">
              {imageField?.Title || strings.LibraryPickerLabel}
              {imageField?.Required && <span className="ms-Label-required" aria-label="required"> *</span>}
            </label>
          </div>
          <div className="ms-ListForm-fieldValue">
            {/* Selected image preview */}
            {selectedImage && (
              <div style={{ marginBottom: '12px', display: 'flex', alignItems: 'center', gap: '12px' }}>
                <img
                  src={selectedImage.thumbnailUrl || selectedImage.url}
                  alt={selectedImage.text}
                  style={{ 
                    width: '120px', 
                    height: '120px', 
                    objectFit: 'cover', 
                    borderRadius: '4px',
                    border: '1px solid #ccc'
                  }}
                  onError={(e) => {
                    console.error('Image failed to load:', selectedImage.url);
                    (e.target as HTMLImageElement).style.display = 'none';
                  }}
                />
                <div style={{ flex: 1 }}>
                  <div style={{ fontWeight: 'bold', marginBottom: '4px' }}>{selectedImage.text}</div>
                  {!isReadOnly && (
                    <DefaultButton
                      text="Change Image"
                      onClick={() => this.setState({ showImagePickerDialog: true })}
                      style={{ marginTop: '8px' }}
                    />
                  )}
                </div>
              </div>
            )}
            
            {/* Button to open image picker */}
            {!selectedImage && !isReadOnly && (
              <DefaultButton
                id="image-picker-button"
                text={strings.SelectPlaceholder || "Select Image"}
                onClick={() => this.setState({ showImagePickerDialog: true })}
                iconProps={{ iconName: 'Photo2' }}
              />
            )}
            
            {/* Read-only display when image is selected */}
            {selectedImage && isReadOnly && (
              <div style={{ padding: '8px', backgroundColor: '#f3f2f1', borderRadius: '4px' }}>
                <div style={{ fontWeight: 'bold' }}>{selectedImage.text}</div>
                <div style={{ fontSize: '12px', color: '#666', marginTop: '4px' }}>{selectedImage.url}</div>
              </div>
            )}
            
            {/* Hidden field to store the URL */}
            <TextField
              readOnly
              value={this.state.fieldValue || ''}
              label={strings.ImageFieldLabel}
              style={{ marginTop: '8px', display: 'none' }}
              className="ms-TextField-field"
            />
          </div>
        </div>

        {/* Image Picker Dialog */}
        <Dialog
          hidden={!this.state.showImagePickerDialog}
          onDismiss={() => this.setState({ showImagePickerDialog: false })}
          dialogContentProps={{
            type: DialogType.normal,
            title: 'Select Image'
          }}
          modalProps={{
            isBlocking: false,
            styles: { 
              main: { 
                maxWidth: '90%',
                width: '800px',
                maxHeight: '90vh'
              }
            }
          }}
        >
          <div style={{ 
            maxHeight: '60vh', 
            overflowY: 'auto',
            padding: '16px'
          }}>
            {this.state.isLoadingImages ? (
              <Spinner label={strings.LoadingImages} size={SpinnerSize.medium} />
            ) : this.state.imagesError ? (
              <MessageBar messageBarType={MessageBarType.error}>
                {this.state.imagesError}
              </MessageBar>
            ) : this.state.imageOptions.length === 0 ? (
              <MessageBar messageBarType={MessageBarType.info}>
                {strings.NoImagesFound}
              </MessageBar>
            ) : (
              <div style={{
                display: 'grid',
                gridTemplateColumns: 'repeat(auto-fill, minmax(150px, 1fr))',
                gap: '16px',
                padding: '8px'
              }}>
                {this.state.imageOptions.map((img) => (
                  <div
                    key={img.key}
                    onClick={() => {
                      this._handleImageChange(img);
                      this.setState({ showImagePickerDialog: false });
                    }}
                    style={{
                      cursor: 'pointer',
                      border: this.state.fieldValue === img.url ? '3px solid #0078d4' : '1px solid #ccc',
                      borderRadius: '4px',
                      padding: '8px',
                      backgroundColor: this.state.fieldValue === img.url ? '#e8f4f8' : '#fff',
                      transition: 'all 0.2s',
                      textAlign: 'center'
                    }}
                    onMouseEnter={(e) => {
                      if (this.state.fieldValue !== img.url) {
                        (e.currentTarget as HTMLElement).style.borderColor = '#0078d4';
                        (e.currentTarget as HTMLElement).style.boxShadow = '0 2px 4px rgba(0,0,0,0.1)';
                      }
                    }}
                    onMouseLeave={(e) => {
                      if (this.state.fieldValue !== img.url) {
                        (e.currentTarget as HTMLElement).style.borderColor = '#ccc';
                        (e.currentTarget as HTMLElement).style.boxShadow = 'none';
                      }
                    }}
                  >
                    <img
                      src={img.thumbnailUrl || img.url}
                      alt={img.text}
                      style={{
                        width: '100%',
                        height: '150px',
                        objectFit: 'cover',
                        borderRadius: '4px',
                        marginBottom: '8px'
                      }}
                      onError={(e) => {
                        (e.target as HTMLImageElement).src = img.url;
                      }}
                    />
                    <div style={{
                      fontSize: '12px',
                      fontWeight: this.state.fieldValue === img.url ? 'bold' : 'normal',
                      wordBreak: 'break-word',
                      color: this.state.fieldValue === img.url ? '#0078d4' : '#333'
                    }}>
                      {img.text}
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
          <DialogFooter>
            <DefaultButton 
              onClick={() => this.setState({ showImagePickerDialog: false })} 
              text="Cancel" 
            />
          </DialogFooter>
        </Dialog>
      </>
    );
  }

  private _handleImageChange = (img: IImageOption): void => {
    const imageUrl = img?.url || '';
    this.setState({
      fieldValue: imageUrl,
      fieldValues: {
        ...this.state.fieldValues,
        [this.props.imageFieldInternalName]: imageUrl
      }
    });
  };

  private _handleFieldChange = (fieldName: string, value: string | number | boolean | Date | null | undefined): void => {
    this.setState({
      fieldValues: {
        ...this.state.fieldValues,
        [fieldName]: value
      }
    });
  };

  private _handleSave = async (): Promise<void> => {
    if (this.props.displayMode === FormDisplayMode.Display) {
      this.props.onClose();
      return;
    }

    this.setState({ isSaving: true, itemError: undefined });

    try {
      await this._updateFieldValue();
      this.props.onSave();
    } catch (error) {
      const message = (error as Error)?.message || strings.SaveError;
      this.setState({ itemError: message });
    } finally {
      this.setState({ isSaving: false });
    }
  };

  private async _loadListFields(): Promise<IListField[]> {
    try {
      // Try multiple ways to get the list ID
      let listId: string | undefined;
      
      // Method 1: Try from context.list.id
      const list = this.props.context.list as { id?: string | { toString?: () => string } } | undefined;
      if (list?.id) {
        listId = typeof list.id === 'string' ? list.id : list.id.toString?.();
      }
      
      // Method 2: Get from URL parameters
      if (!listId) {
        const urlParams = new URLSearchParams(window.location.search);
        listId = urlParams.get('List') || undefined;
      }
      
      // Method 3: Extract from URL path
      if (!listId) {
        const urlMatch = window.location.href.match(/Lists\/([^/]+)/i);
        if (urlMatch) {
          // We have list title, need to get ID
          const listTitle = decodeURIComponent(urlMatch[1]);
          const baseUrl = this.props.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
          const listInfoUrl = `${baseUrl}/_api/web/lists/getByTitle('${listTitle.replace(/'/g, "''")}')?$select=Id`;
          
          try {
            const listInfoResponse = await this.props.context.spHttpClient.get(
              listInfoUrl,
              SPHttpClient.configurations.v1
            );
            if (listInfoResponse.ok) {
              const listInfo = await listInfoResponse.json();
              listId = listInfo.Id;
            }
          } catch (e) {
            console.warn('Could not get list ID from title:', e);
          }
        }
      }
      
      if (!listId) {
        console.error('Could not determine list ID. Context:', {
          list: this.props.context.list,
          url: window.location.href
        });
        throw new Error('List ID not found. Unable to load fields.');
      }

      console.log('Using list ID:', listId);
      const baseUrl = this.props.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
      // Remove the filter to get ALL fields, then filter in code
      const requestUrl = `${baseUrl}/_api/web/lists(guid'${listId}')/fields?$select=InternalName,Title,TypeAsString,Required,ReadOnlyField,Hidden,Choices,DefaultValue`;

      const response = await this.props.context.spHttpClient.get(
        requestUrl,
        SPHttpClient.configurations.v1
      );

      if (!response.ok) {
        const errorText = await response.text();
        console.error('Failed to load list fields:', response.status, errorText);
        throw new Error('Failed to load list fields');
      }

      const data: { value: IListField[] } = await response.json();
      console.log('Loaded fields:', data.value.length, data.value.map(f => f.InternalName));
      
      this.setState({ 
        listFields: data.value,
        isLoadingFields: false 
      });
      
      return data.value; // Return the fields so they can be used immediately
    } catch (error) {
      const message = (error as Error)?.message || 'Failed to load list fields';
      console.error('Error loading list fields:', error);
      this.setState({ 
        fieldsError: message, 
        isLoadingFields: false 
      });
      return []; // Return empty array on error
    }
  }

  private async _loadListItem(fields?: IListField[]): Promise<void> {
    try {
      const listItem = this.props.context.item as { getValueByName?: (name: string) => unknown } | undefined;
      const fieldValues: { [key: string]: unknown } = {};
      
      // Use passed fields or fallback to state (for backwards compatibility)
      const fieldsToUse = fields || this.state.listFields;
      
      console.log('[ImagePickerForm] Loading item values - Debug:', {
        hasListItem: !!listItem,
        hasGetValueByName: !!listItem?.getValueByName,
        fieldsToUseCount: fieldsToUse.length,
        contextItem: this.props.context.item
      });
      
      // Load all field values from the item
      if (listItem?.getValueByName && fieldsToUse.length > 0) {
        const getValueByName = listItem.getValueByName;
        fieldsToUse.forEach(field => {
          try {
            const value = getValueByName(field.InternalName);
            // Include empty strings and zeros, but skip null/undefined
            if (value !== undefined && value !== null) {
              fieldValues[field.InternalName] = value;
            }
          } catch (error) {
            // Field might not exist, ignore
            console.debug(`[ImagePickerForm] Could not get value for field ${field.InternalName}:`, error);
          }
        });
      } else {
        // If getValueByName is not available, try to access properties directly
        if (listItem && typeof listItem === 'object') {
          fieldsToUse.forEach(field => {
            try {
              // Try direct property access as fallback
              const itemObj = listItem as Record<string, unknown>;
              const value = itemObj[field.InternalName];
              if (value !== undefined && value !== null) {
                fieldValues[field.InternalName] = value;
              }
            } catch {
              // Ignore errors
            }
          });
        }
      }

      // Get image field value specifically
      let imageValue: unknown = undefined;
      if (listItem?.getValueByName) {
        try {
          imageValue = listItem.getValueByName(this.props.imageFieldInternalName);
        } catch {
          // Try direct access
          const itemObj = listItem as Record<string, unknown>;
          imageValue = itemObj[this.props.imageFieldInternalName];
        }
      } else if (listItem && typeof listItem === 'object') {
        const itemObj = listItem as Record<string, unknown>;
        imageValue = itemObj[this.props.imageFieldInternalName];
      }

      console.log('[ImagePickerForm] Loading item values:', {
        fieldsCount: fieldsToUse.length,
        fieldValuesCount: Object.keys(fieldValues).length,
        fieldValuesKeys: Object.keys(fieldValues).slice(0, 10), // First 10 keys for debugging
        imageValue: imageValue,
        imageFieldName: this.props.imageFieldInternalName
      });

      this.setState({
        fieldValue: typeof imageValue === 'string' ? imageValue : undefined,
        fieldValues: {
          ...this.state.fieldValues,
          ...fieldValues,
          [this.props.imageFieldInternalName]: imageValue
        },
        isLoadingItem: false
      });
    } catch (error) {
      const message = (error as Error)?.message || strings.FieldLoadError;
      console.error('[ImagePickerForm] Error loading item:', error);
      this.setState({ itemError: message, isLoadingItem: false });
    }
  }

  private async _loadImages(): Promise<void> {
    if (!this.props.libraryTitle) {
      this.setState({
        imagesError: strings.PhotoLibraryMissing,
        isLoadingImages: false
      });
      return;
    }

    const listTitle = this._escapeApostrophes(this.props.libraryTitle);
    const baseUrl = this.props.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
    const requestUrl =
      `${baseUrl}/_api/web/lists/getByTitle('${listTitle}')/items` +
      `?$select=Id,FileLeafRef,FileRef,ServerUrl` +
      `&$orderby=Id desc&$top=200`;

    try {
      const response = await this.props.context.spHttpClient.get(
        requestUrl,
        SPHttpClient.configurations.v1
      );

      if (!response.ok) {
        const errorText = await response.text();
        console.error('Failed to load images:', response.status, errorText);
        throw new Error(strings.ImagesLoadError);
      }

      const data: { value: Array<{ Id: number; FileLeafRef: string; FileRef: string; ServerUrl?: string }> } =
        await response.json();

      const options: IImageOption[] = data.value.map((item) => {
        // Prefer ServerUrl if available, otherwise convert FileRef
        const imageUrl = item.ServerUrl || this._ensureAbsoluteUrl(item.FileRef);
        // Create thumbnail URL (SharePoint generates thumbnails automatically)
        const thumbnailUrl = imageUrl.replace(/\.[^/.]+$/, '') + '_w.jpg'; // Try thumbnail format
        
        return {
          key: item.Id.toString(),
          text: item.FileLeafRef,
          url: imageUrl,
          thumbnailUrl: thumbnailUrl
        };
      });

      this.setState({ imageOptions: options, isLoadingImages: false });
    } catch (error) {
      const message = (error as Error)?.message || strings.ImagesLoadError;
      console.error('Error loading images:', error);
      this.setState({ imagesError: message, isLoadingImages: false });
    }
  }

  private async _getListId(): Promise<string> {
    // Try multiple ways to get the list ID
    let listId: string | undefined;
    
    // Method 1: Try from context.list.id
    const list = this.props.context.list as { id?: string | { toString?: () => string } } | undefined;
    if (list?.id) {
      listId = typeof list.id === 'string' ? list.id : list.id.toString?.();
    }
    
    // Method 2: Get from URL parameters
    if (!listId) {
      const urlParams = new URLSearchParams(window.location.search);
      listId = urlParams.get('List') || undefined;
    }
    
    // Method 3: Extract from URL path and get ID
    if (!listId) {
      const urlMatch = window.location.href.match(/Lists\/([^/]+)/i);
      if (urlMatch) {
        const listTitle = decodeURIComponent(urlMatch[1]);
        const baseUrl = this.props.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
        const listInfoUrl = `${baseUrl}/_api/web/lists/getByTitle('${listTitle.replace(/'/g, "''")}')?$select=Id`;
        
        const listInfoResponse = await this.props.context.spHttpClient.get(
          listInfoUrl,
          SPHttpClient.configurations.v1
        );
        if (listInfoResponse.ok) {
          const listInfo = await listInfoResponse.json();
          listId = listInfo.Id;
        }
      }
    }
    
    if (!listId) {
      throw new Error('List ID not found');
    }
    
    return listId;
  }

  private _getItemId(): number | undefined {
    // Method 1: context.itemId (available on modern forms)
    const contextWithItemId = this.props.context as { itemId?: number | string };
    if (contextWithItemId?.itemId !== undefined) {
      const parsed = typeof contextWithItemId.itemId === 'string'
        ? parseInt(contextWithItemId.itemId, 10)
        : contextWithItemId.itemId;
      if (!isNaN(parsed)) {
        return parsed;
      }
    }

    // Method 2: context.item.getValueByName('ID')
    const itemAccessor = this.props.context.item as { getValueByName?: (name: string) => unknown } | undefined;
    const idFromAccessor = itemAccessor?.getValueByName
      ? (itemAccessor.getValueByName('ID') as number)
      : undefined;
    if (idFromAccessor !== undefined && !isNaN(idFromAccessor)) {
      return idFromAccessor;
    }

    // Method 3: query string parameter ?ID=#
    const urlParams = new URLSearchParams(window.location.search);
    const idParam = urlParams.get('ID') || urlParams.get('id');
    if (idParam) {
      const parsed = parseInt(idParam, 10);
      if (!isNaN(parsed)) {
        return parsed;
      }
    }

    // Method 4: look for ItemId in Source URL (when opening from AllItems.aspx)
    const sourceParam = urlParams.get('Source');
    if (sourceParam) {
      try {
        const sourceUrl = new URL(sourceParam);
        const sourceId = sourceUrl.searchParams.get('ID') || sourceUrl.searchParams.get('id');
        if (sourceId) {
          const parsed = parseInt(sourceId, 10);
          if (!isNaN(parsed)) {
            return parsed;
          }
        }
      } catch {
        // ignore malformed Source
      }
    }

    return undefined;
  }

  private async _updateFieldValue(): Promise<void> {
    const listId = await this._getListId();

    const itemId = this._getItemId();

    console.log('[ImagePickerForm] Saving item', { itemId, isEditMode: !!itemId });

    const baseUrl = this.props.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
    
    // Prepare update payload with all field values
    const updatePayload: { [key: string]: unknown } = { ...this.state.fieldValues };
    
    // Ensure image field is included
    updatePayload[this.props.imageFieldInternalName] = this.state.fieldValue || null;

    // For new items, use POST; for existing items, use MERGE
    if (itemId) {
      // Update existing item
      const requestUrl = `${baseUrl}/_api/web/lists(guid'${listId}')/items(${itemId})`;
      
      const response = await this.props.context.spHttpClient.post(
        requestUrl,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-Type': 'application/json;odata=nometadata',
            'odata-version': '',
            'IF-MATCH': '*',
            'X-HTTP-Method': 'MERGE'
          },
          body: JSON.stringify(updatePayload)
        }
      );

      if (!response.ok) {
        const errorText = await response.text();
        console.error('Failed to update item:', response.status, errorText);
        throw new Error(strings.SaveError);
      }
    } else {
      // Create new item - no __metadata needed with odata=nometadata
      const requestUrl = `${baseUrl}/_api/web/lists(guid'${listId}')/items`;
      
      const response = await this.props.context.spHttpClient.post(
        requestUrl,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-Type': 'application/json;odata=nometadata',
            'odata-version': ''
          },
          body: JSON.stringify(updatePayload)
        }
      );

      if (!response.ok) {
        const errorText = await response.text();
        console.error('Failed to create item:', response.status, errorText);
        throw new Error(strings.SaveError);
      }
    }
  }

  private _ensureAbsoluteUrl(fileRef: string): string {
    if (!fileRef) {
      return '';
    }

    // Already absolute URL
    if (/^https?:\/\//i.test(fileRef)) {
      return fileRef;
    }

    // Server-relative URL (starts with /)
    if (fileRef.startsWith('/')) {
      const siteUrl = this.props.context.pageContext.site.absoluteUrl.replace(/\/$/, '');
      return `${siteUrl}${fileRef}`;
    }

    // Relative URL - construct from web URL
    const webUrl = this.props.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
    return `${webUrl}/${fileRef}`;
  }

  private _escapeApostrophes(value: string): string {
    return value.replace(/'/g, `''`);
  }
}
