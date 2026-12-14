import * as React from 'react';
import * as ReactDOM from 'react-dom';

import { Log } from '@microsoft/sp-core-library';
import {
  BaseFormCustomizer
} from '@microsoft/sp-listview-extensibility';

import ImagePickerForm, { type IImagePickerFormProps } from './components/ImagePickerForm';

export interface IImagePickerFormFormCustomizerProperties {
  libraryTitle: string;
  imageFieldInternalName: string;
}

const LOG_SOURCE: string = 'ImagePickerFormFormCustomizer';

export default class ImagePickerFormFormCustomizer
  extends BaseFormCustomizer<IImagePickerFormFormCustomizerProperties> {

  public onInit(): Promise<void> {
    Log.info(LOG_SOURCE, 'Activated ImagePickerFormFormCustomizer');

    if (!this.properties.libraryTitle || !this.properties.imageFieldInternalName) {
      Log.warn(LOG_SOURCE, 'Library title or image field internal name is not configured.');
    }

    return Promise.resolve();
  }

  public render(): void {
    const imagePickerForm: React.ReactElement<IImagePickerFormProps> =
      React.createElement(ImagePickerForm, {
        context: this.context,
        displayMode: this.displayMode,
        libraryTitle: this.properties.libraryTitle,
        imageFieldInternalName: this.properties.imageFieldInternalName,
        onSave: this._onSave,
        onClose: this._onClose
      });

    ReactDOM.render(imagePickerForm, this.domElement);
  }

  public onDispose(): void {
    ReactDOM.unmountComponentAtNode(this.domElement);
    super.onDispose();
  }

  private _onSave = (): void => {
    this.formSaved();
  }

  private _onClose = (): void => {
    this.formClosed();
  }
}
