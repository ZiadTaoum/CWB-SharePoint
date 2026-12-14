declare interface IQuickTourApplicationCustomizerStrings {
  Title: string;
}

declare module 'QuickTourApplicationCustomizerStrings' {
  const strings: IQuickTourApplicationCustomizerStrings;
  export = strings;
}

interface Window {
  startQuickTour?: () => void;
}