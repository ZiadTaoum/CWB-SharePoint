import { WebPartContext } from "@microsoft/sp-webpart-base";
import { DisplayMode } from "@microsoft/sp-core-library";

export interface IDiscussionBoardProps {
  listName: string;
  title: string;
  context: WebPartContext;
  displayMode: DisplayMode;
  isDarkTheme: boolean;
  environmentMessage: string;
  updateProperty: (property: string, value: string) => void;
}
