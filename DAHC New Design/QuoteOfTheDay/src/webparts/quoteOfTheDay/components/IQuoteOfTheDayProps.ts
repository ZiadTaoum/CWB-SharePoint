import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IQuoteOfTheDayProps {
  context: WebPartContext;
  language: "en" | "ar";
  // listName: string;
}
