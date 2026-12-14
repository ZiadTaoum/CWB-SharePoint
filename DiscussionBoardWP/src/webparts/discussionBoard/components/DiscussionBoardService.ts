import { WebPartContext } from "@microsoft/sp-webpart-base";
import { SPHttpClient } from "@microsoft/sp-http";
import { IDiscussionThread, IDiscussionTopic, IDiscussionReply } from "./IDiscussionBoardData";

export default class DiscussionBoardService {
  private context: WebPartContext;
  private listName: string;

  constructor(context: WebPartContext, listName: string) {
    this.context = context;
    this.listName = listName;
  }

  public async getDiscussionThreads(): Promise<IDiscussionThread[]> {
    const listUrl = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${this.listName}')/items?$select=Id,Title,Body,Created,Author/Title,ParentItemID&$expand=Author`;

    const response = await this.context.spHttpClient.get(
      listUrl,
      SPHttpClient.configurations.v1
    );

    if (!response.ok) {
      throw new Error(`Failed to fetch discussion threads. Status: ${response.status}`);
    }

    const data = await response.json();
    const allItems = data.value;

    const topics: IDiscussionTopic[] = [];
    const replies: { [key: number]: IDiscussionReply[] } = {};

    allItems.forEach((item: { Id: number; Title: string; Body: string; Created: string; Author: { Title: string }; ParentItemID?: string }) => {
      if (!item.ParentItemID) {
        const topic: IDiscussionTopic = {
          Id: item.Id,
          Title: item.Title,
          Body: item.Body,
          Created: item.Created,
          Author: { Title: item.Author.Title, Picture: "" }
        };
        topics.push(topic);
      } else {
        const parentId: number = parseInt(item.ParentItemID);
        if (!replies[parentId]) replies[parentId] = [];
        const reply: IDiscussionReply = {
          Id: item.Id,
          Body: item.Body,
          Created: item.Created,
          Author: { Title: item.Author.Title, Picture: "" }
        };
        replies[parentId].push(reply);
      }
    });

    return topics.map(topic => ({
      topic,
      replies: replies[topic.Id] || []
    }));
  }
} 
