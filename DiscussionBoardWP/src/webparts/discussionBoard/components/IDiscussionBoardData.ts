export interface IDiscussionTopic {
    Id: number;
    Title: string;
    Body: string;
    Created: string;
    Author: {
      Title: string;
      Picture: string;
    };
  }
  
  export interface IDiscussionReply {
    Id: number;
    Body: string;
    Created: string;
    Author: {
      Title: string;
      Picture: string;
    };
  }
  
  export interface IDiscussionThread {
    topic: IDiscussionTopic;
    replies: IDiscussionReply[];
  }