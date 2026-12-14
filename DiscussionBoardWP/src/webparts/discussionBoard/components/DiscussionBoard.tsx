import * as React from 'react';
import styles from './DiscussionBoard.module.scss';
import { IDiscussionBoardProps } from './IDiscussionBoardProps';
import { IDiscussionThread } from './IDiscussionBoardData';
import DiscussionBoardService from './DiscussionBoardService';
import { WebPartTitle } from '@pnp/spfx-controls-react/lib/WebPartTitle';
import { Spinner, SpinnerSize } from '@fluentui/react/lib/Spinner';
import { PrimaryButton, DefaultButton } from '@fluentui/react/lib/Button';
import { TextField } from '@fluentui/react/lib/TextField';
import { Dialog, DialogType, DialogFooter } from '@fluentui/react/lib/Dialog';
import { format } from 'date-fns';
import { escape } from '@microsoft/sp-lodash-subset';
// import { DisplayMode } from '@microsoft/sp-core-library';

export interface IDiscussionBoardState {
  threads: IDiscussionThread[];
  loading: boolean;
  error: string | null;
  showNewTopicDialog: boolean;
  newTopicTitle: string;
  newTopicBody: string;
  replyingToId: number | null;
  replyBody: string;
  expandedThreads: number[];
}

export default class DiscussionBoard extends React.Component<IDiscussionBoardProps, IDiscussionBoardState> {
  private service: DiscussionBoardService;

  constructor(props: IDiscussionBoardProps) {
    super(props);
    
    this.service = new DiscussionBoardService(props.context, props.listName);
    
    this.state = {
      threads: [],
      loading: true,
      error: null,
      showNewTopicDialog: false,
      newTopicTitle: '',
      newTopicBody: '',
      replyingToId: null,
      replyBody: '',
      expandedThreads: []
    };
  }

  public componentDidMount(): void {
    this.loadDiscussions();
  }

  public componentDidUpdate(prevProps: IDiscussionBoardProps): void {
    if (prevProps.listName !== this.props.listName) {
      // List name has changed, reload data
      this.service = new DiscussionBoardService(this.props.context, this.props.listName);
      this.loadDiscussions();
    }
  }

  private loadDiscussions = async (): Promise<void> => {
    try {
        console.log("Initializing discussion load...");
        this.setState({ loading: true, error: null });
        
        const threads = await this.service.getDiscussionThreads();
        console.log("Threads received:", threads);
        
        this.setState({ 
            threads,
            loading: false,
            error: null
        });
    } catch (error) {
        console.error("Load discussions error:", error);
        this.setState({ 
            loading: false, 
            error: `Error loading discussions: ${error.message || 'Unknown error'}` 
        });
    }
}

  private handleNewTopicClick = (): void => {
    this.setState({ showNewTopicDialog: true });
  }

  private closeNewTopicDialog = (): void => {
    this.setState({ 
      showNewTopicDialog: false,
      newTopicTitle: '',
      newTopicBody: ''
    });
  }

  private handleNewTopicTitleChange = (e: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>, newValue?: string): void => {
    this.setState({ newTopicTitle: newValue || '' });
  }

  private handleNewTopicBodyChange = (e: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>, newValue?: string): void => {
    this.setState({ newTopicBody: newValue || '' });
  }

  private submitNewTopic = async (): Promise<void> => {
    try {
      const { newTopicTitle, newTopicBody } = this.state;
      
      if (!newTopicTitle.trim() || !newTopicBody.trim()) {
        return;
      }
      
      this.setState({ loading: true });
      
      // await this.service.createTopic(newTopicTitle, newTopicBody);
      
      // Close dialog and refresh data
      this.setState({ 
        showNewTopicDialog: false,
        newTopicTitle: '',
        newTopicBody: ''
      });
      
      this.loadDiscussions();
    } catch (error) {
      console.error("Error creating new topic:", error);
      this.setState({ 
        loading: false, 
        error: `Error creating new topic: ${error.message || 'Unknown error'}` 
      });
    }
  }

  private toggleReplyForm = (topicId: number): void => {
    this.setState(prevState => ({
      replyingToId: prevState.replyingToId === topicId ? null : topicId,
      replyBody: ''
    }));
  }

  private handleReplyBodyChange = (e: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>, newValue?: string): void => {
    this.setState({ replyBody: newValue || '' });
  }

  private submitReply = async (): Promise<void> => {
    try {
      const { replyingToId, replyBody } = this.state;
      
      if (!replyingToId || !replyBody.trim()) {
        return;
      }
      
      this.setState({ loading: true });
      console.log("Submitting reply to topic ID:", replyingToId);

      // await this.service.createReply(replyingToId, replyBody);
      
      // Reset form and refresh data
      this.setState({ 
        replyingToId: null,
        replyBody: ''
      });
      
      this.loadDiscussions();
    } catch (error) {
      console.error("Error creating reply:", error);
      this.setState({ 
        loading: false, 
        error: `Error creating reply: ${error.message || 'Unknown error'}` 
      });
    }
  }

  private toggleExpandThread = (topicId: number): void => {
    this.setState(prevState => {
      const expandedThreads = [...prevState.expandedThreads];
      const index = expandedThreads.indexOf(topicId);
      
      if (index === -1) {
        expandedThreads.push(topicId);
      } else {
        expandedThreads.splice(index, 1);
      }
      
      return { expandedThreads };
    });
  }

  private formatDate = (dateString: string): string => {
    try {
      const date = new Date(dateString);
      return format(date, 'MMM d, yyyy h:mm a');
    } catch (error) {
      return dateString;
    }
  }

  // // Render the HTML from discussion content safely
  // private createMarkup(html: string) { 
  //   return {__html: html}; 
  // }

  public render(): React.ReactElement<IDiscussionBoardProps> {
    const { 
      loading, 
      error, 
      threads, 
      showNewTopicDialog,
      newTopicTitle,
      newTopicBody,
      replyingToId,
      replyBody,
      expandedThreads
    } = this.state;

    return (
      <div className={styles.discussionBoard}>
        <WebPartTitle 
          displayMode={this.props.displayMode}
          title={this.props.title}
          updateProperty={(value: string) => this.props.updateProperty('title', value)}
        />
        
        <div className={styles.container}>
          {error && (
            <div className={styles.error}>
              {error}
              <DefaultButton 
                text="Try Again" 
                onClick={this.loadDiscussions} 
                className={styles.errorButton}
              />
            </div>
          )}
          
          <div className={styles.buttonContainer}>
            <PrimaryButton 
              text="New Discussion" 
              onClick={this.handleNewTopicClick} 
              disabled={loading}
              className={styles.newButton}
            />
            <DefaultButton 
              text="Refresh" 
              onClick={this.loadDiscussions} 
              disabled={loading}
            />
          </div>
          
          {loading && <Spinner size={SpinnerSize.large} label="Loading discussions..." />}
          
          {!loading && threads.length === 0 && !error && (
            <div className={styles.noThreads}>
              No discussions found. Start a new discussion by clicking the "New Discussion" button.
            </div>
          )}
          
          <div className={styles.threadsList}>
            {threads.map(thread => {
              const isExpanded = expandedThreads.includes(thread.topic.Id);
              
                function decodeHtml(Body: string): string {
                const textArea = document.createElement('textarea');
                textArea.innerHTML = Body;
                return textArea.value;
                }

              return (
                <div key={thread.topic.Id} className={styles.thread}>
                  <div className={styles.topic}>
                    <div className={styles.topicHeader}>
                      <div className={styles.authorInfo}>
                        <img 
                          src={thread.topic.Author.Picture} 
                          alt={thread.topic.Author.Title} 
                          className={styles.authorImage}
                        />
                        <span className={styles.authorName}>{thread.topic.Author.Title}</span>
                      </div>
                      <div className={styles.topicMeta}>
                        <span className={styles.date}>
                          {this.formatDate(thread.topic.Created)}
                        </span>
                        <span className={styles.repliesCount}>
                          {thread.replies.length} {thread.replies.length === 1 ? 'reply' : 'replies'}
                        </span>
                      </div>
                    </div>
                    
                    <h3 className={styles.topicTitle}>
                      {escape(thread.topic.Title)}
                    </h3>
                    
                    <div 
                      className={styles.topicBody}
                      dangerouslySetInnerHTML={{ __html: decodeHtml(thread.topic.Body)}}
                    />
                    
                    <div className={styles.topicActions}>
                      <DefaultButton 
                        text="Reply" 
                        onClick={() => this.toggleReplyForm(thread.topic.Id)}
                      />
                      {thread.replies.length > 0 && (
                        <DefaultButton
                          text={isExpanded ? "Hide Replies" : "Show Replies"}
                          onClick={() => this.toggleExpandThread(thread.topic.Id)}
                        />
                      )}
                    </div>
                    
                    {replyingToId === thread.topic.Id && (
                      <div className={styles.replyForm}>
                        <TextField
                          label="Your Reply"
                          multiline
                          rows={4}
                          value={replyBody}
                          onChange={this.handleReplyBodyChange}
                          required
                        />
                        <div className={styles.replyFormButtons}>
                          <PrimaryButton
                            text="Submit"
                            onClick={this.submitReply}
                            disabled={!replyBody.trim()}
                          />
                          <DefaultButton
                            text="Cancel"
                            onClick={() => this.toggleReplyForm(thread.topic.Id)}
                          />
                        </div>
                      </div>
                    )}
                  </div>
                  
                  {isExpanded && thread.replies.length > 0 && (
                    <div className={styles.replies}>
                      {thread.replies.map(reply => (
                        <div key={reply.Id} className={styles.reply}>
                          <div className={styles.replyHeader}>
                            <div className={styles.authorInfo}>
                            <img 
  src={reply.Author.Picture || 'https://static2.sharepointonline.com/files/fabric/office-ui-fabric-react-assets/persona-female.png'} 
  alt={reply.Author.Title} 
  className={styles.authorImage}
/>

                              <span className={styles.authorName}>{reply.Author.Title}</span>
                            </div>
                            <span className={styles.date}>
                              {this.formatDate(reply.Created)}
                            </span>
                          </div>
                          <div 
                            className={styles.replyBody}
                            dangerouslySetInnerHTML={{ __html: decodeHtml(reply.Body) }}
                            />
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              );
            })}
          </div>
        </div>
        
        <Dialog
          hidden={!showNewTopicDialog}
          onDismiss={this.closeNewTopicDialog}
          dialogContentProps={{
            type: DialogType.normal,
            title: 'Start a New Discussion'
          }}
          modalProps={{
            isBlocking: false,
            styles: { main: { maxWidth: 600 } }
          }}
        >
          <TextField
            label="Title"
            required
            value={newTopicTitle}
            onChange={this.handleNewTopicTitleChange}
          />
          <TextField
            label="Content"
            multiline
            rows={6}
            required
            value={newTopicBody}
            onChange={this.handleNewTopicBodyChange}
          />
          <DialogFooter>
            <PrimaryButton 
              onClick={this.submitNewTopic} 
              text="Create" 
              disabled={!newTopicTitle.trim() || !newTopicBody.trim()}
            />
            <DefaultButton onClick={this.closeNewTopicDialog} text="Cancel" />
          </DialogFooter>
        </Dialog>
      </div>
    );
  }
}