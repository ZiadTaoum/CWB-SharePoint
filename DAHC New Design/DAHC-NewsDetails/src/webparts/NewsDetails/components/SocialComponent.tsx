import * as React from 'react';
import { spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/site-users/web";
import "@pnp/sp/fields";
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IconButton, TextField } from '@fluentui/react';

import styles from './SocialComponent.module.scss';

interface ISocialComponentProps {
  context: WebPartContext;
  listName: string;
  itemId: number;
  enableLikes: boolean;
  enableComments: boolean;
  newsWebUrl?: string;

  onCommentsOpen?: () => void;   // NEW
  onCommentsClose?: () => void;  // NEW
}

interface IComment {
  Id: number;
  Author: string;
  CommentText: string;
  Date: string;
  LikesCount: number;
  HasLiked: boolean;
  LikedBy?: string;
  UserId?: number;
  ParentCommentId?: number;
  Replies?: IComment[];
}

const SocialComponent: React.FC<ISocialComponentProps> = ({
  context, listName, itemId, enableLikes, enableComments, newsWebUrl, onCommentsOpen, onCommentsClose
}) => {
  const [likes, setLikes] = React.useState<number>(0);
  const [comments, setComments] = React.useState<IComment[]>([]);
  const [newComment, setNewComment] = React.useState<string>("");
  const [isCommentsExpanded, setIsCommentsExpanded] = React.useState<boolean>(false);
  const [hasLiked, setHasLiked] = React.useState<boolean>(false);

  const [currentUserId, setCurrentUserId] = React.useState<number | null>(null);
  const [currentUserTitle, setCurrentUserTitle] = React.useState<string>("");

  const [commentsTotal, setCommentsTotal] = React.useState<number>(0);
  const [replyToId, setReplyToId] = React.useState<number | null>(null);
  const [replyText, setReplyText] = React.useState<string>('');

  // inline edit state
  const [editingId, setEditingId] = React.useState<number | null>(null);
  const [editText, setEditText] = React.useState<string>('');
  const [confirmDeleteId, setConfirmDeleteId] = React.useState<number | null>(null);

  const sp = React.useMemo(() => spfi().using(SPFx(context)), [context]);
  const spNews = React.useMemo(() => {
    return newsWebUrl ? spfi(newsWebUrl).using(SPFx(context)) : sp;
  }, [newsWebUrl, context, sp]);

  React.useEffect(() => {
    const initialize = async () => {
      try {
        const me = await sp.web.currentUser();
        setCurrentUserId(me.Id);
        setCurrentUserTitle(me.Title);

        await ensureColumnsExist();
        await loadSocialData();
        await checkIfUserLiked();
        await loadComments();
      } catch (error) {
        console.error("Error initializing SocialComponent:", error);
      }
    };
    initialize();
  }, [listName, itemId]);

  // lock background scroll when modal is open
  React.useEffect(() => {
    if (isCommentsExpanded) {
      const original = document.body.style.overflow;
      document.body.style.overflow = 'hidden';
      return () => { document.body.style.overflow = original; };
    }
  }, [isCommentsExpanded]);

  // close modal with Esc
  React.useEffect(() => {
    if (!isCommentsExpanded) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setIsCommentsExpanded(false);
        if (typeof onCommentsClose === 'function') onCommentsClose(); // resume carousel
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [isCommentsExpanded, onCommentsClose]);


  const ensureColumnsExist = async () => {
    try {
      const list = await sp.web.lists.ensure('NewsLikesAndComments', 'Stores likes and comments for news items', 100);

      const requiredColumns = [
        { name: 'ItemId', type: 'Number', description: 'ID of the associated item' },
        { name: 'ActionType', type: 'Choice', description: 'Type of action', choices: ['like', 'comment', 'CommentLike'] },
        { name: 'UserId', type: 'Number', description: 'ID of the user who performed the action' },
        { name: 'CommentText', type: 'Text', description: 'Text of the comment', length: 255 },
        { name: 'ListName', type: 'Text', description: 'Name of the source list', length: 255 },
        { name: 'UserDisplayName', type: 'Text', description: 'Display name of user', length: 255 },
        { name: 'ActionDateTime', type: 'DateTime', description: 'When action occurred' },
        { name: 'LikedBy', type: 'Note', description: 'Users who liked this comment' },
        { name: 'ParentCommentId', type: 'Number', description: 'Id of parent comment (null for root)' }
      ];

      const fields = await list.list.fields();
      const fieldNames = fields.map((f: any) => f.InternalName);

      for (const column of requiredColumns) {
        if (fieldNames.indexOf(column.name) === -1) {
          try {
            if (column.type === 'Number') {
              await list.list.fields.addNumber(column.name, { Description: column.description });
            } else if (column.type === 'Choice') {
              await list.list.fields.addChoice(column.name, { Description: column.description, Choices: column.choices || [] });
            } else if (column.type === 'Text') {
              await list.list.fields.addText(column.name, { MaxLength: column.length || 255, Description: column.description });
            } else if (column.type === 'DateTime') {
              await list.list.fields.addDateTime(column.name, { Description: column.description, DisplayFormat: 1 });
            } else if (column.type === 'Note') {
              await list.list.fields.addMultilineText(column.name, { Description: column.description, RichText: false });
            }
          } catch (addError: any) {
            if (!addError?.message?.includes('already exists')) {
              console.error(`Error adding column ${column.name}:`, addError);
            }
          }
        }
      }
    } catch (error) {
      console.error("Error ensuring columns exist:", error);
    }
  };

  const loadSocialData = async () => {
    try {
      const item = await spNews.web.lists.getByTitle(listName).items.getById(itemId).select("likes")();
      setLikes(item.likes || 0);
    } catch (error) {
      console.error("Error loading social data:", error);
    }
  };

  const loadComments = async () => {
    try {
      const user = await sp.web.currentUser();
      const safeList = listName.replace(/'/g, "''");
      const items = await sp.web.lists.getByTitle('NewsLikesAndComments')
        .items
        .filter(`ActionType eq 'comment' and ItemId eq ${itemId} and ListName eq '${safeList}'`)
        .select("Id", "CommentText", "UserDisplayName", "ActionDateTime", "LikedBy", "UserId", "ParentCommentId")
        .orderBy("ActionDateTime", true)(); // oldest → newest

      const flat: IComment[] = items.map((it: any) => ({
        Id: it.Id,
        Author: it.UserDisplayName,
        CommentText: it.CommentText,
        Date: it.ActionDateTime,
        LikesCount: it.LikedBy ? it.LikedBy.split(';').filter(Boolean).length : 0,
        HasLiked: it.LikedBy?.includes(user.Title) || false,
        UserId: it.UserId,
        ParentCommentId: it.ParentCommentId || null,
        LikedBy: it.LikedBy || ''
      }));

      // build tree
      const byId = new Map<number, IComment>();
      flat.forEach(c => byId.set(c.Id, { ...c, Replies: [] }));
      const roots: IComment[] = [];
      byId.forEach(c => {
        if (c.ParentCommentId) {
          const p = byId.get(c.ParentCommentId);
          if (p) (p.Replies as IComment[]).push(c);
          else roots.push(c); // orphan fallback
        } else {
          roots.push(c);
        }
      });

      setComments(roots);
      setCommentsTotal(flat.length);                 // total incl. replies
      await updateNewsCommentsField(flat.length);    // sync News.Comments
    } catch (error) {
      console.error("Error loading comments:", error);
    }
  };

  const checkIfUserLiked = async () => {
    try {
      const user = await sp.web.currentUser();
      const safeList = listName.replace(/'/g, "''");
      const items = await sp.web.lists.getByTitle('NewsLikesAndComments')
        .items.filter(`ActionType eq 'like' and ItemId eq ${itemId} and ListName eq '${safeList}' and UserId eq ${user.Id}`)
        .select("Id")();
      setHasLiked(items.length > 0);
    } catch (error) {
      console.error("Error checking if user liked:", error);
      setHasLiked(false);
    }
  };

  const logActivity = async (actionType: 'like' | 'comment', details?: string, parentCommentId?: number) => {
    try {
      const user = await sp.web.currentUser();
      const payload: any = {
        ActionType: actionType,
        ItemId: itemId,
        ListName: listName,
        UserId: user.Id,
        UserDisplayName: user.Title,
        CommentText: actionType === 'comment' ? details : '',
        ActionDateTime: new Date().toISOString()
      };
      if (actionType === 'comment') payload.ParentCommentId = parentCommentId ?? null;
      await sp.web.lists.getByTitle('NewsLikesAndComments').items.add(payload);
    } catch (error) {
      console.error("Error logging activity:", error);
    }
  };

  const handleLike = async () => {
    try {
      const list = spNews.web.lists.getByTitle(listName);
      const newLikes = hasLiked ? Math.max(0, likes - 1) : likes + 1;
      await list.items.getById(itemId).update({ likes: newLikes });

      if (hasLiked) {
        const user = await sp.web.currentUser();
        const safeList = listName.replace(/'/g, "''");
        const items = await sp.web.lists.getByTitle('NewsLikesAndComments')
          .items.filter(`ActionType eq 'like' and ItemId eq ${itemId} and ListName eq '${safeList}' and UserId eq ${user.Id}`)
          .select("Id")();
        for (const it of items) {
          await sp.web.lists.getByTitle('NewsLikesAndComments').items.getById(it.Id).delete();
        }
      } else {
        await logActivity('like');
      }

      setLikes(newLikes);
      setHasLiked(!hasLiked);
    } catch (error) {
      console.error("Error updating likes:", error);
    }
  };

  const updateNewsCommentsField = async (countOverride?: number) => {
    try {
      const safeList = listName.replace(/'/g, "''");
      let total = typeof countOverride === 'number' ? countOverride : 0;

      if (typeof countOverride !== 'number') {
        const rows = await sp.web.lists.getByTitle('NewsLikesAndComments')
          .items.filter(`ActionType eq 'comment' and ItemId eq ${itemId} and ListName eq '${safeList}'`)
          .select('Id').top(5000)();
        total = rows.length;
      }
      await spNews.web.lists.getByTitle(listName).items.getById(itemId).update({ Comments: total });
    } catch (e) {
      console.error('Error syncing Comments field on News item:', e);
    }
  };

  const submitReply = async (parentId: number) => {
    const text = replyText.trim();
    if (!text) return;
    try {
      await logActivity('comment', text, parentId);
      setReplyText('');
      setReplyToId(null);
      await loadComments();
      await updateNewsCommentsField();
    } catch (e) {
      console.error('Error submitting reply:', e);
    }
  };

  const submitNewComment = async () => {
    const text = newComment.trim();
    if (!text) return;
    try {
      await logActivity('comment', text);
      setNewComment("");
      await loadComments();
      await updateNewsCommentsField();
    } catch (e) {
      console.error('Error submitting comment:', e);
    }
  };

  const handleCommentSubmit = async (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'Enter') await submitNewComment();
  };

  const handleCommentLike = async (commentId: number) => {
    try {
      const user = await sp.web.currentUser();
      const comment = findCommentById(comments, commentId);
      if (!comment) return;

      if (comment.HasLiked) {
        const currentLikes = comment.LikedBy?.split(';').filter(name => name !== user.Title).join(';') || '';
        await sp.web.lists.getByTitle('NewsLikesAndComments').items.getById(commentId).update({ LikedBy: currentLikes });
      } else {
        const currentLikes = comment.LikedBy ? `${comment.LikedBy};${user.Title}` : user.Title;
        await sp.web.lists.getByTitle('NewsLikesAndComments').items.getById(commentId).update({ LikedBy: currentLikes });
      }
      await loadComments();
    } catch (error) {
      console.error("Error updating comment like:", error);
    }
  };

  //   const openComments = () => setIsCommentsExpanded(true);
  //   const closeComments = () => setIsCommentsExpanded(false);

  // tree lookup
  const findCommentById = (nodes: IComment[], id: number): IComment | undefined => {
    for (const n of nodes) {
      if (n.Id === id) return n;
      if (n.Replies?.length) {
        const hit = findCommentById(n.Replies, id);
        if (hit) return hit;
      }
    }
    return undefined;
  };

  // id-based edit (roots & replies)
  const handleEditCommentById = async (commentId: number, newCommentText: string) => {
    try {
      await sp.web.lists.getByTitle('NewsLikesAndComments')
        .items.getById(commentId)
        .update({ CommentText: newCommentText, ActionDateTime: new Date().toISOString() });
      await loadComments();
    } catch (e) {
      console.error('Error editing comment:', e);
    }
  };

  // id-based delete (roots & replies)
  const handleDeleteCommentById = async (commentId: number) => {
    try {
      await sp.web.lists.getByTitle('NewsLikesAndComments').items.getById(commentId).delete();
      await loadComments();
    } catch (e) {
      console.error('Error deleting comment:', e);
    }
  };

  // recursive renderer (Reply only on level 0; inline edit replaces text)
  const renderComment = (comment: IComment, level: number) => {
  const isOwner =
      (typeof comment.UserId === 'number' && currentUserId === comment.UserId) ||
      (!!comment.Author && !!currentUserTitle && comment.Author === currentUserTitle);

    const isEditing = editingId === comment.Id;

  return (
  <div key={comment.Id} className={`${styles.scCommentRow}${level ? ' ' + styles.scChild : ''} scCommentRow${level ? ' scChild' : ''}`}>
        {/* Meta row: author/date left, edit/delete right */}
        <div className={`${styles.scCommentMetaRow} scCommentMetaRow`}>
          <div className={`${styles.scCommentMeta} scCommentMeta`}>
            {/* Author name only, unread dot removed; add plain class for external styling */}
            <strong className={`${styles.scAuthor} scAuthor`}>{comment.Author}</strong>
            <span className={`${styles.scDate} scDate`}>{new Date(comment.Date).toLocaleDateString()}</span>
          </div>
          {isOwner && !isEditing && (
            <div className={`${styles.scCommentActionsRight} scCommentActionsRight`}>
              <button
                className={`${styles.scEditBtn} scEditBtn`}
                title="Edit"
                onClick={() => {
                  setReplyToId(null);
                  setConfirmDeleteId(null);
                  setEditingId(comment.Id);
                  setEditText(comment.CommentText);
                  setTimeout(() => document.getElementById(`edit-${comment.Id}`)?.focus(), 0);
                }}
              >
                {/* Pencil SVG */}
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                  <path d="M16.8617 4.48667L18.5492 2.79917C19.2814 2.06694 20.4686 2.06694 21.2008 2.79917C21.9331 3.53141 21.9331 4.71859 21.2008 5.45083L10.5822 16.0695C10.0535 16.5981 9.40144 16.9868 8.68489 17.2002L6 18L6.79978 15.3151C7.01323 14.5986 7.40185 13.9465 7.93052 13.4178L16.8617 4.48667ZM16.8617 4.48667L19.5 7.12499M18 14V18.75C18 19.9926 16.9926 21 15.75 21H5.25C4.00736 21 3 19.9926 3 18.75V8.24999C3 7.00735 4.00736 5.99999 5.25 5.99999H10" stroke="#002F70" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" />
                </svg>

              </button>
              <button
                className={`${styles.scDeleteBtn} scDeleteBtn`}
                title="Delete"
                onClick={() => setConfirmDeleteId(comment.Id)}
              >
                {/* Trash SVG */}
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                  <path d="M14.2529 2C15.7431 2 16.9881 3.17817 16.9883 4.67676V5.5752H22V6.9834H20.5596V18.5557C20.5596 20.5193 18.8322 22 16.8457 22H7.15234C5.16602 21.9999 3.43848 20.5192 3.43848 18.5557V6.9834H2V5.5752H7.01074V4.67676C7.01088 3.17817 8.2559 2 9.74609 2H14.2529ZM4.8457 18.5557C4.8457 19.6182 5.81373 20.5917 7.15234 20.5918H16.8457C18.1846 20.5918 19.1533 19.6183 19.1533 18.5557V6.9834H4.8457V18.5557ZM10.5605 17.0059H9.15332V10.5693H10.5605V17.0059ZM14.8467 10.5693V17.0059H13.4404V10.5693H14.8467ZM9.74609 3.4082C8.99189 3.4082 8.41713 3.99613 8.41699 4.67676V5.5752H15.582V4.67676C15.5819 3.99613 15.0071 3.4082 14.2529 3.4082H9.74609Z" fill="#E0396D" />
                </svg>

              </button>
            </div>
          )}
        </div>

        {/* Inline edit replaces the text block */}
        {isEditing ? (
          <div className={`scEditInline`}>
            <TextField
              id={`edit-${comment.Id}`}
              value={editText}
              onChange={(_, v) => setEditText(v || '')}
              onKeyDown={(e) => {
                if (e.key === 'Enter') {
                  if (editText.trim()) {
                    handleEditCommentById(comment.Id, editText.trim()).then(() => setEditingId(null));
                  }
                } else if (e.key === 'Escape') {
                  setEditingId(null);
                  setEditText('');
                }
              }}
              placeholder="Edit your comment…"
              styles={{ root: { flex: 1 }, fieldGroup: { borderRadius: 8 } }}
            />
            <button
              className={`scCancelBtn`}
              onClick={() => { setEditingId(null); setEditText(''); }}
            >
              Cancel
            </button>
          </div>
        ) : (
          <div className={`${styles.scCommentText} scCommentText`}>{comment.CommentText}</div>
        )}

  <div className={`${styles.scCommentActions} scCommentActions`}>
          {/* Heart like icon for comments */}
          <button
            onClick={() => handleCommentLike(comment.Id)}
            className={`${styles.scCommentLikeBtn} scCommentLikeBtn`}
            title={comment.HasLiked ? 'Unlike' : 'Like'}
            aria-pressed={comment.HasLiked}
          >
            <svg width="18" height="17" viewBox="0 0 18 17" xmlns="http://www.w3.org/2000/svg">
              <path
                d="M14.6 10.2778C15.792 8.98 17 7.42444 17 5.38889C17 4.09228 16.5364 2.84877 15.7113 1.93192C14.8861 1.01508 13.767 0.5 12.6 0.5C11.192 0.5 10.2 0.944444 9 2.27778C7.8 0.944444 6.808 0.5 5.4 0.5C4.23305 0.5 3.11389 1.01508 2.28873 1.93192C1.46357 2.84877 1 4.09228 1 5.38889C1 7.43333 2.2 8.98889 3.4 10.2778L9 16.5L14.6 10.2778Z"
                stroke="#FF8F8A"
                fill={comment.HasLiked ? "#FF8F8A" : "none"}
                strokeLinecap="round"
                strokeLinejoin="round"
              />
            </svg>
          </button>
          <span className={`${styles.scCount} scCount`}>{comment.LikesCount}</span>

          {/* Reply visible only for level 0 (one level deep) */}
          {level === 0 && !isEditing && (
            <button
              className={`${styles.scReplyBtn} scReplyBtn`}
              onClick={() => setReplyToId(replyToId === comment.Id ? null : comment.Id)}
            >
              Reply
            </button>
          )}

          {/* inline delete confirm */}
          {confirmDeleteId === comment.Id && (
            <div className={`${styles.scConfirmRow} scConfirmRow`} role="alertdialog" aria-live="assertive">
              <span>Delete this comment?</span>
              <div className={`${styles.scConfirmBtns} scConfirmBtns`}>
                <button
                  className={`${styles.scDangerBtn} scDangerBtn`}
                  onClick={() => {
                    handleDeleteCommentById(comment.Id).then(() => setConfirmDeleteId(null)).catch(() => setConfirmDeleteId(null));
                  }}
                >
                  Delete
                </button>
                <button className={`${styles.scCancelBtn} scCancelBtn`} onClick={() => setConfirmDeleteId(null)}>
                  Cancel
                </button>
              </div>
            </div>
          )}
        </div>

        {/* inline reply composer (only for level 0) */}
        {level === 0 && replyToId === comment.Id && !isEditing && (
          <div className={`${styles.scReplyRow} scReplyRow`}>
            <TextField
              value={replyText}
              onChange={(_, v) => setReplyText(v || '')}
              onKeyDown={(e) => { if (e.key === 'Enter') submitReply(comment.Id); }}
              placeholder="Write a reply…"
              styles={{ root: { flex: 1 }, fieldGroup: { borderRadius: 8 } }}
            />
            {/* Send button */}
          </div>
        )}

        {!!comment.Replies?.length && (
          <div className={`${styles.scChildren} scChildren`}>
            {comment.Replies.map(child => renderComment(child, level + 1))}
          </div>
        )}
      </div>
    );
  };

  return (
  <div className={`${styles.socialComponent} socialComponent`} style={{ display: 'flex', flexDirection: 'column', gap: '10px', alignItems: 'flex-end' }}>
      {/* Likes / Comments triggers */}
      <div style={{ display: 'flex', alignItems: 'center', gap: '20px' }}>
        {enableLikes && (
          <div style={{ display: 'flex', alignItems: 'center', gap: '5px' }}>
            <IconButton
              onClick={handleLike}
              styles={{ root: { padding: 0, background: 'transparent' } }}
              title={hasLiked ? 'Unlike' : 'Like'}
              aria-pressed={hasLiked}
            >
              <svg width="18" height="17" viewBox="0 0 18 17" xmlns="http://www.w3.org/2000/svg">
                <path
                  d="M14.6 10.2778C15.792 8.98 17 7.42444 17 5.38889C17 4.09228 16.5364 2.84877 15.7113 1.93192C14.8861 1.01508 13.767 0.5 12.6 0.5C11.192 0.5 10.2 0.944444 9 2.27778C7.8 0.944444 6.808 0.5 5.4 0.5C4.23305 0.5 3.11389 1.01508 2.28873 1.93192C1.46357 2.84877 1 4.09228 1 5.38889C1 7.43333 2.2 8.98889 3.4 10.2778L9 16.5L14.6 10.2778Z"
                  stroke="#FF8F8A"
                  fill={hasLiked ? "#FF8F8A" : "none"}
                  strokeLinecap="round"
                  strokeLinejoin="round"
                />
              </svg>
            </IconButton>
            <span style={{ fontSize: '14px', color: '#333' }}>{likes}</span>
          </div>
        )}

        {enableComments && (
          <div style={{ display: 'flex', alignItems: 'center', gap: '5px' }}>
            <IconButton
              onClick={() => {
                setIsCommentsExpanded(true);
                if (typeof onCommentsOpen === "function") {
                  onCommentsOpen();
                }
              }}
              styles={{ root: { padding: 0, background: "transparent" } }}
              title="Comments"
            >
              <svg width="17" height="17" viewBox="0 0 17 17" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M15.625 10.875C15.625 11.2949 15.4582 11.6977 15.1613 11.9946C14.8643 12.2915 14.4616 12.4583 14.0417 12.4583H4.54167L1.375 15.625V2.95833C1.375 2.53841 1.54181 2.13568 1.83875 1.83875C2.13568 1.54181 2.53841 1.375 2.95833 1.375H14.0417C14.4616 1.375 14.8643 1.54181 15.1613 1.83875C15.4582 2.13568 15.625 2.53841 15.625 2.95833V10.875Z"
                  stroke="#FBBB4D" strokeLinecap="round" strokeLinejoin="round" />
              </svg>
            </IconButton>
            <span style={{ fontSize: '14px', color: '#333' }}>{commentsTotal}</span>
          </div>
        )}
      </div>

      {/* Modal overlay for comments */}
      {isCommentsExpanded && enableComments && (
        <div
          className={`${styles.scBackdrop} scBackdrop`}
          onClick={() => {
            setIsCommentsExpanded(false);
            if (typeof onCommentsClose === 'function') onCommentsClose(); // resume carousel
          }}
          aria-modal="true"
          role="dialog"
        >
          <div className={`${styles.scModal} scModal`} onClick={(e) => e.stopPropagation()}>
            {/* Header */}
            <div className={`${styles.scModalHeader} scModalHeader`}>
              <h4 className={`${styles.scModalTitle} scModalTitle`}>View Comments</h4>
              <button
                className={`${styles.scCloseBtn} scCloseBtn`}
                aria-label="Close"
                onClick={() => {
                  setIsCommentsExpanded(false);
                  if (typeof onCommentsClose === 'function') onCommentsClose(); // resume carousel
                }}
              >
                ×
              </button>
            </div>

            {/* Body */}
            <div className={`${styles.scModalBody} scModalBody`}>
              {commentsTotal === 0 ? (
                <div className={`${styles.scEmpty} scEmpty`}>Be the first to comment.</div>
              ) : (
                comments.map(c => renderComment(c, 0))
              )}
            </div>

            {/* Footer */}
            <div className={`${styles.scModalFooter} scModalFooter`}>
              <TextField
                value={newComment}
                onChange={(_, v) => setNewComment(v || '')}
                onKeyDown={handleCommentSubmit}
                placeholder="Write a comment..."
                styles={{ root: { flex: 1 }, fieldGroup: { borderRadius: 8 } }}
              />
              {/* Send button removed */}
            </div>
          </div>
        </div>
      
      )}
    </div>
  );
};

export default SocialComponent;
