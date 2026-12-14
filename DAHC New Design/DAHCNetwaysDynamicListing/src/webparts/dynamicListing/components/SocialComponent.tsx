import * as React from 'react';
import * as ReactDOM from 'react-dom';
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
  ProcessStatus?: string; // 'Pending' | 'Approved' | 'Rejected' — empty means legacy (treated as Approved)
}

const countRenderedComments = (nodes: IComment[]): number => {
  return nodes.reduce((total, node) => {
    const status = normalizeProcessStatus(node.ProcessStatus);
    const selfCount = status === 'pending' ? 0 : 1;
    return total + selfCount + countRenderedComments(node.Replies || []);
  }, 0);
};

const normalizeProcessStatus = (value?: string): '' | 'approved' | 'pending' | 'rejected' => {
  const normalized = String(value || '').trim().toLowerCase();
  if (!normalized) {
    return '';
  }
  if (normalized === 'approved') {
    return 'approved';
  }
  if (normalized === 'pending') {
    return 'pending';
  }
  if (normalized === 'rejected') {
    return 'rejected';
  }
  return '';
};

const SocialComponent: React.FC<ISocialComponentProps> = ({
  context, listName, itemId, enableLikes, enableComments, newsWebUrl, onCommentsOpen, onCommentsClose
}) => {
  const [likes, setLikes] = React.useState<number>(0);
  const [comments, setComments] = React.useState<IComment[]>([]);
  const [newComment, setNewComment] = React.useState<string>("");
  const [isCommentsExpanded, setIsCommentsExpanded] = React.useState<boolean>(false);
  const [hasLiked, setHasLiked] = React.useState<boolean>(false);
  const [isLikeProcessing, setIsLikeProcessing] = React.useState<boolean>(false);

  const [currentUserId, setCurrentUserId] = React.useState<number | null>(null);
  const [currentUserTitle, setCurrentUserTitle] = React.useState<string>("");

  const [commentsTotal, setCommentsTotal] = React.useState<number>(0);
  const [replyToId, setReplyToId] = React.useState<number | null>(null);
  const [replyText, setReplyText] = React.useState<string>('');

  // inline edit state
  const [editingId, setEditingId] = React.useState<number | null>(null);
  const [editText, setEditText] = React.useState<string>('');
  const [confirmDeleteId, setConfirmDeleteId] = React.useState<number | null>(null);
  const [openMenuId, setOpenMenuId] = React.useState<number | null>(null);

  // Language detection
  const isArabic = React.useMemo(() => {
    return window.location.href.toLowerCase().includes('/arabic') ||
      window.location.href.toLowerCase().includes('/ar');
  }, []);

  const sp = React.useMemo(() => spfi().using(SPFx(context)), [context]);
  const spNews = React.useMemo(() => {
    return newsWebUrl ? spfi(newsWebUrl).using(SPFx(context)) : sp;
  }, [newsWebUrl, context, sp]);

  const SOCIAL_APPROVED_VIEW = 'Approved Items (Published)';
  const getApprovedSocialItems = React.useCallback(async (
    actionType: 'like' | 'comment',
    selectFields: string[],
    options?: {
      extraFilter?: string;
      orderByField?: string;
      descending?: boolean;
    }
  ): Promise<any[]> => {
    const safeList = listName.replace(/'/g, "''");
    const where = [
      `ActionType eq '${actionType}'`,
      `ItemId eq ${itemId}`,
      `ListName eq '${safeList}'`,
      options?.extraFilter ? String(options.extraFilter) : ''
    ].filter(Boolean).join(' and ');

    // console.log('[SocialComponent][getApprovedSocialItems] actionType:', actionType, '| filter:', where);

    const runQuery = async (useApprovedView: boolean): Promise<any[]> => {
      let query: any = spNews.web.lists.getByTitle('News Likes And Comments').items as any;
      if (useApprovedView && typeof query.inView === 'function') {
        query = query.inView(SOCIAL_APPROVED_VIEW);
        // console.log('[SocialComponent][getApprovedSocialItems] Using approved view:', SOCIAL_APPROVED_VIEW);
      } else if (useApprovedView) {
        // console.warn('[SocialComponent][getApprovedSocialItems] ⚠️ inView not available on query object, proceeding without view');
      }
      query = query.filter(where).select(...selectFields);
      if (options?.orderByField) {
        query = query.orderBy(options.orderByField, options.descending !== true);
      }
      const results = await query();
      // console.log('[SocialComponent][getApprovedSocialItems] Query result count:', results.length, '(useApprovedView:', useApprovedView, ')');
      return results;
    };

    try {
      return await runQuery(true);
    } catch (viewError: any) {
      console.warn('[SocialComponent] Approved view query failed, fallback to list query', viewError);
      return runQuery(false);
    }
  }, [spNews, listName, itemId]);

  React.useEffect(() => {
    const initialize = async () => {
      try {
        const me = await sp.web.currentUser();
        setCurrentUserId(me.Id);
        setCurrentUserTitle(me.Title);

        // await ensureColumnsExist();
        await loadSocialData();
        await checkIfUserLiked();
        await loadComments();
      } catch (error) {
        console.error("Error initializing SocialComponent:", error);
      }
    };
    initialize();
  }, [listName, itemId]);

  // Close menu when clicking outside
  React.useEffect(() => {
    const handleClickOutside = (event: MouseEvent) => {
      if (openMenuId !== null) {
        const target = event.target as HTMLElement;
        if (!target.closest('.scMenuButton') && !target.closest('.scMenuDropdown')) {
          setOpenMenuId(null);
        }
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    return () => document.removeEventListener('mousedown', handleClickOutside);
  }, [openMenuId]);

  // Auto-scroll dropdown into view when it opens
  React.useEffect(() => {
    if (openMenuId !== null) {
      // Use setTimeout to ensure DOM is updated
      const timeoutId = setTimeout(() => {
        // Find all menu buttons and their associated dropdowns
        const menuContainers = document.querySelectorAll('.scMenuContainer');

        menuContainers.forEach(container => {
          const dropdown = container.querySelector('.scMenuDropdown') as HTMLElement;
          const menuButton = container.querySelector('.scMenuButton') as HTMLElement;

          if (dropdown && menuButton && dropdown.offsetParent !== null) {
            // Find the scrollable container (scModalBody)
            const modalBody = dropdown.closest('.scModalBody') as HTMLElement;

            if (modalBody) {
              // Get current positions
              const buttonRect = menuButton.getBoundingClientRect();
              const dropdownRect = dropdown.getBoundingClientRect();
              const containerRect = modalBody.getBoundingClientRect();

              // Check if there's enough space below, if not, flip to top
              const spaceBelow = containerRect.bottom - buttonRect.bottom;
              const spaceAbove = buttonRect.top - containerRect.top;
              const dropdownHeight = dropdownRect.height;

              // If not enough space below but enough above, flip dropdown
              if (spaceBelow < dropdownHeight + 10 && spaceAbove > dropdownHeight + 10) {
                dropdown.style.top = 'auto';
                dropdown.style.bottom = '100%';
                dropdown.style.marginTop = '0';
                dropdown.style.marginBottom = '4px';
              } else {
                // Reset to default (below button)
                dropdown.style.top = '100%';
                dropdown.style.bottom = 'auto';
                dropdown.style.marginTop = '4px';
                dropdown.style.marginBottom = '0';
              }

              // Recalculate after potential flip
              const newDropdownRect = dropdown.getBoundingClientRect();

              // Check if dropdown is below the visible area
              if (newDropdownRect.bottom > containerRect.bottom) {
                // Scroll to show the dropdown
                const scrollOffset = newDropdownRect.bottom - containerRect.bottom + 10; // 10px padding
                modalBody.scrollBy({ top: scrollOffset, behavior: 'smooth' });
              }
              // Check if dropdown is above the visible area
              else if (newDropdownRect.top < containerRect.top) {
                // Scroll to show the dropdown
                const scrollOffset = newDropdownRect.top - containerRect.top - 10; // 10px padding
                modalBody.scrollBy({ top: scrollOffset, behavior: 'smooth' });
              }
            }
          }
        });
      }, 0);

      return () => {
        clearTimeout(timeoutId);
        // Reset dropdown positions when closing
        const menuContainers = document.querySelectorAll('.scMenuContainer');
        menuContainers.forEach(container => {
          const dropdown = container.querySelector('.scMenuDropdown') as HTMLElement;
          if (dropdown) {
            dropdown.style.top = '';
            dropdown.style.bottom = '';
            dropdown.style.marginTop = '';
            dropdown.style.marginBottom = '';
          }
        });
      };
    }
  }, [openMenuId]);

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


  // const ensureColumnsExist = async () => {
  //   try {
  //     const list = await sp.web.lists.ensure('News Likes And Comments', 'Stores likes and comments for news items', 100);

  //     const requiredColumns = [
  //       { name: 'ItemId', type: 'Number', description: 'ID of the associated item' },
  //       { name: 'ActionType', type: 'Choice', description: 'Type of action', choices: ['like', 'comment', 'CommentLike'] },
  //       { name: 'UserId', type: 'Number', description: 'ID of the user who performed the action' },
  //       { name: 'CommentText', type: 'Text', description: 'Text of the comment', length: 255 },
  //       { name: 'ListName', type: 'Text', description: 'Name of the source list', length: 255 },
  //       { name: 'UserDisplayName', type: 'Text', description: 'Display name of user', length: 255 },
  //       { name: 'ActionDateTime', type: 'DateTime', description: 'When action occurred' },
  //       { name: 'LikedBy', type: 'Note', description: 'Users who liked this comment' },
  //       { name: 'ParentCommentId', type: 'Number', description: 'Id of parent comment (null for root)' }
  //     ];

  //     const fields = await list.list.fields();
  //     const fieldNames = fields.map((f: any) => f.InternalName);

  //     for (const column of requiredColumns) {
  //       if (!fieldNames.includes(column.name)) {
  //         try {
  //           if (column.type === 'Number') {
  //             await list.list.fields.addNumber(column.name, { Description: column.description });
  //           } else if (column.type === 'Choice') {
  //             await list.list.fields.addChoice(column.name, { Description: column.description, Choices: column.choices || [] });
  //           } else if (column.type === 'Text') {
  //             await list.list.fields.addText(column.name, { MaxLength: column.length || 255, Description: column.description });
  //           } else if (column.type === 'DateTime') {
  //             await list.list.fields.addDateTime(column.name, { Description: column.description, DisplayFormat: 1 });
  //           } else if (column.type === 'Note') {
  //             await list.list.fields.addMultilineText(column.name, { Description: column.description, RichText: false });
  //           }
  //         } catch (addError: any) {
  //           if (!addError?.message?.includes('already exists')) {
  //             console.error(`Error adding column ${column.name}:`, addError);
  //           }
  //         }
  //       }
  //     }
  //   } catch (error) {
  //     console.error("Error ensuring columns exist:", error);
  //   }
  // };

  //this wen relying on two lists, News and News Likes And Comments
  // const loadSocialData = async () => {
  //   try {
  //     const item = await spNews.web.lists.getByTitle(listName).items.getById(itemId).select("likes")();
  //     setLikes(item.likes || 0);
  //   } catch (error) {
  //     console.error("Error loading social data:", error);
  //   }
  // };

  // ✅ Better approach - count from News Likes And Comments
  const loadSocialData = async () => {
    const likeRecords = await getApprovedSocialItems('like', ['Id', 'UserId']);

    // Count unique users to avoid inflated totals from any historic duplicate rows.
    const uniqueUsers = new Set<string>();
    likeRecords.forEach((row: any) => {
      const uid = Number(row?.UserId);
      if (Number.isFinite(uid) && uid > 0) {
        uniqueUsers.add(`u:${uid}`);
      } else {
        uniqueUsers.add(`r:${String(row?.Id || '')}`);
      }
    });

    setLikes(uniqueUsers.size);
  };

  const loadComments = async () => {
    try {
      const user = await sp.web.currentUser();
      // console.log('[SocialComponent][loadComments] Current user from sp.web:', { Id: user.Id, Title: user.Title, LoginName: user.LoginName });

      // Also check if user identity differs on the news web
      if (newsWebUrl) {
        try {
          const newsUser = await spNews.web.currentUser();
          // console.log('[SocialComponent][loadComments] Current user from spNews.web:', { Id: newsUser.Id, Title: newsUser.Title, LoginName: newsUser.LoginName });
          if (newsUser.Id !== user.Id) {
            // console.warn('[SocialComponent][loadComments] ⚠️ USER ID MISMATCH! sp.web userId:', user.Id, 'spNews.web userId:', newsUser.Id);
          }
        } catch (newsUserErr) {
          console.error('[SocialComponent][loadComments] Failed to get currentUser from spNews:', newsUserErr);
        }
      }

      // console.log('[SocialComponent][loadComments] Fetching approved comments via getApprovedSocialItems...');
      const items = await getApprovedSocialItems(
        'comment',
        ["Id", "CommentText", "UserDisplayName", "ActionDateTime", "LikedBy", "UserId", "ParentCommentId", "ProcessStatus"],
        { orderByField: 'ActionDateTime', descending: true }
      );
      // console.log('[SocialComponent][loadComments] Approved view returned', items.length, 'items');
      // if (items.length > 0) {
      //   console.log('[SocialComponent][loadComments] Sample approved items:', items.slice(0, 3).map((it: any) => ({ Id: it.Id, ProcessStatus: it.ProcessStatus, UserId: it.UserId })));
      // }

      const flat: IComment[] = items.map((it: any) => ({
        Id: it.Id,
        Author: it.UserDisplayName,
        CommentText: it.CommentText,
        Date: it.ActionDateTime,
        LikesCount: Array.from(new Set(String(it.LikedBy || '').split(';').map((n: string) => n.trim()).filter(Boolean))).length,
        HasLiked: Array.from(new Set(String(it.LikedBy || '').split(';').map((n: string) => n.trim()).filter(Boolean))).includes(user.Title),
        UserId: it.UserId,
        ParentCommentId: it.ParentCommentId || null,
        LikedBy: it.LikedBy || '',
        ProcessStatus: it.ProcessStatus || ''
      }));

      // --- Fetch pending comments for current user ---
      const pendingFilter = `ActionType eq 'comment' and ItemId eq ${itemId} and ListName eq '${listName.replace(/'/g, "''")}' and UserId eq ${user.Id} and ProcessStatus eq 'Pending'`;
      // console.log('[SocialComponent][loadComments] Pending query filter:', pendingFilter);

      let pendingMine: any[] = [];
      try {
        pendingMine = await spNews.web.lists.getByTitle('News Likes And Comments')
          .items
          .filter(pendingFilter)
          .select("Id", "CommentText", "UserDisplayName", "ActionDateTime", "LikedBy", "UserId", "ParentCommentId", "ProcessStatus")
          .orderBy("ActionDateTime", false)();
        // console.log('[SocialComponent][loadComments] Pending query returned', pendingMine.length, 'items');
        // if (pendingMine.length > 0) {
        //   console.log('[SocialComponent][loadComments] Pending items:', pendingMine.map((it: any) => ({ Id: it.Id, ProcessStatus: it.ProcessStatus, UserId: it.UserId, CommentText: it.CommentText?.substring(0, 30) })));
        // }
      } catch (pendingErr: any) {
        console.error('[SocialComponent][loadComments] Pending query failed:', pendingErr);
      }

      pendingMine.forEach((it: any) => {
        if (!flat.some(comment => comment.Id === it.Id)) {
          flat.push({
            Id: it.Id,
            Author: it.UserDisplayName,
            CommentText: it.CommentText,
            Date: it.ActionDateTime,
            LikesCount: 0,
            HasLiked: false,
            UserId: it.UserId,
            ParentCommentId: it.ParentCommentId || null,
            LikedBy: it.LikedBy || '',
            ProcessStatus: it.ProcessStatus || ''
          });
        }
      });

      // --- Approval filtering ---
      const isApprovedOrLegacy = (c: IComment) => {
        const status = normalizeProcessStatus(c.ProcessStatus);
        return status === '' || status === 'approved';
      };
      const isPendingMine = (c: IComment) => {
        return normalizeProcessStatus(c.ProcessStatus) === 'pending' && Number(c.UserId) === user.Id;
      };
      const visibleFlat = flat.filter(c => isApprovedOrLegacy(c) || isPendingMine(c));
      // console.log('[SocialComponent][loadComments] Filtering: flat total =', flat.length, '| visible =', visibleFlat.length, '| pending-mine kept =', visibleFlat.filter(c => normalizeProcessStatus(c.ProcessStatus) === 'pending').length);

      // build tree
      const byId = new Map<number, IComment>();
      visibleFlat.forEach(c => byId.set(c.Id, { ...c, Replies: [] }));
      const roots: IComment[] = [];
      byId.forEach(c => {
        if (c.ParentCommentId) {
          const p = byId.get(c.ParentCommentId);
          if (p) (p.Replies as IComment[]).push(c);
        } else {
          roots.push(c);
        }
      });

      const sortCommentsByDate = (comments: IComment[]): IComment[] => {
        return comments
          .map(comment => ({
            ...comment,
            Replies: comment.Replies ? sortCommentsByDate(comment.Replies) : []
          }))
          .sort((a, b) => new Date(b.Date).getTime() - new Date(a.Date).getTime());
      };

      const sortedRoots = sortCommentsByDate(roots);
      setComments(sortedRoots);
      setCommentsTotal(countRenderedComments(sortedRoots));
      // console.log('[SocialComponent][loadComments] Final: roots =', sortedRoots.length, '| commentsTotal =', countRenderedComments(sortedRoots));
    } catch (error) {
      console.error("Error loading comments:", error);
    }
  };

  const checkIfUserLiked = async () => {
    try {
      const user = await sp.web.currentUser();
      const items = await getApprovedSocialItems('like', ["Id"], {
        extraFilter: `UserId eq ${user.Id}`
      });
      setHasLiked(items.length > 0);
    } catch (error) {
      console.error("Error checking if user liked:", error);
      setHasLiked(false);
    }
  };

  const logActivity = async (actionType: 'like' | 'comment', details?: string, parentCommentId?: number) => {
    try {
      const user = await sp.web.currentUser();
      const safeList = listName.replace(/'/g, "''");
      // console.log('[SocialComponent][logActivity] Starting:', { actionType, itemId, listName, userId: user.Id, userTitle: user.Title, parentCommentId });

      // Enforce one like per user per item at write-time as an extra safety net.
      if (actionType === 'like') {
        const existing = await spNews.web.lists.getByTitle('News Likes And Comments')
          .items
          .filter(`ActionType eq 'like' and ItemId eq ${itemId} and ListName eq '${safeList}' and UserId eq ${user.Id}`)
          .select('Id')
          .top(1)();
        if (existing.length > 0) {
          // console.log('[SocialComponent][logActivity] Like already exists, skipping');
          return;
        }
      }

      const payload: any = {
        ActionType: actionType,
        ItemId: itemId,
        ListName: listName,
        UserId: user.Id,
        UserDisplayName: user.Title,
        CommentText: actionType === 'comment' ? details : '',
        ActionDateTime: new Date().toISOString()
      };
      if (actionType === 'comment') {
        payload.ParentCommentId = parentCommentId ?? null;
        payload.ProcessStatus = 'Pending'; // Requires moderator approval before being publicly visible
      }
      // console.log('[SocialComponent][logActivity] Payload being written:', payload);

      await spNews.web.lists.getByTitle('News Likes And Comments').items.add(payload);
      // console.log('[SocialComponent][logActivity] Item created successfully.');
    } catch (error: any) {
      console.error("Error logging activity:", error);
      if (error?.status === 403 || error?.status === 401) {
        console.error('[SocialComponent][logActivity] PERMISSION DENIED: User cannot write to "News Likes And Comments" list on news web.');
      }
    }
  };

  //this when relying on two lists , News and News Likes And Comments
  // const handleLike = async () => {
  //   try {
  //     const list = spNews.web.lists.getByTitle(listName);
  //     const newLikes = hasLiked ? Math.max(0, likes - 1) : likes + 1;
  //     await list.items.getById(itemId).update({ likes: newLikes });

  //     if (hasLiked) {
  //       const user = await sp.web.currentUser();
  //       const safeList = listName.replace(/'/g, "''");
  //       const items = await spNews.web.lists.getByTitle('News Likes And Comments')
  //         .items.filter(`ActionType eq 'like' and ItemId eq ${itemId} and ListName eq '${safeList}' and UserId eq ${user.Id}`)
  //         .select("Id")();
  //       for (const it of items) {
  //         await spNews.web.lists.getByTitle('News Likes And Comments').items.getById(it.Id).delete();
  //       }
  //     } else {
  //       await logActivity('like');
  //     }

  //     setLikes(newLikes);
  //     setHasLiked(!hasLiked);
  //   } catch (error) {
  //     console.error("Error updating likes:", error);
  //   }
  // };

  // ✅ Better approach - just add/remove record
  const handleLike = async () => {
    if (isLikeProcessing) return;
    setIsLikeProcessing(true);

    try {
      const user = await sp.web.currentUser();
      const safeList = listName.replace(/'/g, "''");

      // Read server truth first (do not rely only on local hasLiked state).
      const existingLikes = await spNews.web.lists.getByTitle('News Likes And Comments')
        .items
        .filter(`ActionType eq 'like' and ItemId eq ${itemId} and ListName eq '${safeList}' and UserId eq ${user.Id}`)
        .select('Id')();

      if (existingLikes.length > 0) {
        // Remove all duplicates for this user-item pair.
        for (const it of existingLikes) {
          await spNews.web.lists.getByTitle('News Likes And Comments')
            .items.getById(it.Id).delete();
        }
        setHasLiked(false);
      } else {
        await logActivity('like');
        setHasLiked(true);
      }

      // Reload count from News Likes And Comments
      await loadSocialData();
    } catch (error) {
      console.error("Error updating likes:", error);
    } finally {
      setIsLikeProcessing(false);
    }
  };

  //should be removed from everywhere if only relying on newslikescomments  
  // const updateNewsCommentsField = async (countOverride?: number) => {
  //   try {
  //     const safeList = listName.replace(/'/g, "''");
  //     let total = typeof countOverride === 'number' ? countOverride : 0;

  //     if (typeof countOverride !== 'number') {
  //       const rows = await spNews.web.lists.getByTitle('News Likes And Comments')
  //         .items.filter(`ActionType eq 'comment' and ItemId eq ${itemId} and ListName eq '${safeList}'`)
  //         .select('Id').top(5000)();
  //       total = rows.length;
  //     }
  //     await spNews.web.lists.getByTitle(listName).items.getById(itemId).update({ Comments: total });
  //   } catch (e) {
  //     console.error('Error syncing Comments field on News item:', e);
  //   }
  // };

  const submitReply = async (parentId: number) => {
    const text = replyText.trim();
    if (!text) return;
    try {
      await logActivity('comment', text, parentId);
      setReplyText('');
      setReplyToId(null);
      await loadComments();
      // await updateNewsCommentsField(); //should be removed from everywhere if only relying on newslikescomments list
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
      // await updateNewsCommentsField(); //should be removed from everywhere if only relying on newslikescomments list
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

      const status = normalizeProcessStatus(comment.ProcessStatus);
      if (status !== '' && status !== 'approved') {
        return;
      }

      const likedBySet = new Set(
        String(comment.LikedBy || '')
          .split(';')
          .map((name) => name.trim())
          .filter(Boolean)
      );

      if (likedBySet.has(user.Title)) {
        likedBySet.delete(user.Title);
      } else {
        likedBySet.add(user.Title);
      }

      const nextLikedBy = Array.from(likedBySet).join(';');
      await spNews.web.lists.getByTitle('News Likes And Comments').items.getById(commentId).update({ LikedBy: nextLikedBy });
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

  // Collect all reply IDs recursively (for cascade delete)
  const collectReplyIds = (comment: IComment): number[] => {
    const ids: number[] = [];
    if (comment.Replies && comment.Replies.length > 0) {
      comment.Replies.forEach(reply => {
        ids.push(reply.Id);
        ids.push(...collectReplyIds(reply));
      });
    }
    return ids;
  };

  // id-based edit (roots & replies)
  const handleEditCommentById = async (commentId: number, newCommentText: string) => {
    try {
      await spNews.web.lists.getByTitle('News Likes And Comments')
        .items.getById(commentId)
        .update({ CommentText: newCommentText, ActionDateTime: new Date().toISOString() });
      await loadComments();
    } catch (e) {
      console.error('Error editing comment:', e);
    }
  };

  // id-based delete (roots & replies) - with cascade delete of replies
  const handleDeleteCommentById = async (commentId: number) => {
    try {
      // Find the comment to get all its replies
      const comment = findCommentById(comments, commentId);
      if (comment) {
        // Collect all reply IDs recursively
        const replyIds = collectReplyIds(comment);

        // Delete all replies first
        for (const replyId of replyIds) {
          try {
            await spNews.web.lists.getByTitle('News Likes And Comments').items.getById(replyId).delete();
          } catch (e) {
            console.error(`Error deleting reply ${replyId}:`, e);
          }
        }
      }

      // Delete the parent comment
      await spNews.web.lists.getByTitle('News Likes And Comments').items.getById(commentId).delete();
      await loadComments();
    } catch (e) {
      console.error('Error deleting comment:', e);
    }
  };

  // Format date as "01 Aug 2025" (English) or "01 يناير 2025" (Arabic with English digits)
  const formatDate = (dateString: string): string => {
    const date = new Date(dateString);
    const day = String(date.getDate()).padStart(2, '0');
    const year = date.getFullYear();

    if (isArabic) {
      const arabicMonths = [
        'يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو',
        'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'
      ];
      const month = arabicMonths[date.getMonth()];
      return `${day} ${month} ${year}`;
    } else {
      // English formatting
      const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
      const month = months[date.getMonth()];
      return `${day} ${month} ${year}`;
    }
  };
  // Keep numbers in English digits on Arabic pages
  const toArabicNumber = (value: number | string): string => {
    return value.toString();
  };

  // Helper to check if any child is being edited or replied to
  const hasChildBeingEditedOrReplied = (comment: IComment): boolean => {
    if (!comment.Replies || comment.Replies.length === 0) return false;
    const result = comment.Replies.some(reply => {
      const isChildEditing = editingId === reply.Id;
      const isChildReplying = replyToId === reply.Id;
      if (isChildEditing || isChildReplying) {
        //console.log(`[hasChildActive] Comment ${comment.Id} has child ${reply.Id} being ${isChildEditing ? 'edited' : 'replied to'}`);
        return true;
      }
      return hasChildBeingEditedOrReplied(reply);
    });
    if (result) {
      //console.log(`[hasChildActive] Comment ${comment.Id} has active child - returning true`);
    }
    return result;
  };

  // recursive renderer (Reply only on level 0; inline edit replaces text)
  const renderComment = (comment: IComment, level: number) => {
    const isOwner =
      (typeof comment.UserId === 'number' && currentUserId === comment.UserId) ||
      (!!comment.Author && !!currentUserTitle && comment.Author === currentUserTitle);

    const isEditing = editingId === comment.Id;
    const isReplyingTo = replyToId === comment.Id;
    const hasChildActive = hasChildBeingEditedOrReplied(comment);

    // We no longer highlight the scChildren container - only individual comment/reply rows are highlighted
    // NOTE: When replying to a comment, we highlight the comment row itself
    // NOTE: When editing a comment/reply, we highlight the comment row itself

    // Debug logging
    console.log(`[Comment ${comment.Id} - Level ${level}]`, {
      isEditing,
      isReplyingTo,
      hasChildActive,
      editingId,
      replyToId,
      classes: `${isEditing ? ' scCommentEditing' : ''}${isEditing ? ' scCommentRowHighlighted (on scCommentContent)' : ''}${isReplyingTo ? ' scCommentContentHighlighted' : ''}`
    });

    const status = normalizeProcessStatus(comment.ProcessStatus);
    const isPending = status === 'pending';

    return (
      <div key={comment.Id} className={`${styles.scCommentRow} scCommentRow${level ? ` ${styles.scChild} scChild` : ''}${isEditing ? ' scCommentEditing' : ''}${isPending ? ' scPendingComment' : ''}`}>
        {/* Pending-approval banner — only visible to the submitter */}
        {isPending && (
          <div className="scPendingBadge">
            <svg width="12" height="12" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
              <circle cx="12" cy="12" r="10" stroke="#856404" strokeWidth="1.8"/>
              <path d="M12 7v5l3 3" stroke="#856404" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round"/>
            </svg>
            {isArabic ? 'في انتظار الموافقة' : 'Pending Approval'}
          </div>
        )}
        {/* Comment content wrapper - highlighted when editing or replying */}
        <div className={`scCommentContent${isEditing ? ' scCommentRowHighlighted' : ''}${isReplyingTo ? ' scCommentContentHighlighted' : ''}`}>
          {/* Meta row: author/date left, edit/delete right */}
          <div className={`${styles.scCommentMetaRow} scCommentMetaRow`}>
            <div className={`${styles.scCommentMeta} scCommentMeta`}>
              {/* Author name only, unread dot removed; add plain class for external styling */}
              <strong className={`${styles.scAuthor} scAuthor`}>{isOwner ? (isArabic ? "أنت" : "You") : comment.Author}</strong>
              <span className="scDateSeparator"> - </span>
              <span className={`${styles.scDate} scDate scCommentDate`}>{formatDate(comment.Date)}</span>
            </div>
            {isOwner && !isEditing && (
              <div className={`${styles.scCommentActionsRight} scCommentActionsRight scMenuContainer scMenuContainerNoBefore`}>
                {/* Three dots menu button */}
                <button
                  className="scMenuButton scMenuButtonNoBefore"
                  title={isArabic ? "خيارات" : "Options"}
                  onClick={(e) => {
                    e.stopPropagation();
                    setOpenMenuId(openMenuId === comment.Id ? null : comment.Id);
                  }}
                >
                  <svg width="13" height="3" viewBox="0 0 13 3" fill="none" xmlns="http://www.w3.org/2000/svg">
                    <path d="M10 1.25C10 0.918479 10.1317 0.600537 10.3661 0.366117C10.6005 0.131696 10.9185 0 11.25 0C11.5815 0 11.8995 0.131696 12.1339 0.366117C12.3683 0.600537 12.5 0.918479 12.5 1.25C12.5 1.58152 12.3683 1.89946 12.1339 2.13388C11.8995 2.3683 11.5815 2.5 11.25 2.5C10.9185 2.5 10.6005 2.3683 10.3661 2.13388C10.1317 1.89946 10 1.58152 10 1.25ZM5 1.25C5 0.918479 5.1317 0.600537 5.36612 0.366117C5.60054 0.131696 5.91848 0 6.25 0C6.58152 0 6.89946 0.131696 7.13388 0.366117C7.3683 0.600537 7.5 0.918479 7.5 1.25C7.5 1.58152 7.3683 1.89946 7.13388 2.13388C6.89946 2.3683 6.58152 2.5 6.25 2.5C5.91848 2.5 5.60054 2.3683 5.36612 2.13388C5.1317 1.89946 5 1.58152 5 1.25ZM0 1.25C0 0.918479 0.131696 0.600537 0.366117 0.366117C0.600537 0.131696 0.918479 0 1.25 0C1.58152 0 1.89946 0.131696 2.13388 0.366117C2.3683 0.600537 2.5 0.918479 2.5 1.25C2.5 1.58152 2.3683 1.89946 2.13388 2.13388C1.89946 2.3683 1.58152 2.5 1.25 2.5C0.918479 2.5 0.600537 2.3683 0.366117 2.13388C0.131696 1.89946 0 1.58152 0 1.25Z" fill="#3B4F63" />
                  </svg>
                </button>

                {/* Dropdown menu */}
                {openMenuId === comment.Id && (
                  <div
                    className="scMenuDropdown scMenuDropdownNoBefore"
                    onClick={(e) => e.stopPropagation()}
                  >
                    <button
                      className="scMenuEditItem"
                      onClick={() => {
                        //console.log(`[Action] Setting editingId to ${comment.Id}`);
                        setReplyToId(null);
                        setConfirmDeleteId(null);
                        setOpenMenuId(null);
                        setEditingId(comment.Id);
                        setEditText(comment.CommentText);
                        setTimeout(() => document.getElementById(`edit-${comment.Id}`)?.focus(), 0);
                      }}
                    >
                      <svg width="20" height="20" viewBox="0 0 20 20" fill="none" xmlns="http://www.w3.org/2000/svg">
                        <path d="M12.4999 5.00001L14.9999 7.50001M10.8333 16.6667H17.4999M4.16659 13.3333L3.33325 16.6667L6.66659 15.8333L16.3216 6.17835C16.634 5.8658 16.8096 5.44195 16.8096 5.00001C16.8096 4.55807 16.634 4.13423 16.3216 3.82168L16.1783 3.67835C15.8657 3.36589 15.4419 3.19037 14.9999 3.19037C14.558 3.19037 14.1341 3.36589 13.8216 3.67835L4.16659 13.3333Z" stroke="#002F70" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
                      </svg>
                      {isArabic ? "تعديل" : (level === 0 ? "Edit Comment" : "Edit Reply")}
                    </button>
                    <button
                      className="scMenuDeleteItem scMenuDeleteItemNoBefore"
                      onClick={() => {
                        setOpenMenuId(null);
                        setConfirmDeleteId(comment.Id);
                      }}
                    >
                      <svg width="16" height="16" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
                        <path d="M14.2529 2C15.7431 2 16.9881 3.17817 16.9883 4.67676V5.5752H22V6.9834H20.5596V18.5557C20.5596 20.5193 18.8322 22 16.8457 22H7.15234C5.16602 21.9999 3.43848 20.5192 3.43848 18.5557V6.9834H2V5.5752H7.01074V4.67676C7.01088 3.17817 8.2559 2 9.74609 2H14.2529ZM4.8457 18.5557C4.8457 19.6182 5.81373 20.5917 7.15234 20.5918H16.8457C18.1846 20.5918 19.1533 19.6183 19.1533 18.5557V6.9834H4.8457V18.5557ZM10.5605 17.0059H9.15332V10.5693H10.5605V17.0059ZM14.8467 10.5693V17.0059H13.4404V10.5693H14.8467ZM9.74609 3.4082C8.99189 3.4082 8.41713 3.99613 8.41699 4.67676V5.5752H15.582V4.67676C15.5819 3.99613 15.0071 3.4082 14.2529 3.4082H9.74609Z" fill="#E0396D" />
                      </svg>
                      {isArabic ? "حذف" : (level === 0 ? "Delete Comment" : "Delete Reply")}
                    </button>
                  </div>
                )}
              </div>
            )}
            {isOwner && isEditing && (
              <button
                className="scEditCancelBtn"
                onClick={() => {
                  //console.log(`[Action] Clearing editingId`);
                  setEditingId(null);
                  setEditText('');
                }}
              >
                {isArabic ? "إلغاء" : "Cancel"}
              </button>
            )}
          </div>

          {/* Inline edit replaces the text block */}
          {isEditing ? (
            <div className={`${styles.scEditInline} scEditInline scEditInlineNoBefore`}>
              <div className="scTextFieldWrapperNoBefore">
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
                  placeholder={isArabic ? "تعديل تعليقك..." : "Edit your comment…"}
                  styles={{ root: { flex: 1 }, fieldGroup: { borderRadius: 8 } }}
                />
              </div>
            </div>
          ) : (
            <div className={`${styles.scCommentText} scCommentText`}>{comment.CommentText}</div>
          )}

          <div className={`${styles.scCommentActions} scCommentActions`}>
            {/* Heart like icon for comments */}
            <button
              onClick={() => handleCommentLike(comment.Id)}
              className={`${styles.scCommentLikeBtn} scCommentLikeBtn${isPending ? ' scActionDisabled' : ''}`}
              title={comment.HasLiked ? (isArabic ? 'إلغاء الإعجاب' : 'Unlike') : (isArabic ? 'إعجاب' : 'Like')}
              aria-pressed={comment.HasLiked}
              disabled={isPending}
            >
              <svg width="18" height="17" viewBox="0 0 18 17" xmlns="http://www.w3.org/2000/svg">
                <path
                  d="M14.6 10.2778C15.792 8.98 17 7.42444 17 5.38889C17 4.09228 16.5364 2.84877 15.7113 1.93192C14.8861 1.01508 13.767 0.5 12.6 0.5C11.192 0.5 10.2 0.944444 9 2.27778C7.8 0.944444 6.808 0.5 5.4 0.5C4.23305 0.5 3.11389 1.01508 2.28873 1.93192C1.46357 2.84877 1 4.09228 1 5.38889C1 7.43333 2.2 8.98889 3.4 10.2778L9 16.5L14.6 10.2778Z"
                  stroke={comment.HasLiked ? "#002F70" : "#32AFFC"}
                  fill={comment.HasLiked ? "#32AFFC" : "none"}
                  strokeLinecap="round"
                  strokeLinejoin="round"
                />
              </svg>
            </button>
            <span className={`${styles.scCount} scCount`}>
              {toArabicNumber(comment.LikesCount)}
            </span>

            {/* Reply visible only for level 0 approved comments */}
            {level === 0 && !isEditing && !isPending && (
              <button
                className={`${styles.scReplyBtn} scReplyBtn`}
                onClick={() => {
                  const newReplyToId = replyToId === comment.Id ? null : comment.Id;
                  //console.log(`[Action] Setting replyToId to ${newReplyToId}`);
                  setReplyToId(newReplyToId);
                }}
              >
                {isArabic ? "رد" : "Reply"}
              </button>
            )}

          </div>

          {/* inline reply composer (only for level 0) */}
          {level === 0 && replyToId === comment.Id && !isEditing && (
            <div className={`${styles.scReplyRow} scReplyRow`}>
              <TextField
                value={replyText}
                onChange={(_, v) => setReplyText(v || '')}
                onKeyDown={(e) => { if (e.key === 'Enter') submitReply(comment.Id); }}
                placeholder={isArabic ? "اكتب رداً..." : "Write a reply…"}
                styles={{ root: { flex: 1 }, fieldGroup: { borderRadius: 8 } }}
              />
              {/* Send button */}
            </div>
          )}
        </div>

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
      <div className="socialComponentActions">
        {enableLikes && (
          <div style={{ display: 'flex', alignItems: 'center', gap: '5px' }}>
            <IconButton
              onClick={handleLike}
              disabled={isLikeProcessing}
              styles={{ root: { padding: 0, background: 'transparent' } }}
              title={hasLiked ? (isArabic ? 'إلغاء الإعجاب' : 'Unlike') : (isArabic ? 'إعجاب' : 'Like')}
              aria-pressed={hasLiked}
            >
              <svg width="18" height="17" viewBox="0 0 18 17" xmlns="http://www.w3.org/2000/svg">
                <path
                  d="M14.6 10.2778C15.792 8.98 17 7.42444 17 5.38889C17 4.09228 16.5364 2.84877 15.7113 1.93192C14.8861 1.01508 13.767 0.5 12.6 0.5C11.192 0.5 10.2 0.944444 9 2.27778C7.8 0.944444 6.808 0.5 5.4 0.5C4.23305 0.5 3.11389 1.01508 2.28873 1.93192C1.46357 2.84877 1 4.09228 1 5.38889C1 7.43333 2.2 8.98889 3.4 10.2778L9 16.5L14.6 10.2778Z"
                  stroke={hasLiked ? "#002F70" : "#32AFFC"}
                  fill={hasLiked ? "#32AFFC" : "none"}
                  strokeLinecap="round"
                  strokeLinejoin="round"
                />
              </svg>
            </IconButton>
            <span style={{ fontSize: '14px', color: '#333' }}>
              {toArabicNumber(likes)}
            </span>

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
              title={isArabic ? "التعليقات" : "Comments"}
            >
              <svg width="17" height="17" viewBox="0 0 17 17" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M15.625 10.875C15.625 11.2949 15.4582 11.6977 15.1613 11.9946C14.8643 12.2915 14.4616 12.4583 14.0417 12.4583H4.54167L1.375 15.625V2.95833C1.375 2.53841 1.54181 2.13568 1.83875 1.83875C2.13568 1.54181 2.53841 1.375 2.95833 1.375H14.0417C14.4616 1.375 14.8643 1.54181 15.1613 1.83875C15.4582 2.13568 15.625 2.53841 15.625 2.95833V10.875Z"
                  stroke="#FBBB4D" strokeLinecap="round" strokeLinejoin="round" />
              </svg>
            </IconButton>
            <span style={{ fontSize: '14px', color: '#333' }}>
              {toArabicNumber(commentsTotal)}
            </span>

          </div>
        )}
      </div>

      {/* Modal overlay for comments - rendered via portal to escape transform context */}
      {isCommentsExpanded && enableComments && ReactDOM.createPortal(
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
              <h4 className={`${styles.scModalTitle} scModalTitle hide-ar`}>Comments</h4>
              <h4 className={`${styles.scModalTitle} scModalTitle hide-en`}>عرض التعليقات</h4>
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
              {comments.length === 0 ? (
                <div className={`${styles.scEmpty} scEmpty`}>
                  <span className="hide-ar">Be the first to comment.</span>
                  <span className="hide-en">كن أول من يعلق.</span>
                </div>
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
                placeholder={window.location.href.toLowerCase().includes('/arabic') || window.location.href.toLowerCase().includes('/ar') ? "اكتب تعليقاً..." : "Write a comment..."}
                styles={{ root: { flex: 1 }, fieldGroup: { borderRadius: 8 } }}
              />
              {/* Send button removed */}
            </div>
          </div>
        </div>,
        document.body
      )}

      {/* Delete Confirmation Modal - rendered via portal to escape transform context */}
      {confirmDeleteId !== null && ReactDOM.createPortal(
        <div
          className="scDeleteModalOverlay"
          onClick={() => setConfirmDeleteId(null)}
          aria-modal="true"
          role="dialog"
        >
          <div className="scDeleteModal" onClick={(e) => e.stopPropagation()}>
            <div style={{ width: '100%', display: 'flex', justifyContent: 'flex-end' }}>
              <button
                type="button"
                className="btn-close"
                data-modal-action="close"
                aria-label="Close"
                onClick={() => setConfirmDeleteId(null)}
                style={{
                  background: 'none',
                  border: 'none',
                  fontSize: '1.5rem',
                  fontWeight: 'bold',
                  cursor: 'pointer',
                  padding: 0,
                  width: '30px',
                  height: '30px',
                  lineHeight: 1,
                  opacity: 0.5
                }}
              >
                ×
              </button>
            </div>

            {/* Trash Icon */}
            <div className="scDeleteModalIcon">
<svg width="90" height="86" viewBox="0 0 90 86" fill="none" xmlns="http://www.w3.org/2000/svg">
<g opacity="0.3">
<rect x="10.6851" y="10.2857" width="67.7327" height="64.8571" rx="32.4286" stroke="#FF8F8A" stroke-width="2"/>
</g>
<g opacity="0.1">
<rect x="1" y="1" width="87.1029" height="83.4286" rx="41.7143" stroke="#FF8F8A" stroke-width="2"/>
</g>
<path d="M43.4331 31.881V36.2143H44.9331V31.881H43.4331ZM43.4331 40.5476V53.5476H44.9331V40.5476H43.4331Z" fill="#FF8F8A"/>
<path d="M44.5515 21.7976C56.6214 21.7976 66.4001 31.2178 66.4001 42.7146C66.4 54.2113 56.6213 63.6306 44.5515 63.6306C32.4817 63.6306 22.7031 54.2113 22.7029 42.7146C22.7029 31.2178 32.4816 21.7976 44.5515 21.7976Z" stroke="#FF8F8A" stroke-width="1.5"/>
</svg>


            </div>

            {/* Confirmation Message */}
            <div className="scDeleteModalMessage">
              {isArabic ? (
                <>
                  <span className="scDeleteConfirmTitle">حذف هذا التعليق؟</span>
                  <br />
                  <span className="scDeleteConfirmDescription">هل أنت متأكد أنك تريد حذف هذا التعليق؟ لا يمكن التراجع عن هذا الإجراء.</span>
                </>
              ) : (
                <>
                  <span className="scDeleteConfirmTitle">Delete this comment?</span>
                  <br />
                  <span className="scDeleteConfirmDescription">Are you sure you want to delete this comment? This action can't be undone.</span>
                </>
              )}
            </div>

            {/* Action Buttons */}
            <div className="scDeleteModalButtons">
              <button
                className="scDeleteModalCancelBtn"
                onClick={() => setConfirmDeleteId(null)}
              >
                {isArabic ? "لا، إلغاء" : "No, Cancel"}
              </button>
              <button
                className="scDeleteModalDeleteBtn"
                onClick={() => {
                  if (confirmDeleteId !== null) {
                    handleDeleteCommentById(confirmDeleteId).finally(() => setConfirmDeleteId(null));
                  }
                }}
              >
                {isArabic ? "نعم، حذف" : "Yes, Delete"}
              </button>
            </div>
          </div>
        </div>,
        document.body
      )}
    </div>
  );
};

export default SocialComponent;
