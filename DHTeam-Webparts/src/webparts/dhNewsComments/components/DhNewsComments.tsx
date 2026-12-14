import * as React from 'react';
import { IDhNewsCommentsProps } from './IDhNewsCommentsProps';
import styles from './DhNewsComments.module.scss';

import { spfi, SPFx } from '@pnp/sp';
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/site-users/web"; // REQUIRED for currentUser()

// Dynamic English site resolver
const getEnglishSiteUrl = (currentUrl: string): string => {
  const base = currentUrl.split('/English')[0].split('/Arabic')[0];
  return `${base}/English`;
};

const DhNewsComments: React.FC<IDhNewsCommentsProps> = ({ context }) => {

  const currentWebUrl = context.pageContext.web.absoluteUrl;

  const englishSiteUrl = React.useMemo(
    () => getEnglishSiteUrl(currentWebUrl),
    [currentWebUrl]
  );

  const sp = React.useMemo(
    () => spfi(englishSiteUrl).using(SPFx(context)),
    [englishSiteUrl, context]
  );

  const [comment, setComment] = React.useState('');
  const [success, setSuccess] = React.useState('');
  const [error, setError] = React.useState('');
  const [isSubmitting, setIsSubmitting] = React.useState(false);

  const isArabic = window.location.href.toLowerCase().includes("arabic");

  const labels = {
    comments: isArabic ? "التعليقات" : "Comments",
    placeholder: isArabic ? "اكتب تعليقاً..." : "Write a comment...",
    post: isArabic ? "إرسال" : "POST",
    posting: isArabic ? "جاري الإرسال..." : "Posting...",
    required: isArabic ? "يرجى كتابة تعليق" : "Please write a comment",
    success: isArabic ? "تم إرسال تعليقك بنجاح" : "Your comment has been posted successfully",
    error: isArabic ? "حدث خطأ أثناء الإرسال" : "Error submitting your comment",
    missingId: isArabic ? "معرّف الخبر (CustomID) غير موجود" : "CustomID query string is missing"
  };

  const customId = new URLSearchParams(window.location.search).get("CustomID");

  const submitComment = async () => {
    setError("");
    setSuccess("");

    if (!comment.trim()) {
      setError(labels.required);
      return;
    }

    if (!customId) {
      setError(labels.missingId);
      return;
    }

    try {
      setIsSubmitting(true);

      const user = await sp.web.currentUser();

      const payload: any = {
        ActionType: "comment",
        ItemId: customId,
        ListName: "News",
        UserId: user.Id,
        UserDisplayName: user.Title,
        CommentText: comment.trim(),
        ActionDateTime: new Date().toISOString()
      };

      await sp.web.lists
        .getByTitle("News Likes And Comments")
        .items.add(payload);

      setSuccess(labels.success);
      setComment("");

    } catch (e) {
      console.error("News Comments submit error:", e);
      setError(labels.error);
    } finally {
      setIsSubmitting(false);
    }
  };

  return (
    <div className={styles.newscommentCard} dir={isArabic ? "rtl" : "ltr"}>
      <h3>{labels.comments}</h3>

      <div className={styles.msTextFieldFieldGroup}>
        <input
          type="text"
          className={styles.msTextFieldField}
          placeholder={labels.placeholder}
          value={comment}
          onChange={(e) => setComment(e.target.value)}
        />

        <button
          className={styles.postbtn}
          onClick={submitComment}
          disabled={isSubmitting}
        >
          {isSubmitting ? labels.posting : labels.post}
        </button>
      </div>

      {error && <div className={styles.alertError}>{error}</div>}
      {success && <div className={styles.alertSuccess}>{success}</div>}
    </div>
  );
};

export default DhNewsComments;
