import * as React from 'react';
import type { IQuoteOfTheDayProps } from './IQuoteOfTheDayProps';
import { useEffect, useState } from 'react';

import { spfi } from '@pnp/sp';
import { SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';

const QuoteOfTheDay: React.FC<IQuoteOfTheDayProps> = ({ context, language = 'en' }) => {
  const [quote, setQuote] = useState<any>(null);
  const [loading, setLoading] = useState<boolean>(true);
  const [error, setError] = useState<string>('');
  const isArabic = language === 'ar';

  const listName = 'QuoteOfTheDay';

  useEffect(() => {
    const fetchQuote = async () => {
      // Construct the absolute URL for the English site to avoid path duplication
      const baseUrl = window.location.origin;
      const englishSiteUrl = `${baseUrl}/sites/DubaiHealth/English`;
      const sp = spfi(englishSiteUrl).using(SPFx(context));
      try {
        const items = await sp.web.lists.getByTitle(listName).items
          .top(1)
          .orderBy('Modified', false)
          .select('*')();
        
        if (items && items.length > 0) {
          setQuote(items[0]);
        } else {
          setError('No quotes found.');
        }
      } catch (err) {
        console.error('Fetch error:', err);
        setError('Error fetching data.');
      } finally {
        setLoading(false);
      }
    };
    fetchQuote();
  }, [context]);

  if (loading) {
    return <div className="quote-of-the-day"><p>Loading quote...</p></div>;
  }

  if (error) {
    return <div className="quote-of-the-day"><p style={{ color: 'red' }}>{error}</p></div>;
  }

  if (!quote) {
    return <div className="quote-of-the-day"><p>No quote available.</p></div>;
  }

  const quoteText = isArabic ? quote.ArabicQuoteText : quote.EnglishQuoteText;
  const author = isArabic ? quote.ArabicAuthor : quote.EnglishAuthor;
  const title = isArabic ? quote.Arabic_Title : quote.English_Title;

  if (!quoteText) {
    return <div className="quote-of-the-day"><p>No {isArabic ? "Arabic" : "English"} quote text available.</p></div>;
  }

  // Fallback titles if no title is provided in the list
  const defaultTitle = isArabic ? 'اقتباس اليوم' : 'Quote of the Day';
  const displayTitle = title || defaultTitle;

  return (
    <div className={`quote-of-the-day ${isArabic ? 'rtl' : ''}`}>
      <div className="quote-header">
        <svg width="72" height="3" viewBox="0 0 72 3" fill="none" xmlns="http://www.w3.org/2000/svg" className="line-svg">
          <rect y="0.75" width="72" height="1.5" rx="0.75" fill="#0A233C" />
        </svg>
        <h2 className="quote-title">{displayTitle}</h2>
      </div>

      <div className="quote-body">
        <div className="quote-svg top-left">
          <svg width="17" height="14" viewBox="0 0 17 14" fill="none" xmlns="http://www.w3.org/2000/svg">
            <path d="M3.51427 10.1039C2.83683 9.46575 2.47311 8.75 2.47311 7.58975..." fill="#3B4F63" />
          </svg>
        </div>

        {author && <p className="quote-author"> {author}</p>}
        <p className="quote-text">{quoteText}</p>

        <div className="quote-svg bottom-right">
          <svg width="17" height="14" viewBox="0 0 17 14" fill="none" xmlns="http://www.w3.org/2000/svg">
            <path d="M13.2707 10.1039C13.9482 9.46575 14.3119 8.75 14.3119 7.58975..." fill="#3B4F63" />
          </svg>
        </div>
      </div>
    </div>
  );
};

export default QuoteOfTheDay;