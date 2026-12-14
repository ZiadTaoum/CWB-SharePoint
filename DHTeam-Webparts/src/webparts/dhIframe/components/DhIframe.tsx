// src/webparts/dhIframe/components/DhIframe.tsx
import * as React from 'react';
import styles from './DhIframe.module.scss';

const DhIframe: React.FC = () => {
  const iframeUrl = "https://lhdfncnv01.dohms.gov.ae/navigator/?desktop=portal";
  const iframeHeight = 900;

  return (
    <div className={styles.container}>
      <iframe
        src={iframeUrl}
        className={styles.iframeBox}
        style={{ height: `${iframeHeight}px` }}
        sandbox="allow-same-origin allow-scripts allow-forms allow-popups"
      />
    </div>
  );
};

export default DhIframe;
