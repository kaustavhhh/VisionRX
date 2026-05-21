import * as React from 'react';
import { WebPartTitle } from '@pnp/spfx-controls-react/lib/WebPartTitle';
import { Accordion } from '@pnp/spfx-controls-react/lib/Accordion';
import { IFaqProps } from './IFaqProps';
import { IFAQ } from '../../../models/IFAQ';
import styles from './Faq.module.scss';

const Faq: React.FC<IFaqProps> = (props) => {
  const { listTitle, title, displayMode, onTitleUpdate, onConfigure, service } = props;
  const [items, setItems] = React.useState<IFAQ[]>([]);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [error, setError] = React.useState<string | undefined>(undefined);

  React.useEffect(() => {
    if (!listTitle) {
      setLoading(false);
      return;
    }

    let cancelled = false;

    const fetchData = async (): Promise<void> => {
      try {
        setLoading(true);
        setError(undefined);
        const data = await service.getFaqItems(listTitle);
        if (!cancelled) {
          setItems(data);
        }
      } catch (err) {
        if (!cancelled) {
          setError(err instanceof Error ? err.message : 'Failed to load FAQ items');
        }
      } finally {
        if (!cancelled) {
          setLoading(false);
        }
      }
    };

    fetchData();

    return () => { cancelled = true; };
  }, [listTitle, service]);

  // Show placeholder when no list is configured
  if (!listTitle) {
    return (
      <div className={styles.faq}>
        <WebPartTitle
          displayMode={displayMode}
          title={title}
          updateProperty={onTitleUpdate}
        />
        <div className={styles.empty}>No list is configured for this FAQ app.</div>
        {onConfigure && (
          <button type="button" onClick={onConfigure}>Configure</button>
        )}
      </div>
    );
  }

  return (
    <div className={styles.faq}>
      <WebPartTitle
        displayMode={displayMode}
        title={title}
        updateProperty={onTitleUpdate}
      />
      {loading && <div className={styles.loading}>Loading FAQ items...</div>}
      {error && <div className={styles.error}>{error}</div>}
      {!loading && !error && items.length === 0 && (
        <div className={styles.empty}>No FAQ items found.</div>
      )}
      {!loading && !error && items.map((item) => (
        <Accordion
          key={item.ID}
          title={`${item.Letter} – ${item.Title}`}
          defaultCollapsed={true}
          className={styles.accordionItem}
        >
          <div dangerouslySetInnerHTML={{ __html: item.Body }} />
        </Accordion>
      ))}
    </div>
  );
};

export default Faq;

