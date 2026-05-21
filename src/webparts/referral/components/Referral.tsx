import * as React from 'react';
import { WebPartTitle } from '@pnp/spfx-controls-react/lib/WebPartTitle';
import { IReferralProps } from './IReferralProps';
import { IReferral } from '../../../models/IReferral';
import styles from './Referral.module.scss';

function formatDate(dateStr: string): string {
  if (!dateStr) return '';
  const d = new Date(dateStr);
  return d.toLocaleDateString('en-US', { year: 'numeric', month: 'short', day: 'numeric' });
}

function formatInr(value: number): string {
  return new Intl.NumberFormat('en-IN', {
    style: 'currency',
    currency: 'INR',
    maximumFractionDigits: 2
  }).format(value || 0);
}

function statusClass(status: string): string {
  const s = (status || '').toLowerCase();
  if (s === 'completed' || s === 'approved') return styles.statusCompleted;
  if (s === 'declined' || s === 'rejected') return styles.statusDeclined;
  return styles.statusPending;
}

const Referral: React.FC<IReferralProps> = (props) => {
  const { listTitle, title, displayMode, onTitleUpdate, onConfigure, service } = props;
  const [items, setItems] = React.useState<IReferral[]>([]);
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
        const data = await service.getReferralItems(listTitle);
        if (!cancelled) {
          setItems(data);
        }
      } catch (err) {
        if (!cancelled) {
          setError(err instanceof Error ? err.message : 'Failed to load referrals');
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

  if (!listTitle) {
    return (
      <div className={styles.referral}>
        <WebPartTitle
          displayMode={displayMode}
          title={title}
          updateProperty={onTitleUpdate}
        />
        <div className={styles.empty}>No list is configured for this Referrals app.</div>
        {onConfigure && (
          <button type="button" onClick={onConfigure}>Configure</button>
        )}
      </div>
    );
  }

  return (
    <div className={styles.referral}>
      <WebPartTitle
        displayMode={displayMode}
        title={title}
        updateProperty={onTitleUpdate}
      />
      {loading && <div className={styles.loading}>Loading referrals...</div>}
      {error && <div className={styles.error}>{error}</div>}
      {!loading && !error && items.length === 0 && (
        <div className={styles.empty}>No referrals found.</div>
      )}
      {!loading && !error && items.length > 0 && (
        <div className={styles.tableWrapper}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>Referrer</th>
                <th>Referred Email</th>
                <th>Date</th>
                <th>Status</th>
                <th>Reward</th>
                <th>Paid</th>
              </tr>
            </thead>
            <tbody>
              {items.map((item) => (
                <tr key={item.ID}>
                  <td>{item.Title}</td>
                  <td>{item.ReferredEmail}</td>
                  <td>{formatDate(item.ReferralDate)}</td>
                  <td>
                    <span className={`${styles.badge} ${statusClass(item.Status)}`}>
                      {item.Status}
                    </span>
                  </td>
                  <td>{formatInr(item.RewardAmount)}</td>
                  <td>
                    <span className={item.RewardPaid ? styles.paid : styles.unpaid}>
                      {item.RewardPaid ? 'Yes' : 'No'}
                    </span>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
};

export default Referral;
