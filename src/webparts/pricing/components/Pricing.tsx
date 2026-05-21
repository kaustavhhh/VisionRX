import * as React from 'react';
import { WebPartTitle } from '@pnp/spfx-controls-react/lib/WebPartTitle';
import { IPricingProps } from './IPricingProps';
import { IPricingPlan } from '../../../models/IPricingPlan';
import styles from './Pricing.module.scss';

/**
 * Parses newline-delimited feature text into an array of strings.
 * Strips leading bullet characters (•, -, *) and whitespace.
 */
function parseFeatures(features: string): string[] {
  if (!features) return [];
  return features
    .split(/\n/)
    .map((line) => line.replace(/^[\s•\-*]+/, '').trim())
    .filter((line) => line.length > 0);
}

/** Formats a currency value in INR. */
function formatPrice(value: number): string {
  return new Intl.NumberFormat('en-IN', {
    style: 'currency',
    currency: 'INR',
    maximumFractionDigits: 2
  }).format(value || 0);
}

const Pricing: React.FC<IPricingProps> = (props) => {
  const { listTitle, title, displayMode, onTitleUpdate, onConfigure, service } = props;
  const [plans, setPlans] = React.useState<IPricingPlan[]>([]);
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
        const data = await service.getPricingItems(listTitle);
        if (!cancelled) {
          setPlans(data);
        }
      } catch (err) {
        if (!cancelled) {
          setError(err instanceof Error ? err.message : 'Failed to load pricing plans');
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
      <div className={styles.pricing}>
        <WebPartTitle
          displayMode={displayMode}
          title={title}
          updateProperty={onTitleUpdate}
        />
        <div className={styles.empty}>No list is configured for this Pricing app.</div>
        {onConfigure && (
          <button type="button" onClick={onConfigure}>Configure</button>
        )}
      </div>
    );
  }

  return (
    <div className={styles.pricing}>
      <WebPartTitle
        displayMode={displayMode}
        title={title}
        updateProperty={onTitleUpdate}
      />
      {loading && <div className={styles.loading}>Loading pricing plans...</div>}
      {error && <div className={styles.error}>{error}</div>}
      {!loading && !error && plans.length === 0 && (
        <div className={styles.empty}>No pricing plans found.</div>
      )}
      {!loading && !error && plans.length > 0 && (
        <div className={styles.cardsContainer}>
          {plans.map((plan) => (
            <div
              key={plan.ID}
              className={`${styles.card} ${plan.Recommended ? styles.recommended : ''}`}
            >
              {plan.Recommended && (
                <span className={styles.badge}>Recommended</span>
              )}
              <div className={styles.planTitle}>{plan.Title}</div>
              <div className={styles.price}>
                <div className={styles.monthlyPrice}>
                  {formatPrice(plan.MonthlyPrice)}
                  <span className={styles.period}>/mo</span>
                </div>
                <div className={styles.yearlyPrice}>
                  {formatPrice(plan.YearlyPrice)}/year
                </div>
              </div>
              <div className={styles.description}>{plan.Description}</div>
              <ul className={styles.features}>
                {parseFeatures(plan.Features).map((feature, idx) => (
                  <li key={idx}>{feature}</li>
                ))}
              </ul>
            </div>
          ))}
        </div>
      )}
    </div>
  );
};

export default Pricing;
