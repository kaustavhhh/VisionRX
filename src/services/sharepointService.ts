import { SPFI } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import { IFAQ } from '../models/IFAQ';
import { IPricingPlan } from '../models/IPricingPlan';
import { IReferral } from '../models/IReferral';

/**
 * Encapsulates all SharePoint list data operations using PnP/SP.
 * Instantiate with an SPFI instance configured with SPFx context.
 */
export class SharePointService {
  private _sp: SPFI;

  constructor(sp: SPFI) {
    this._sp = sp;
  }

  private _isGuid(value: string): boolean {
    return /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test((value || '').trim());
  }

  private _getListByIdentifier(identifier: string): ReturnType<typeof this._sp.web.lists.getById> {
    if (this._isGuid(identifier)) {
      return this._sp.web.lists.getById(identifier);
    }
    return this._sp.web.lists.getByTitle(identifier) as any;
  }

  private _isMissingFieldError(error: unknown): boolean {
    const message = error instanceof Error ? error.message : String(error);
    return message.indexOf('does not exist') > -1;
  }

  private _isListNotFoundError(error: unknown): boolean {
    const message = error instanceof Error ? error.message : String(error);
    return message.indexOf('List') > -1 && message.indexOf('does not exist') > -1;
  }

  private _normalizeTitle(value: string): string {
    return (value || '').trim().replace(/\s+/g, ' ').toLowerCase();
  }

  private async _resolveExactListTitle(listTitle: string): Promise<string | undefined> {
    const target = this._normalizeTitle(listTitle);
    if (!target) {
      return undefined;
    }

    const lists = await this._sp.web.lists
      .select('Title')
      .top(5000)();

    const exact = lists.filter((list: any) => this._normalizeTitle(list.Title) === target)[0];
    return exact ? exact.Title : undefined;
  }

  private _getListTitleCandidates(listTitle: string): string[] {
    const normalizedSpaces = (listTitle || '').trim().replace(/\s+/g, ' ');
    const withDoubleSpaces = normalizedSpaces.replace(/ /g, '  ');
    const noSpaces = normalizedSpaces.replace(/ /g, '');
    const reversed = normalizedSpaces.split(' ').reverse().join(' ');
    const candidates = [
      listTitle,
      normalizedSpaces,
      withDoubleSpaces,
      noSpaces,
      reversed,
      'Plans Pricing',
      'Plans  Pricing',
      'Pricing Plans',
      'PlansPricing',
      'PricingPlans'
    ];

    // Remove duplicates
    return candidates.filter((value, index, self) => self.indexOf(value) === index);
  }

  /**
   * Fetches active FAQ items from the specified list, sorted by Letter then Title.
   * @param listTitle - Title of the FAQ SharePoint list
   * @returns Array of IFAQ items
   */
  public async getFaqItems(listTitle: string): Promise<IFAQ[]> {
    let items: any[];
    const list = this._getListByIdentifier(listTitle);

    try {
      items = await list.items
        .select('ID', 'Title', 'Body', 'Letter', 'Active')
        .filter('Active eq 1')
        .orderBy('Letter', true)
        .orderBy('Title', true)
        .top(500)();
    } catch (error) {
      if (!this._isMissingFieldError(error)) {
        throw error;
      }

      items = await list.items
        .select('ID', 'Title', 'Body', 'Letter')
        .orderBy('Letter', true)
        .orderBy('Title', true)
        .top(500)();
    }

    return items.map((item: any) => ({
      ID: item.ID,
      Title: item.Title,
      Body: item.Body,
      Letter: item.Letter || ''
    }));
  }

  /**
   * Fetches active pricing plan items from the specified list, sorted by SortOrder ascending.
   * @param listTitle - Title of the Pricing SharePoint list
   * @returns Array of IPricingPlan items
   */
  public async getPricingItems(listTitle: string): Promise<IPricingPlan[]> {
    let items: any[] = [];

    if (this._isGuid(listTitle)) {
      const list = this._getListByIdentifier(listTitle);
      try {
        items = await list.items
          .select('ID', 'Title', 'MonthlyPrice', 'YearlyPrice', 'Description', 'Features', 'Recommended', 'Active', 'SortOrder')
          .top(100)();
      } catch (error) {
        if (!this._isMissingFieldError(error)) {
          throw error;
        }
        items = await list.items
          .select('ID', 'Title', 'MonthlyPrice', 'YearlyPrice', 'Description', 'Features', 'Recommended')
          .top(100)();
      }
    } else {
      let lastError: unknown;
      const listTitles = this._getListTitleCandidates(listTitle);
      try {
        const resolvedTitle = await this._resolveExactListTitle(listTitle);
        if (resolvedTitle) {
          listTitles.unshift(resolvedTitle);
        }
      } catch {
        // Enumeration failed; proceed with candidates
      }

      for (const currentListTitle of listTitles) {
        try {
          items = await this._sp.web.lists.getByTitle(currentListTitle).items
            .select('ID', 'Title', 'MonthlyPrice', 'YearlyPrice', 'Description', 'Features', 'Recommended', 'Active', 'SortOrder')
            .top(100)();
          lastError = undefined;
          break;
        } catch (error) {
          if (this._isListNotFoundError(error)) {
            lastError = error;
            continue;
          }
          if (!this._isMissingFieldError(error)) {
            throw error;
          }
          try {
            items = await this._sp.web.lists.getByTitle(currentListTitle).items
              .select('ID', 'Title', 'MonthlyPrice', 'YearlyPrice', 'Description', 'Features', 'Recommended')
              .top(100)();
            lastError = undefined;
            break;
          } catch (innerError) {
            if (this._isListNotFoundError(innerError)) {
              lastError = innerError;
              continue;
            }
            throw innerError;
          }
        }
      }

      if (lastError) {
        throw lastError;
      }
    }

    const mappedItems = items.map((item: any) => ({
      ID: item.ID,
      Title: item.Title,
      MonthlyPrice: item.MonthlyPrice || 0,
      YearlyPrice: item.YearlyPrice || 0,
      Description: item.Description || '',
      Features: item.Features || '',
      Recommended: !!item.Recommended,
      Active: item.Active !== undefined ? !!item.Active : true,
      SortOrder: item.SortOrder !== undefined ? item.SortOrder : 0
    }));

    return mappedItems
      .filter((item: IPricingPlan) => item.Active)
      .sort((a: IPricingPlan, b: IPricingPlan) => {
        if (a.SortOrder !== b.SortOrder) {
          return a.SortOrder - b.SortOrder;
        }

        const titleA = (a.Title || '').toLowerCase();
        const titleB = (b.Title || '').toLowerCase();
        if (titleA < titleB) {
          return -1;
        }

        if (titleA > titleB) {
          return 1;
        }

        return 0;
      });
  }

  public async getReferralItems(listTitle: string): Promise<IReferral[]> {
    const items = await this._getListByIdentifier(listTitle).items
      .select('ID', 'Title', 'ReferredEmail', 'ReferralDate', 'Status', 'RewardAmount', 'RewardPaid')
      .orderBy('ReferralDate', false)
      .top(500)();

    return items.map((item: any) => ({
      ID: item.ID,
      Title: item.Title,
      ReferredEmail: item.ReferredEmail,
      ReferralDate: item.ReferralDate,
      Status: item.Status,
      RewardAmount: item.RewardAmount,
      RewardPaid: item.RewardPaid
    }));
  }
}
