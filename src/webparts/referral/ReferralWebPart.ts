import * as React from 'react';
import * as ReactDom from 'react-dom';
import { DisplayMode, Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { spfi, SPFx } from '@pnp/sp';
import { SPFI } from '@pnp/sp';
import { PropertyFieldListPicker, PropertyFieldListPickerOrderBy } from '@pnp/spfx-property-controls/lib/PropertyFieldListPicker';

import * as strings from 'ReferralWebPartStrings';
import Referral from './components/Referral';
import { IReferralProps } from './components/IReferralProps';
import { SharePointService } from '../../services/sharepointService';

export interface IReferralWebPartProps {
  listTitle: string;
  title: string;
}

export default class ReferralWebPart extends BaseClientSideWebPart<IReferralWebPartProps> {
  private _sp: SPFI;
  private _service: SharePointService;
  private _initError: string | undefined;

  protected async onInit(): Promise<void> {
    try {
      await super.onInit();
      this._sp = spfi().using(SPFx(this.context));
      this._service = new SharePointService(this._sp);
      this._initError = undefined;
    } catch (error) {
      this._initError = error instanceof Error ? error.message : 'Initialization failed.';
    }
  }

  public render(): void {
    if (this._initError) {
      this.domElement.innerHTML = `<div style="padding:12px;color:#a4262c;">Failed to load Referrals app: ${this._initError}</div>`;
      return;
    }

    const element: React.ReactElement<IReferralProps> = React.createElement(
      Referral,
      {
        listTitle: this.properties.listTitle,
        title: this.properties.title,
        displayMode: this.displayMode,
        onTitleUpdate: (value: string) => { this.properties.title = value; },
        onConfigure: this.displayMode === DisplayMode.Edit ? () => { this.context.propertyPane.open(); } : undefined,
        service: this._service
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyFieldListPicker('listTitle', {
                  label: strings.ListFieldLabel,
                  selectedList: this.properties.listTitle,
                  includeHidden: false,
                  orderBy: PropertyFieldListPickerOrderBy.Title,
                  disabled: false,
                  onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                  properties: this.properties,
                  context: this.context as any,
                  deferredValidationTime: 0,
                  key: 'referralListPickerFieldId'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
