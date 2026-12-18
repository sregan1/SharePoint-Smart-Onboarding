import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneDropdown,
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import type { IReadonlyTheme } from '@microsoft/sp-component-base';
import * as React from 'react';
import * as ReactDom from 'react-dom';

import { App, AppTab } from './components/App';
import { OnboardingService } from './services/OnboardingService';
import { DEFAULT_BRAND, IBrandColors } from './utils/theme';
import { parseLaunch } from './utils/launch';
import * as strings from 'SmartOnboardingWebPartStrings';

export interface ISmartOnboardingWebPartProps {
  defaultTab: 'auto' | AppTab;
}

export default class SmartOnboardingWebPart extends BaseClientSideWebPart<ISmartOnboardingWebPartProps> {
  private _service: OnboardingService | undefined;
  private _isInverted = false;
  private _brand: IBrandColors = DEFAULT_BRAND;
  /** Set as onInit's last step.  SPFx raises onThemeChanged (and may render) before onInit. */
  private _partReady = false;

  protected onInit(): Promise<void> {
    return super.onInit().then(() => {
      this._service = new OnboardingService(this.context);
      this._partReady = true;
    });
  }

  // SPFx calls this BEFORE onInit with the first theme, and again when the site theme changes.
  // Store the theme but only repaint once initialized: before onInit, this.properties and
  // this.context are not populated and rendering would throw inside host code, which surfaces
  // only as "[object Object]".  SPFx renders after onInit resolves anyway.
  protected onThemeChanged(theme: IReadonlyTheme | undefined): void {
    const p = theme?.palette;
    this._isInverted = !!theme?.isInverted;
    if (p?.themePrimary) {
      this._brand = {
        primary: p.themePrimary,
        darkAlt: p.themeDarkAlt ?? p.themePrimary,
        dark: p.themeDark ?? p.themePrimary,
        darker: p.themeDarker ?? p.themeDark ?? p.themePrimary,
        light: p.themeLight ?? DEFAULT_BRAND.light,
        lighter: p.themeLighter ?? DEFAULT_BRAND.lighter,
      };
    }
    if (!this._partReady) return;
    this.render();
  }

  public render(): void {
    // First statement, before any getter: not initialized yet — SPFx renders again later.
    if (!this._partReady || !this._service) return;
    const element = React.createElement(App, {
      service: this._service,
      defaultTab: this.properties.defaultTab ?? 'auto',
      brand: this._brand,
      isInverted: this._isInverted,
      launch: parseLaunch(typeof window === 'undefined' ? '' : window.location.search),
    });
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
          header: { description: strings.PropertyPane_HeaderDescription },
          groups: [
            {
              groupName: strings.PropertyPane_GroupName,
              groupFields: [
                PropertyPaneDropdown('defaultTab', {
                  label: strings.PropertyPane_DefaultTabLabel,
                  options: [
                    { key: 'auto', text: strings.PropertyPane_Tab_Auto },
                    { key: 'tasks', text: strings.PropertyPane_Tab_MyTasks },
                    { key: 'newHire', text: strings.PropertyPane_Tab_NewHire },
                    { key: 'hires', text: strings.PropertyPane_Tab_Hires },
                    { key: 'admin', text: strings.PropertyPane_Tab_Admin },
                  ],
                  selectedKey: this.properties.defaultTab ?? 'auto',
                }),
              ],
            },
          ],
        },
      ],
    };
  }
}
