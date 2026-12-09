import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import App from './components/App';
import { initSP } from '../../services/pnp';

export interface IRequestTrackerWebPartProps {
  listTitle: string;
  triageGroup: string;
}

export default class RequestTrackerWebPart extends BaseClientSideWebPart<IRequestTrackerWebPartProps> {
  private _root: Root | undefined;

  protected async onInit(): Promise<void> {
    await super.onInit();
    initSP(this.context);
  }

  public render(): void {
    if (!this._root) {
      this._root = createRoot(this.domElement);
    }
    this._root.render(
      React.createElement(App, {
        listTitle: this.properties.listTitle || 'Requests',
        triageGroup: this.properties.triageGroup || 'Request Triage'
      })
    );
  }

  protected onDispose(): void {
    this._root?.unmount();
    this._root = undefined;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: 'Request Tracker settings' },
        groups: [{
          groupName: 'Data',
          groupFields: [
            PropertyPaneTextField('listTitle', { label: 'List title' }),
            PropertyPaneTextField('triageGroup', { label: 'Triage SharePoint group' })
          ]
        }]
      }]
    };
  }
}