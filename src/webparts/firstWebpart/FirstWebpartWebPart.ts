import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneDropdown
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

import * as React from 'react';
import * as ReactDom from 'react-dom';
import FirstWebpart from './components/FirstWebpart';
import { IFirstWebpartProps } from './components/IFirstWebpartProps';

import { PropertyFieldMultiSelect } from '@pnp/spfx-property-controls/lib/PropertyFieldMultiSelect';
import SpService from './services/spService';

export interface IFirstWebpartWebPartProps {
  selectedList: string;
  selectedFields: string[];
}

export interface ISPField {
  Title: string;
  InternalName: string;
}

export interface ISPListItem {
  Id: number;
  Title: string;
  [key: string]: unknown;
}

export default class FirstWebpartWebPart extends BaseClientSideWebPart<IFirstWebpartWebPartProps> {
  private _listsOptions: { key: string; text: string }[] = [];
  private _fieldsOptions: { key: string; text: string }[] = [];
  private _listItems: ISPListItem[] = [];
  private _spService: SpService;

  public async onInit(): Promise<void> {
    this._spService = new SpService(this.context.pageContext.web.absoluteUrl, this.context.spHttpClient);
    await this._loadListsForDropdown();
  }

  public render(): void {
    const element: React.ReactElement<IFirstWebpartProps> = React.createElement(
      FirstWebpart,
      {
        listItems: this._listItems,
        selectedFields: this.properties.selectedFields || []
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  private async _loadListsForDropdown(): Promise<void> {
    const response: SPHttpClientResponse = await this.context.spHttpClient.get(
      `${this.context.pageContext.web.absoluteUrl}/_api/web/lists?$filter=Hidden eq false`,
      SPHttpClient.configurations.v1
    );
    const data: { value: { Title: string }[] } = await response.json();
    this._listsOptions = data.value.map(list => ({ key: list.Title, text: list.Title }));
  }

  private async _loadFieldsForDropdown(listTitle: string): Promise<void> {
    this._fieldsOptions = await this._spService.getFields(listTitle);
  }

  private async _getListItems(listTitle: string, selectedFields: string[]): Promise<void> {
    this._listItems = await this._spService.getListItems(listTitle, selectedFields);
  }

  protected async onPropertyPaneFieldChanged(
    propertyPath: string,
    oldValue: unknown,
    newValue: unknown
  ): Promise<void> {
    if (propertyPath === 'selectedList' && newValue !== oldValue) {
      this.properties.selectedList = newValue as string;
      await this._loadFieldsForDropdown(this.properties.selectedList);
      this.context.propertyPane.refresh();
    }

    if (propertyPath === 'selectedFields' && newValue !== oldValue) {
      this.properties.selectedFields = newValue as string[];
      if (this.properties.selectedList) {
        await this._getListItems(this.properties.selectedList, this.properties.selectedFields);
        this.render();
      }
    }

    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: "Configuration du WebPart" },
          groups: [
            {
              groupName: "Paramètres",
              groupFields: [
                PropertyPaneDropdown('selectedList', {
                  label: 'Sélectionner une liste',
                  options: this._listsOptions,
                  selectedKey: this.properties.selectedList
                }),
                PropertyFieldMultiSelect('selectedFields', {
                  key: 'multiSelect',
                  label: 'Champs à afficher',
                  options: this._fieldsOptions,
                  selectedKeys: this.properties.selectedFields
                })
              ]
            }
          ]
        }
      ]
    };
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}
