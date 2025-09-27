import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'HrmsavailableWebPartStrings';
import Hrmsavailable from './components/Hrmsavailable';
import { IHrmsavailableProps } from './components/IHrmsavailableProps';

export interface IHrmsavailableWebPartProps {
  description: string;
}

export default class HrmsavailableWebPart extends BaseClientSideWebPart<IHrmsavailableWebPartProps> {

  public render(): void {
    const element: React.ReactElement<IHrmsavailableProps> = React.createElement(
      Hrmsavailable,
      {
        context: this.context,
        description: this.properties.description  // This is now optional in the interface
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
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
