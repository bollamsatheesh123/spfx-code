import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'HrmsavailabeWebPartStrings';
import Hrmsavailabe from './components/Hrmsavailabe';
import { IHrmsavailabeProps } from './components/IHrmsavailabeProps';

import { sp } from '@pnp/sp/presets/all';

export interface IHrmsavailabeWebPartProps {
  description: string;
}

export default class HrmsavailabeWebPart extends BaseClientSideWebPart<IHrmsavailabeWebPartProps> {

  public onInit(): Promise<void> {
    return super.onInit().then(() => {
      // ✅ Set up PnP with SPFx context
      sp.setup({
        spfxContext: this.context
      });
    });
  }

  public render(): void {
    const element: React.ReactElement<IHrmsavailabeProps> = React.createElement(
      Hrmsavailabe,
      {
        context: this.context  // ✅ Passed to the component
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
