import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneSlider, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'RailWebPartStrings';
import Rail from './components/Rail';
import { IRailProps } from './components/IRailProps';

export interface IRailWebPartProps {
  gutter: number;
  hideBelowPx: number;
  scrollSelector: string;
}

export default class RailWebPart extends BaseClientSideWebPart<IRailWebPartProps> {
  public render(): void {
    const element: React.ReactElement<IRailProps> = React.createElement(Rail, {
      isEditMode: this.displayMode === DisplayMode.Edit,
      gutter: this.properties.gutter,
      hideBelowPx: this.properties.hideBelowPx,
      scrollSelector: this.properties.scrollSelector || '',
      editModeNote: strings.EditModeNote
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
          header: { description: strings.PropertyPaneDescription },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneSlider('gutter', { label: strings.GutterFieldLabel, min: 0, max: 80, step: 2 }),
                PropertyPaneSlider('hideBelowPx', { label: strings.HideBelowFieldLabel, min: 0, max: 1200, step: 20 }),
                PropertyPaneTextField('scrollSelector', {
                  label: strings.ScrollSelectorFieldLabel,
                  description: strings.ScrollSelectorDescription
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
