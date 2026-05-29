import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import ToyotaDashboard from './components/ToyotaDashboard';

export interface IToyotaDashboardWebPartProps {}

export default class ToyotaDashboardWebPart extends BaseClientSideWebPart<IToyotaDashboardWebPartProps> {

  public render(): void {
    const element: React.ReactElement = React.createElement(
      ToyotaDashboard,
      {
        context: this.context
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
}
