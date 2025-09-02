import * as React from 'react';
import * as ReactDom from 'react-dom';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import LeadSearch from './components/LeadSearch';
import { ILeadSearchProps } from './components/ILeadSearchProps';

export interface IExternalApiDemoWebPartProps {
  // you can add your web part props here
}

export default class ExternalApiDemoWebPart extends BaseClientSideWebPart<IExternalApiDemoWebPartProps> {
  public render(): void {
    const element: React.ReactElement<ILeadSearchProps> = React.createElement(
      LeadSearch,
      {
        context: this.context
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }
}
