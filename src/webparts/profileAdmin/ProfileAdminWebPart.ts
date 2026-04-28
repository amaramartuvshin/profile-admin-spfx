import * as React from 'react';
import * as ReactDom from 'react-dom';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { sp } from '@pnp/sp/presets/all';

import ProfileAdmin from './components/ProfileAdmin';
import { IProfileAdminProps } from './components/IProfileAdminProps';

export default class ProfileAdminWebPart extends BaseClientSideWebPart<IProfileAdminProps> {
  protected onInit(): Promise<void> {
    sp.setup({
      spfxContext: this.context
    });

    return Promise.resolve();
  }

  public render(): void {
    const element: React.ReactElement<IProfileAdminProps> = React.createElement(ProfileAdmin, {
      context: this.context,
      userName: this.context.pageContext.user.displayName,
      userEmail: this.context.pageContext.user.email || ''
    });

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }
}
