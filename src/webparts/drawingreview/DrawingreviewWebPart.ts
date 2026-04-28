import * as React from 'react';
import * as ReactDom from 'react-dom';
import {
  BaseClientSideWebPart
} from '@microsoft/sp-webpart-base';

import Drawingreview from './components/Drawingreview';
import { IDrawingreviewProps } from './components/IDrawingreviewProps';

import { sp } from "@pnp/sp/presets/all";

export default class DrawingreviewWebPart extends BaseClientSideWebPart<IDrawingreviewProps> {

  // 🔥 PnP Setup
  protected onInit(): Promise<void> {
    sp.setup({
      spfxContext: this.context
    });

    return Promise.resolve();
  }

  public render(): void {
    const element: React.ReactElement<IDrawingreviewProps> = React.createElement(
      Drawingreview,
      {
        context: this.context,
        userName: this.context.pageContext.user.displayName
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

}