import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration
} from '@microsoft/sp-property-pane';
import {
  BaseClientSideWebPart
} from '@microsoft/sp-webpart-base';

import { spfi, SPFx } from '@pnp/sp';
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

export interface INphFooterWebPartProps { }

export default class NphFooterWebPart extends BaseClientSideWebPart<INphFooterWebPartProps> {

private _sp: ReturnType<typeof spfi>;

protected async onInit(): Promise<void> {
  await super.onInit();
  this._sp = spfi().using(SPFx(this.context));
}

public render(): void {
  console.log("NPHFooter: render() fired");
  this._renderFooterAsync().catch(err => {
    console.error("Footer render failed:", err);
  });
}

  
  private async _renderFooterAsync(): Promise<void> {
  try {
    console.log("NPHFooter: starting render");

    // ===== 1. Get Footer Left Column Content from "Content" list =====
    const contentItem = await this._sp.web.lists.getByTitle("Content").items
      .filter(`Title eq 'Footer Left Column'`)
      .select("Content")
      .top(1)();

    console.log("NPHFooter: Content query result", contentItem);

    const footerLeftContent: string = contentItem.length > 0 ? contentItem[0].Content : "";

    // ===== 2. Get Navigation links =====
    const navItems = await this._sp.web.lists.getByTitle("Navigation").items
      .filter(`Title ne 'Home'`)
      .orderBy("SortOrder", true)
      .select("Title", "PageLink", "Target")();

    console.log("NPHFooter: Navigation query result", navItems);

    const navLinksHtml: string = navItems.map(item =>
      `<a href="${item.PageLink}" target="${item.Target}" class="footer-link" data-interception="off">${item.Title}</a><br>`
    ).join("");

    // ===== 3. Get Useful Links =====
    const usefulItems = await this._sp.web.lists.getByTitle("UsefulLinks").items
      .filter(`Title ne 'Home'`)
      .orderBy("SortOrder", true)
      .select("Title", "PageLink", "Target")();

    console.log("NPHFooter: UsefulLinks query result", usefulItems);

    const usefulLinksHtml: string = usefulItems.map(item =>
      `<a href="${item.PageLink}" target="${item.Target}" class="footer-link" data-interception="off">${item.Title}</a><br>`
    ).join("");

    // ===== Build the HTML =====
    this.domElement.innerHTML = `
      <div class="container-fluid bg-teal text-white py-5">
        <div class="row">
          <div class="col-12">
            <div class="container">
              <div class="row">
                <div class="col-6 text-white" style="font-size: 14px; padding-right:25px">
                  <img src="https://collaboration.merck.com/sites/GRLNewProductsHub/SiteAssets/images/msd-logo-green.jpg"><br>
                  ${footerLeftContent}
                  <br>
                </div>
                <div class="col-3">
                  <strong>Product Hub</strong><br><br>
                  ${navLinksHtml}
                </div>
                <div class="col-3">
                  <strong>Useful Links</strong><br><br>
                  ${usefulLinksHtml}
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>`;
  } catch (err: unknown) {
    console.error("NPHFooter: caught error", err);
    const message = err instanceof Error ? err.message : JSON.stringify(err);
    this.domElement.innerHTML = `<div style="color:red;">Error loading footer data: ${message}</div>`;
  }
}


  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: []
    };
  }
}
