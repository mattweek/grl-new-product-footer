import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
export interface INphFooterWebPartProps {
}
export default class NphFooterWebPart extends BaseClientSideWebPart<INphFooterWebPartProps> {
    private _sp;
    protected onInit(): Promise<void>;
    render(): void;
    private _renderFooterAsync;
    protected get dataVersion(): Version;
    protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration;
}
//# sourceMappingURL=NphFooterWebPart.d.ts.map