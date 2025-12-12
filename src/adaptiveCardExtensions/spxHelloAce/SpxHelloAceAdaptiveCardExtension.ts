import type { IPropertyPaneConfiguration } from "@microsoft/sp-property-pane";
import { BaseAdaptiveCardExtension } from "@microsoft/sp-adaptive-card-extension-base";
import { CardView } from "./cardView/CardView";
import { QuickView } from "./quickView/QuickView";
import { SpxHelloAcePropertyPane } from "./SpxHelloAcePropertyPane";
import { SubTitle } from "SpxHelloAceAdaptiveCardExtensionStrings";
import { SPHttpClient } from "@microsoft/sp-http";
import { MediumCardView } from "./cardView/MediumCardView";

//Step01-interface to hold list item
export interface IListItem {
  title: string;
  description: string;
}

export interface ISpxHelloAceAdaptiveCardExtensionProps {
  title: string;
  listId: string;
}

//Setp 02-interface to hold state include items array
export interface ISpxHelloAceAdaptiveCardExtensionState {
  currentIndex: number;
  items: IListItem[];
}

const CARD_VIEW_REGISTRY_ID: string = "SpxHelloAce_CARD_VIEW";
export const QUICK_VIEW_REGISTRY_ID: string = "SpxHelloAce_QUICK_VIEW";
export const MEDIUM_VIEW_REGISTRY_ID: string = "SpxHelloAce_MEDIUM_VIEW";

export default class SpxHelloAceAdaptiveCardExtension extends BaseAdaptiveCardExtension<
  ISpxHelloAceAdaptiveCardExtensionProps,
  ISpxHelloAceAdaptiveCardExtensionState
> {
  private _deferredPropertyPane: SpxHelloAcePropertyPane | undefined;

  public onInit(): Promise<void> {
    //Step 03-initialize the state
    this.state = { currentIndex: 0, items: [] };

    // registers the card view to be shown in a dashboard
    this.cardNavigator.register(CARD_VIEW_REGISTRY_ID, () => new CardView());
    this.cardNavigator.register(
      MEDIUM_VIEW_REGISTRY_ID,
      () => new MediumCardView()
    );

    // registers the quick view to open via QuickView action
    this.quickViewNavigator.register(
      QUICK_VIEW_REGISTRY_ID,
      () => new QuickView()
    );

    //return the data from the list
    return this._fetchData();
  }

  protected loadPropertyPaneResources(): Promise<void> {
    return import(
      /* webpackChunkName: 'SpxHelloAce-property-pane'*/
      "./SpxHelloAcePropertyPane"
    ).then((component) => {
      this._deferredPropertyPane = new component.SpxHelloAcePropertyPane();
    });
  }

  protected renderCard(): string | undefined {
    //return CARD_VIEW_REGISTRY_ID;
    return this.cardSize === "Medium"
      ? MEDIUM_VIEW_REGISTRY_ID
      : CARD_VIEW_REGISTRY_ID;
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return (
      this._deferredPropertyPane?.getPropertyPaneConfiguration() ??
      super.getPropertyPaneConfiguration()
    );
  }

  private _fetchData(): Promise<void> {
    if (this.properties.listId) {
      return this.context.spHttpClient
        .get(
          `${this.context.pageContext.web.absoluteUrl}` +
            `/_api/web/lists/GetById(id='${this.properties.listId}')/items`,
          SPHttpClient.configurations.v1
        )
        .then((response) => response.json())
        .then((jsonResponse) =>
          jsonResponse.value.map((item: { Title: any; Notes: any }) => {
            return { title: item.Title, description: item.Notes };
          })
        )
        .then((items) => this.setState({ items }));
    }

    return Promise.resolve();
  }

  protected onPropertyPaneFieldChanged(
    propertyPath: string,
    oldValue: any,
    newValue: any
  ): void {
    if (propertyPath === "listId" && newValue !== oldValue) {
      if (newValue) {
        void this._fetchData();
      } else {
        this.setState({ items: [] });
      }
    }
  }
}
