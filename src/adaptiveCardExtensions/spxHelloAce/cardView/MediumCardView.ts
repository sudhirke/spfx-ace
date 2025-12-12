import {
  BaseComponentsCardView,
  ComponentsCardViewParameters,
  BasicCardView,
} from "@microsoft/sp-adaptive-card-extension-base";
import {
  ISpxHelloAceAdaptiveCardExtensionProps,
  ISpxHelloAceAdaptiveCardExtensionState,
  QUICK_VIEW_REGISTRY_ID,
} from "../SpxHelloAceAdaptiveCardExtension";

export class MediumCardView extends BaseComponentsCardView<
  ISpxHelloAceAdaptiveCardExtensionProps,
  ISpxHelloAceAdaptiveCardExtensionState,
  ComponentsCardViewParameters
> {
  public get cardViewParameters(): ComponentsCardViewParameters {
    return BasicCardView({
      cardBar: {
        componentName: "cardBar",
        title: this.properties.title,
        icon: {
          url: "https://spfx-ace-sample.s3.amazonaws.com/images/spfx-ace-icon.png",
        },
      },
      header: {
        componentName: "text",
        text: `3 Steps`, // Display the total number of steps
      },
      footer: {
        componentName: "cardButton",
        title: "View All",
        action: {
          type: "QuickView",
          parameters: {
            view: QUICK_VIEW_REGISTRY_ID,
          },
        },
      },
    });
  }
}
