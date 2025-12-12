import {
  BasePrimaryTextCardView,
  ComponentsCardViewParameters,
  IExternalLinkCardAction,
  IQuickViewCardAction,
  ICardButton,
  ICardButtonConfiguration,
  PrimaryTextCardView,
  IPrimaryTextCardParameters,
} from "@microsoft/sp-adaptive-card-extension-base";
import * as strings from "SpxHelloAceAdaptiveCardExtensionStrings";
import {
  ISpxHelloAceAdaptiveCardExtensionProps,
  ISpxHelloAceAdaptiveCardExtensionState,
  QUICK_VIEW_REGISTRY_ID,
} from "../SpxHelloAceAdaptiveCardExtension";

import {
  GenericCardViewFooterConfiguration,
  IActionArguments,
} from "@microsoft/sp-adaptive-card-extension-base";

export class CardView extends BasePrimaryTextCardView<
  ISpxHelloAceAdaptiveCardExtensionProps,
  ISpxHelloAceAdaptiveCardExtensionState
> {
  public get cardViewParameters(): ComponentsCardViewParameters {
    const { title, description } = this.state.items[this.state.currentIndex];
    let footer: GenericCardViewFooterConfiguration = undefined;

    if (this.state.currentIndex > 0) {
      footer = {
        componentName: "cardButton",
        title: "Previous",
        action: {
          type: "Submit",
          parameters: {
            id: "previous",
            op: -1, // Decrement the current index
          },
        },
      };
    }
    if (this.state.currentIndex < this.state.items.length - 1) {
      const nextButton: GenericCardViewFooterConfiguration = {
        componentName: "cardButton",
        title: "Next",
        action: {
          type: "Submit",
          parameters: {
            id: "next",
            op: 1, // Increment the current index
          },
        },
      };

      if (footer) {
        footer = [footer as ICardButtonConfiguration, nextButton];
      } else {
        footer = nextButton;
      }
    }

    return PrimaryTextCardView({
      cardBar: {
        componentName: "cardBar",
        title: this.properties.title,
        icon: {
          url: this.properties.title,
        },
      },
      header: {
        componentName: "text",
        text: title,
      },
      body: {
        componentName: "text",
        text: description,
      },
      footer: footer,
    });
  }

  public get onCardSelection():
    | IQuickViewCardAction
    | IExternalLinkCardAction
    | undefined {
    return {
      type: "QuickView",
      parameters: {
        view: QUICK_VIEW_REGISTRY_ID,
      },
    };
  }

  public get data(): IPrimaryTextCardParameters {
    const { title, description } = this.state.items[this.state.currentIndex];

    return {
      primaryText: title,
      description: description,
    };
  }

  // public get cardButtons():
  //   | [ICardButton]
  //   | [ICardButton, ICardButton]
  //   | undefined {
  //   return [
  //     {
  //       title: strings.QuickViewButton,
  //       action: {
  //         type: "QuickView",
  //         parameters: {
  //           view: QUICK_VIEW_REGISTRY_ID,
  //         },
  //       },
  //     },
  //     {
  //       title: "Another button",
  //       action: {
  //         type: "ExternalLink",
  //         parameters: {
  //           target: "https://www.sudhirke.in",
  //         },
  //       },
  //     },
  //   ];
  // }

  public onAction(action: IActionArguments): void {
    if (action.type === "Submit") {
      const { id, op } = action.data;
      switch (id) {
        case "previous":
        case "next":
          this.setState({ currentIndex: this.state.currentIndex + op });
          break;
      }
    }
  }
}
