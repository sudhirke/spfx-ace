import {
  ISPFxAdaptiveCard,
  BaseAdaptiveCardQuickView,
  IActionArguments,
} from "@microsoft/sp-adaptive-card-extension-base";
import * as strings from "SpxHelloAceAdaptiveCardExtensionStrings";
import {
  ISpxHelloAceAdaptiveCardExtensionProps,
  ISpxHelloAceAdaptiveCardExtensionState,
} from "../SpxHelloAceAdaptiveCardExtension";

export interface IQuickViewData {
  subTitle: string;
  title: string;
}

export class QuickView extends BaseAdaptiveCardQuickView<
  ISpxHelloAceAdaptiveCardExtensionProps,
  ISpxHelloAceAdaptiveCardExtensionState,
  IQuickViewData
> {
  public get data(): IQuickViewData {
    return {
      subTitle: strings.SubTitle,
      title: strings.Title,
    };
  }
  public onAction(action: IActionArguments): void {}
  public get template(): ISPFxAdaptiveCard {
    return require("./template/QuickViewTemplate.json");
  }
}
