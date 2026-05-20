"use strict";

import { formattingSettings } from "powerbi-visuals-utils-formattingmodel";
import FormattingSettingsCard = formattingSettings.SimpleCard;
import FormattingSettingsSlice = formattingSettings.Slice;
import FormattingSettingsModel = formattingSettings.Model;

// GENERAL CARD (padding) -> correspond à objects.general.properties.padding
class GeneralCardSettings extends FormattingSettingsCard {
  padding = new formattingSettings.NumUpDown({
    name: "padding",
    displayName: "Padding",
    value: 6
  });

  name: string = "general";
  displayName: string = "Général";

  slices: Array<FormattingSettingsSlice> = [this.padding];
}

export class VisualFormattingSettingsModel extends FormattingSettingsModel {
  generalCard = new GeneralCardSettings();
  cards = [this.generalCard];
}