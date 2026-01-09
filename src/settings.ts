"use strict";

import { formattingSettings } from "powerbi-visuals-utils-formattingmodel";

import FormattingSettingsCard = formattingSettings.SimpleCard;
import FormattingSettingsSlice = formattingSettings.Slice;
import FormattingSettingsModel = formattingSettings.Model;

/**
 * Starfield Design Settings
 */
class StarfieldSettings extends FormattingSettingsCard {
    showStarBackground = new formattingSettings.ToggleSwitch({
        name: "showStarBackground",
        displayName: "Show Star Background",
        value: true
    });

    gridColor = new formattingSettings.ColorPicker({
        name: "gridColor",
        displayName: "Grid Color",
        value: { value: "#2c3e50" }
    });

    name: string = "starfieldSettings";
    displayName: string = "Starfield Design";
    slices: Array<FormattingSettingsSlice> = [this.showStarBackground, this.gridColor];
}

/**
* visual settings model class
*
*/
export class VisualFormattingSettingsModel extends FormattingSettingsModel {
    // Create formatting settings model formatting cards
    starfieldSettings = new StarfieldSettings();

    cards = [this.starfieldSettings];
}
