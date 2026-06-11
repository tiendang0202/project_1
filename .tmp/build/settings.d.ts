import { formattingSettings } from "powerbi-visuals-utils-formattingmodel";
import FormattingSettingsCard = formattingSettings.SimpleCard;
import FormattingSettingsSlice = formattingSettings.Slice;
import FormattingSettingsModel = formattingSettings.Model;
declare class GridCardSettings extends FormattingSettingsCard {
    verticalGridLines: formattingSettings.ToggleSwitch;
    horizontalGridLines: formattingSettings.ToggleSwitch;
    gridLineColor: formattingSettings.ColorPicker;
    gridLineWeight: formattingSettings.NumUpDown;
    name: string;
    displayName: string;
    slices: Array<FormattingSettingsSlice>;
}
declare class RowHeadersCardSettings extends FormattingSettingsCard {
    fontColor: formattingSettings.ColorPicker;
    backgroundColor: formattingSettings.ColorPicker;
    fontSize: formattingSettings.NumUpDown;
    fontFamily: formattingSettings.FontPicker;
    stepped: formattingSettings.ToggleSwitch;
    steppedIndent: formattingSettings.NumUpDown;
    name: string;
    displayName: string;
    slices: Array<FormattingSettingsSlice>;
}
declare class ColumnHeadersCardSettings extends FormattingSettingsCard {
    fontColor: formattingSettings.ColorPicker;
    backgroundColor: formattingSettings.ColorPicker;
    fontSize: formattingSettings.NumUpDown;
    fontFamily: formattingSettings.FontPicker;
    name: string;
    displayName: string;
    slices: Array<FormattingSettingsSlice>;
}
declare class ValuesCardSettings extends FormattingSettingsCard {
    fontColor: formattingSettings.ColorPicker;
    fontSize: formattingSettings.NumUpDown;
    name: string;
    displayName: string;
    slices: Array<FormattingSettingsSlice>;
}
declare class SubtotalsCardSettings extends FormattingSettingsCard {
    rowSubtotals: formattingSettings.ToggleSwitch;
    perRowLevel: formattingSettings.ToggleSwitch;
    columnSubtotals: formattingSettings.ToggleSwitch;
    perColumnLevel: formattingSettings.ToggleSwitch;
    levelSubtotalEnabled: formattingSettings.ToggleSwitch;
    rowSubtotalsType: formattingSettings.ItemDropdown;
    name: string;
    displayName: string;
    slices: Array<FormattingSettingsSlice>;
}
declare class HeatmapCardSettings extends FormattingSettingsCard {
    enabled: formattingSettings.ToggleSwitch;
    minColor: formattingSettings.ColorPicker;
    maxColor: formattingSettings.ColorPicker;
    name: string;
    displayName: string;
    slices: Array<FormattingSettingsSlice>;
}
declare class RelationshipGuardCardSettings extends FormattingSettingsCard {
    forceRender: formattingSettings.ToggleSwitch;
    sensitivity: formattingSettings.NumUpDown;
    name: string;
    displayName: string;
    slices: Array<FormattingSettingsSlice>;
}
export declare class VisualFormattingSettingsModel extends FormattingSettingsModel {
    gridCard: GridCardSettings;
    rowHeadersCard: RowHeadersCardSettings;
    columnHeadersCard: ColumnHeadersCardSettings;
    valuesCard: ValuesCardSettings;
    subtotalsCard: SubtotalsCardSettings;
    heatmapCard: HeatmapCardSettings;
    relationshipGuardCard: RelationshipGuardCardSettings;
    cards: (GridCardSettings | RowHeadersCardSettings | ColumnHeadersCardSettings | ValuesCardSettings | SubtotalsCardSettings | HeatmapCardSettings | RelationshipGuardCardSettings)[];
}
export {};
