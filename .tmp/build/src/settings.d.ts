import { formattingSettings } from "powerbi-visuals-utils-formattingmodel";
import FormattingSettingsModel = formattingSettings.Model;
declare class LayoutCardSettings {
    matrixLayout: formattingSettings.ItemDropdown;
    repeatRowHeaders: formattingSettings.ToggleSwitch;
    matrixLayoutGroup: formattingSettings.Group;
    name: string;
    displayName: string;
    groups: formattingSettings.Group[];
}
declare class GridCardSettings {
    horizontalGridLines: formattingSettings.ToggleSwitch;
    horizontalGridLinesColor: formattingSettings.ColorPicker;
    horizontalGridLinesWidth: formattingSettings.NumUpDown;
    verticalGridLines: formattingSettings.ToggleSwitch;
    verticalGridLinesColor: formattingSettings.ColorPicker;
    verticalGridLinesWidth: formattingSettings.NumUpDown;
    borderSection: formattingSettings.ItemDropdown;
    borderTop: formattingSettings.ToggleSwitch;
    borderBottom: formattingSettings.ToggleSwitch;
    borderLeft: formattingSettings.ToggleSwitch;
    borderRight: formattingSettings.ToggleSwitch;
    borderColor: formattingSettings.ColorPicker;
    borderWidth: formattingSettings.NumUpDown;
    rowPadding: formattingSettings.NumUpDown;
    horizontalGroup: formattingSettings.Group;
    verticalGroup: formattingSettings.Group;
    borderGroup: formattingSettings.Group;
    gridOptionsGroup: formattingSettings.Group;
    name: string;
    displayName: string;
    groups: formattingSettings.Group[];
}
declare class ValuesCardSettings {
    fontControl: formattingSettings.FontControl;
    fontColor: formattingSettings.ColorPicker;
    backgroundColor: formattingSettings.ColorPicker;
    alternateFontColor: formattingSettings.ColorPicker;
    alternateBackgroundColor: formattingSettings.ColorPicker;
    textWrap: formattingSettings.ToggleSwitch;
    switchValuesToRows: formattingSettings.ToggleSwitch;
    textGroup: formattingSettings.Group;
    valuesOptionsGroup: formattingSettings.Group;
    name: string;
    displayName: string;
    groups: formattingSettings.Group[];
}
declare class ColumnHeadersCardSettings {
    fontControl: formattingSettings.FontControl;
    fontColor: formattingSettings.ColorPicker;
    backgroundColor: formattingSettings.ColorPicker;
    headerAlignment: formattingSettings.ItemDropdown;
    titleAlignment: formattingSettings.ItemDropdown;
    textWrap: formattingSettings.ToggleSwitch;
    textGroup: formattingSettings.Group;
    name: string;
    displayName: string;
    groups: formattingSettings.Group[];
}
declare class RowHeadersCardSettings {
    fontControl: formattingSettings.FontControl;
    fontColor: formattingSettings.ColorPicker;
    backgroundColor: formattingSettings.ColorPicker;
    bandedRowColor: formattingSettings.ToggleSwitch;
    alignment: formattingSettings.ItemDropdown;
    textWrap: formattingSettings.ToggleSwitch;
    iconsEnabled: formattingSettings.ToggleSwitch;
    iconColor: formattingSettings.ColorPicker;
    iconSize: formattingSettings.NumUpDown;
    stepped: formattingSettings.ToggleSwitch;
    steppedIndent: formattingSettings.NumUpDown;
    textGroup: formattingSettings.Group;
    iconsGroup: formattingSettings.Group;
    name: string;
    displayName: string;
    groups: formattingSettings.Group[];
}
declare class AdvancedFormattingCardSettings {
    styleTemplate: formattingSettings.ItemDropdown;
    jsonConfig: formattingSettings.TextInput;
    name: string;
    displayName: string;
    groups: formattingSettings.Group[];
}
export declare class VisualFormattingSettingsModel extends FormattingSettingsModel {
    layoutCard: LayoutCardSettings;
    gridCard: GridCardSettings;
    rowHeadersCard: RowHeadersCardSettings;
    columnHeadersCard: ColumnHeadersCardSettings;
    valuesCard: ValuesCardSettings;
    advancedFormatting: AdvancedFormattingCardSettings;
    cards: (LayoutCardSettings | GridCardSettings | ValuesCardSettings | AdvancedFormattingCardSettings)[];
}
export {};
