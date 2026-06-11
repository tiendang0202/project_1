"use strict";

import { formattingSettings } from "powerbi-visuals-utils-formattingmodel";

import FormattingSettingsCard = formattingSettings.SimpleCard;
import FormattingSettingsSlice = formattingSettings.Slice;
import FormattingSettingsModel = formattingSettings.Model;

// 1. CARD LAYOUT
class LayoutCardSettings {
    matrixLayout = new formattingSettings.ItemDropdown({
        name: "matrixLayout",
        displayName: "Layout",
        value: { value: "Compact", displayName: "Compact" },
        items: [{ value: "Compact", displayName: "Compact" }, { value: "Outline", displayName: "Outline" }]
    });
    repeatRowHeaders = new formattingSettings.ToggleSwitch({ name: "repeatRowHeaders", displayName: "Repeat row headers", value: false });
    matrixLayoutGroup = new formattingSettings.Group({ name: "matrixLayoutGroup", displayName: "Matrix layout", slices: [this.matrixLayout, this.repeatRowHeaders] });
    name: string = "layout";
    displayName: string = "Layout";
    groups = [this.matrixLayoutGroup];
}

// 2. CARD GRID
class GridCardSettings {
    horizontalGridLines = new formattingSettings.ToggleSwitch({ name: "horizontalGridLines", displayName: "Horizontal gridlines", value: true });
    horizontalGridLinesColor = new formattingSettings.ColorPicker({ name: "horizontalGridLinesColor", displayName: "Color", value: { value: "#e2e8f0" } });
    horizontalGridLinesWidth = new formattingSettings.NumUpDown({ name: "horizontalGridLinesWidth", displayName: "Width", value: 1 });
    verticalGridLines = new formattingSettings.ToggleSwitch({ name: "verticalGridLines", displayName: "Vertical gridlines", value: true });
    verticalGridLinesColor = new formattingSettings.ColorPicker({ name: "verticalGridLinesColor", displayName: "Color", value: { value: "#e2e8f0" } });
    verticalGridLinesWidth = new formattingSettings.NumUpDown({ name: "verticalGridLinesWidth", displayName: "Width", value: 1 });
    borderSection = new formattingSettings.ItemDropdown({ name: "borderSection", displayName: "Section", value: { value: "All", displayName: "All" }, items: [{ value: "All", displayName: "All" }] });
    borderTop = new formattingSettings.ToggleSwitch({ name: "borderTop", displayName: "Top", value: false });
    borderBottom = new formattingSettings.ToggleSwitch({ name: "borderBottom", displayName: "Bottom", value: false });
    borderLeft = new formattingSettings.ToggleSwitch({ name: "borderLeft", displayName: "Left", value: false });
    borderRight = new formattingSettings.ToggleSwitch({ name: "borderRight", displayName: "Right", value: false });
    borderColor = new formattingSettings.ColorPicker({ name: "borderColor", displayName: "Color", value: { value: "#1e293b" } });
    borderWidth = new formattingSettings.NumUpDown({ name: "borderWidth", displayName: "Width", value: 1 });
    rowPadding = new formattingSettings.NumUpDown({ name: "rowPadding", displayName: "Row padding", value: 4 });

    horizontalGroup = new formattingSettings.Group({ name: "horizontalGroup", displayName: "Horizontal gridlines", slices: [this.horizontalGridLines, this.horizontalGridLinesColor, this.horizontalGridLinesWidth] });
    verticalGroup = new formattingSettings.Group({ name: "verticalGroup", displayName: "Vertical gridlines", slices: [this.verticalGridLines, this.verticalGridLinesColor, this.verticalGridLinesWidth] });
    borderGroup = new formattingSettings.Group({ name: "borderGroup", displayName: "Border", slices: [this.borderSection, this.borderTop, this.borderBottom, this.borderLeft, this.borderRight, this.borderColor, this.borderWidth] });
    gridOptionsGroup = new formattingSettings.Group({ name: "gridOptionsGroup", displayName: "Options", slices: [this.rowPadding] });
    name: string = "grid";
    displayName: string = "Grid";
    groups = [this.horizontalGroup, this.verticalGroup, this.borderGroup, this.gridOptionsGroup];
}

// 3. CARD VALUES
class ValuesCardSettings {
    fontControl = new formattingSettings.FontControl({
        name: "fontControl",
        displayName: "Font",
        fontFamily: new formattingSettings.FontPicker({ name: "fontFamily", displayName: "Font family", value: "Segoe UI" }),
        fontSize: new formattingSettings.NumUpDown({ name: "fontSize", displayName: "Font size", value: 10 }),
        bold: new formattingSettings.ToggleSwitch({ name: "bold", displayName: "Bold", value: false }),
        italic: new formattingSettings.ToggleSwitch({ name: "italic", displayName: "Italic", value: false }),
        underline: new formattingSettings.ToggleSwitch({ name: "underline", displayName: "Underline", value: false })
    });
    fontColor = new formattingSettings.ColorPicker({ name: "fontColor", displayName: "Text color", value: { value: "#5c6b73" } });
    backgroundColor = new formattingSettings.ColorPicker({ name: "backgroundColor", displayName: "Background color", value: { value: "#ffffff" } });
    alternateFontColor = new formattingSettings.ColorPicker({ name: "alternateFontColor", displayName: "Alternate text color", value: { value: "#5c6b73" } });
    alternateBackgroundColor = new formattingSettings.ColorPicker({ name: "alternateBackgroundColor", displayName: "Alternate background color", value: { value: "#ffffff" } });
    textWrap = new formattingSettings.ToggleSwitch({ name: "textWrap", displayName: "Text wrap", value: true });
    switchValuesToRows = new formattingSettings.ToggleSwitch({ name: "switchValuesToRows", displayName: "Switch values to rows", value: false });

    textGroup = new formattingSettings.Group({ name: "textGroup", displayName: "Values", slices: [this.fontControl, this.fontColor, this.backgroundColor, this.alternateFontColor, this.alternateBackgroundColor, this.textWrap] });
    valuesOptionsGroup = new formattingSettings.Group({ name: "valuesOptionsGroup", displayName: "Options", slices: [this.switchValuesToRows] });
    name: string = "values";
    displayName: string = "Values";
    groups = [this.textGroup, this.valuesOptionsGroup];
}

// 4. CARD COLUMN HEADERS
class ColumnHeadersCardSettings {
    fontControl = new formattingSettings.FontControl({
        name: "fontControl",
        displayName: "Font",
        fontFamily: new formattingSettings.FontPicker({ name: "fontFamily", displayName: "Font family", value: "Segoe UI" }),
        fontSize: new formattingSettings.NumUpDown({ name: "fontSize", displayName: "Font size", value: 10 }),
        bold: new formattingSettings.ToggleSwitch({ name: "bold", displayName: "Bold", value: false }),
        italic: new formattingSettings.ToggleSwitch({ name: "italic", displayName: "Italic", value: false }),
        underline: new formattingSettings.ToggleSwitch({ name: "underline", displayName: "Underline", value: false })
    });
    fontColor = new formattingSettings.ColorPicker({ name: "fontColor", displayName: "Text color", value: { value: "#64748b" } });
    backgroundColor = new formattingSettings.ColorPicker({ name: "backgroundColor", displayName: "Background color", value: { value: "#f8fafc" } });
    headerAlignment = new formattingSettings.ItemDropdown({ name: "headerAlignment", displayName: "Header alignment", value: { value: "Right", displayName: "Right" }, items: [{ value: "Left", displayName: "Left" }, { value: "Center", displayName: "Center" }, { value: "Right", displayName: "Right" }] });
    titleAlignment = new formattingSettings.ItemDropdown({ name: "titleAlignment", displayName: "Title alignment", value: { value: "Left", displayName: "Left" }, items: [{ value: "Left", displayName: "Left" }, { value: "Center", displayName: "Center" }, { value: "Right", displayName: "Right" }] });
    textWrap = new formattingSettings.ToggleSwitch({ name: "textWrap", displayName: "Text wrap", value: true });

    textGroup = new formattingSettings.Group({ name: "textGroup", displayName: "Text", slices: [this.fontControl, this.fontColor, this.backgroundColor, this.headerAlignment, this.titleAlignment, this.textWrap] });
    name: string = "columnHeaders";
    displayName: string = "Column Headers";
    groups = [this.textGroup];
}

// 5. CARD ROW HEADERS
class RowHeadersCardSettings {
    fontControl = new formattingSettings.FontControl({
        name: "fontControl",
        displayName: "Font",
        fontFamily: new formattingSettings.FontPicker({ name: "fontFamily", displayName: "Font family", value: "Segoe UI" }),
        fontSize: new formattingSettings.NumUpDown({ name: "fontSize", displayName: "Font size", value: 10 }),
        bold: new formattingSettings.ToggleSwitch({ name: "bold", displayName: "Bold", value: false }),
        italic: new formattingSettings.ToggleSwitch({ name: "italic", displayName: "Italic", value: false }),
        underline: new formattingSettings.ToggleSwitch({ name: "underline", displayName: "Underline", value: false })
    });
    fontColor = new formattingSettings.ColorPicker({ name: "fontColor", displayName: "Text color", value: { value: "#1e293b" } });
    backgroundColor = new formattingSettings.ColorPicker({ name: "backgroundColor", displayName: "Background color", value: { value: "#ffffff" } });
    bandedRowColor = new formattingSettings.ToggleSwitch({ name: "bandedRowColor", displayName: "Banded row color", value: true });
    alignment = new formattingSettings.ItemDropdown({ name: "alignment", displayName: "Alignment", value: { value: "Left", displayName: "Left" }, items: [{ value: "Left", displayName: "Left" }, { value: "Center", displayName: "Center" }, { value: "Right", displayName: "Right" }] });
    textWrap = new formattingSettings.ToggleSwitch({ name: "textWrap", displayName: "Text wrap", value: true });
    iconsEnabled = new formattingSettings.ToggleSwitch({ name: "iconsEnabled", displayName: "+/- icons", value: true });
    iconColor = new formattingSettings.ColorPicker({ name: "iconColor", displayName: "Color", value: { value: "#64748b" } });
    iconSize = new formattingSettings.NumUpDown({ name: "iconSize", displayName: "Size", value: 8 });
    stepped = new formattingSettings.ToggleSwitch({ name: "stepped", displayName: "Stepped layout", value: true });
    steppedIndent = new formattingSettings.NumUpDown({ name: "steppedIndent", displayName: "Stepped layout indentation", value: 10 });

    textGroup = new formattingSettings.Group({ name: "textGroup", displayName: "Text", slices: [this.fontControl, this.fontColor, this.backgroundColor, this.bandedRowColor, this.alignment, this.textWrap] });
    iconsGroup = new formattingSettings.Group({ name: "iconsGroup", displayName: "+/- icons", slices: [this.iconsEnabled, this.iconColor, this.iconSize] });
    name: string = "rowHeaders";
    displayName: string = "Row Headers";
    groups = [this.textGroup, this.iconsGroup];
}

class AdvancedFormattingCardSettings {
    styleTemplate = new formattingSettings.ItemDropdown({
        name: "styleTemplate",
        displayName: "Style Template",
        value: { value: "Custom", displayName: "Custom (JSON Editor)" },
        items: [
            { value: "Custom", displayName: "Custom (JSON Editor)" },
            { value: "ClassicSlate", displayName: "1. Classic Slate" },
            { value: "ExecutiveGraphite", displayName: "2. Executive Graphite" },
            { value: "CharcoalLedger", displayName: "3. High-Contrast Charcoal" },
            { value: "CoolSteel", displayName: "4. Cool Steel Ledger" },
            { value: "TypographicStark", displayName: "5. Typographic Stark" },
            { value: "OceanicSeamless", displayName: "6. Oceanic Seamless" },
            { value: "PremiumCorporate", displayName: "7. Premium Corporate" }
        ]
    });

    jsonConfig = new formattingSettings.TextInput({
        name: "jsonConfig",
        displayName: "JSON Code Setup",
        value: "{\n  \"*\" : {\n    \"alignment\": \"Center\",\n    \"textColor\": \"#1e293b\",\n    \"backgroundColor\": \"#ffffff\",\n    \"alternateTextColor\": \"#1e293b\",\n    \"alternateBackgroundColor\": \"#ffffff\",\n    \"fontFamily\": \"Segoe UI\",\n    \"fontSize\": 10,\n    \"bold\": false,\n    \"italic\": false,\n    \"underline\": false,\n    \"textWrap\": true,\n    \"switchValuesToRows\": false,\n    \"decimalPlaces\": 2,\n    \"displayUnits\": \"None\"\n  }\n}",
        placeholder: "Nhập mã JSON cấu hình định dạng tại đây..."
    });

    name: string = "advancedFormatting";
    displayName: string = "Advanced Measure Formatting";
    groups = [new formattingSettings.Group({
        name: "jsonGroup",
        displayName: "Measures Style JSON",
        slices: [this.styleTemplate, this.jsonConfig]
    })];
}

export class VisualFormattingSettingsModel extends FormattingSettingsModel {
    layoutCard = new LayoutCardSettings();
    gridCard = new GridCardSettings();
    rowHeadersCard = new RowHeadersCardSettings();
    columnHeadersCard = new ColumnHeadersCardSettings();
    valuesCard = new ValuesCardSettings();
    advancedFormatting = new AdvancedFormattingCardSettings();

    cards = [
        this.layoutCard, this.gridCard, this.valuesCard,
        this.advancedFormatting
    ];
}