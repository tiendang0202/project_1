import powerbi from "powerbi-visuals-api";
import DataViewMatrix = powerbi.DataViewMatrix;
import ISelectionManager = powerbi.extensibility.ISelectionManager;
import IVisualHost = powerbi.extensibility.visual.IVisualHost;
import { TreeNode } from "./models";
import { VisualFormattingSettingsModel } from "./settings";
import { DataParser } from "./dataParser";
import { SortRule } from "./visual";
export declare class Renderer {
    target: HTMLElement;
    viewport: HTMLElement;
    theadEl: HTMLElement;
    tbodyEl: HTMLElement;
    host: IVisualHost;
    columnWidths: number[];
    private isResizing;
    isAutoResize: boolean;
    onToggleNode?: (key: string) => void;
    onManualResize?: () => void;
    onToggleColumnNode?: (key: string) => void;
    collapsedColKeys: Set<string>;
    onSort?: (type: "row-dim" | "col-dim" | "measure-total" | "measure-detail", index: number) => void;
    selectionManager: ISelectionManager;
    tooltipServiceWrapper: any;
    rowFilters: Map<number, {
        operator: string;
        value: string;
    }>;
    onFilterChange?: () => void;
    isReorderMeasuresActive: boolean;
    measureOrder: number[];
    advancedFilterScript: string;
    evaluateAdvancedFilter?: (context: {
        [key: string]: string;
    }) => boolean;
    constructor(target: HTMLElement);
    updateViewport(viewport: powerbi.IViewport): void;
    private hexToRgba;
    private flattenVisibleRows;
    private applyAdvancedGridAndBorders;
    private getSafeAlignment;
    private applyFontStyles;
    private applyDynamicJsonFontOverrides;
    private interpolateColor;
    private parseHex;
    private applyConditionalFormatting;
    renderHeader(matrix: DataViewMatrix, formattingSettings: VisualFormattingSettingsModel, viewLevel: number, allNodeMap: Map<string, TreeNode>, dataParser: DataParser, sortQueue?: SortRule[], parsedJsonConfig?: any): void;
    renderTable(matrix: DataViewMatrix, formattingSettings: VisualFormattingSettingsModel, treeRoots: TreeNode[], viewLevel: number, allNodeMap: Map<string, TreeNode>, dataParser: DataParser, warnings?: {
        type: "Row" | "Column";
        dimName: string;
        measures: string[];
    }[], parsedJsonConfig?: any): void;
    recalculateStickyOffsets(): void;
    private addColResizer;
    private buildGrandTotalRow;
    private formatValueExtended;
}
