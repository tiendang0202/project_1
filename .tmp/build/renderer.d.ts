import powerbi from "powerbi-visuals-api";
import DataViewMatrix = powerbi.DataViewMatrix;
import ISelectionManager = powerbi.extensibility.ISelectionManager;
import { TreeNode } from "./models";
import { VisualFormattingSettingsModel } from "./settings";
import { DataParser } from "./dataParser";
import { TooltipServiceWrapper } from "./tooltipServiceWrapper";
export declare class Renderer {
    target: HTMLElement;
    viewport: HTMLElement;
    theadEl: HTMLElement;
    tbodyEl: HTMLElement;
    debugTextarea: HTMLTextAreaElement;
    onToggleNode?: (key: string) => void;
    selectionManager: ISelectionManager;
    tooltipServiceWrapper: TooltipServiceWrapper;
    constructor(target: HTMLElement);
    updateViewport(viewport: powerbi.IViewport): void;
    private hexToRgba;
    renderHeader(matrix: DataViewMatrix, formattingSettings: VisualFormattingSettingsModel, viewLevel: number, allNodeMap: Map<string, TreeNode>, dataParser: DataParser): void;
    private getColDepth;
    private getNodesAtLevel;
    renderTable(matrix: DataViewMatrix, formattingSettings: VisualFormattingSettingsModel, treeRoots: TreeNode[], viewLevel: number, allNodeMap: Map<string, TreeNode>, dataParser: DataParser): void;
    private flattenVisible;
    private buildDataRow;
    private buildGrandTotalRow;
    private formatValue;
    private applyHeaderStyle;
}
