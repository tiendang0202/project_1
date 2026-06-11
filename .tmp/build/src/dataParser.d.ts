import powerbi from "powerbi-visuals-api";
import DataViewMatrix = powerbi.DataViewMatrix;
import IVisualHost = powerbi.extensibility.visual.IVisualHost;
import { TreeNode, ColumnNode, ColumnLeaf } from "./models";
export declare class DataParser {
    allNodeMap: Map<string, TreeNode>;
    columnRoots: ColumnNode[];
    columnLeafNodes: ColumnLeaf[];
    grandTotalValues: (number | null)[];
    private host;
    private getNodeLabel;
    parseColumns(matrix: DataViewMatrix, measureOrder?: number[], virtualMeasures?: any): void;
    parseRows(matrix: DataViewMatrix, collapsedKeys: Set<string>, host: IVisualHost, settings?: any, virtualMeasures?: any): TreeNode[];
    private extractGrandTotals;
    private buildFromMatrix;
}
