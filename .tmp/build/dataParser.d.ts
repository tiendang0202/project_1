import powerbi from "powerbi-visuals-api";
import DataViewMatrix = powerbi.DataViewMatrix;
import IVisualHost = powerbi.extensibility.visual.IVisualHost;
import { TreeNode, ColumnNode, ColumnLeaf } from "./models";
export declare class DataParser {
    allNodeMap: Map<string, TreeNode>;
    columnRoots: ColumnNode[];
    columnLeafNodes: ColumnLeaf[];
    grandTotalValues: (number | null)[];
    private getNodeLabel;
    parseColumns(matrix: DataViewMatrix, measureOrder?: number[]): void;
    parseRows(matrix: DataViewMatrix, collapsedKeys: Set<string>, host: IVisualHost): TreeNode[];
    private extractGrandTotals;
    private buildFromMatrix;
}
