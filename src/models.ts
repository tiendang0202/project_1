import powerbi from "powerbi-visuals-api";
import DataViewMatrixNode = powerbi.DataViewMatrixNode;
import ISelectionId = powerbi.visuals.ISelectionId;

export interface ColumnNode {
    label: string;
    level: number;
    children: ColumnNode[];
    isLeaf: boolean;
    leafIndex?: number;
    valueSourceIndex?: number;
    colSpan: number;
}

export interface ColumnLeaf {
    index: number;
    labels: string[];
    valueSourceIndex: number;
}

export interface TreeNode {
    key: string;
    label: string;
    level: number;
    children: TreeNode[];
    rawValues: DataViewMatrixNode["values"] | null;
    displayValues: (number | null)[];
    isExpanded: boolean;
    hasChildren: boolean;
    identity: ISelectionId | null;
    parent?: TreeNode;
    pathLabels: string[];
    isSubtotal?: boolean;
}

export interface DataRecord {
    labels: string[];
    values: (number | null)[];
    identity?: ISelectionId | null;
}
