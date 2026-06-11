/**
 * Test script for ProMatrix Re-pivot Logic
 */
interface DataRecord {
    labels: string[];
    values: (number | null)[];
}
interface TreeNode {
    label: string;
    level: number;
    children: TreeNode[];
    displayValues: (number | null)[];
}
declare function calculateSmartTotal(values: (number | null)[]): number | null;
declare function transformHierarchy(records: DataRecord[], dimensionOrder: number[], numMeasures: number): TreeNode[];
declare const mockRecords: DataRecord[];
declare const numMeasures = 2;
declare const tree1: TreeNode[];
declare const tree2: TreeNode[];
declare function printTree(nodes: TreeNode[], indent?: string): void;
