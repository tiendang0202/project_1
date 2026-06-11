import powerbi from "powerbi-visuals-api";
import DataViewMatrix = powerbi.DataViewMatrix;
import DataViewMatrixNode = powerbi.DataViewMatrixNode;
import IVisualHost = powerbi.extensibility.visual.IVisualHost;
import ISelectionId = powerbi.visuals.ISelectionId;
import { TreeNode, ColumnNode, ColumnLeaf } from "./models";

export class DataParser {
    public allNodeMap: Map<string, TreeNode> = new Map();
    public columnRoots: ColumnNode[] = [];
    public columnLeafNodes: ColumnLeaf[] = [];
    public grandTotalValues: (number | null)[] = [];

    private host!: IVisualHost;

    private getNodeLabel(node: DataViewMatrixNode): string {
        const localization = this.host?.createLocalizationManager();

        if (node.levelValues && node.levelValues.length > 0) {
            const val = node.levelValues[node.levelValues.length - 1].value;
            if (val !== null && val !== undefined) return val.toString();
        }
        if (node.value !== null && node.value !== undefined) {
            return node.value.toString();
        }

        if (node.isSubtotal) {
            return localization ? localization.getDisplayName("Visual_Subtotal") : "Total";
        }
        return "";
    }

    public parseColumns(matrix: DataViewMatrix, measureOrder?: number[], virtualMeasures?: any): void {
        this.columnRoots = [];
        this.columnLeafNodes = [];

        // Đăng ký các tên Measure ảo vào danh sách valueSources của hệ thống Power BI
        if (matrix.valueSources) {
            // Lọc bỏ sạch sẽ các Measure ảo cũ từ vòng render trước để tránh ô nhiễm tích tụ dữ liệu reference
            const extendedSources = matrix.valueSources.filter(s => s && !s.queryName?.startsWith("virtual_"));
            if (virtualMeasures && Object.keys(virtualMeasures).length > 0) {
                Object.keys(virtualMeasures).forEach(vName => {
                    if (!extendedSources.some(s => s && s.displayName === vName)) {
                        extendedSources.push({ displayName: vName, queryName: `virtual_${vName}` } as any);
                    }
                });
            }
            matrix.valueSources = extendedSources;
        }

        const rawLeafNodes: ColumnLeaf[] = [];

        const colLevels = matrix.columns?.levels || [];
        const dimLevels = colLevels.filter(l => !l.sources.some(s => s.isMeasure || (s.roles && s.roles["Values"])));
        const maxDimLevels = dimLevels.length;
        const columnDimensionOrder = dimLevels.map((_, i) => i);

        // Bộ đếm chỉ số lá nội bộ, cam kết khớp 1:1 với cấu trúc mảng thưa node.values của API
        let nativeLeafCounter = 0;

        const extractLeaves = (nodes: DataViewMatrixNode[], path: string[]) => {
            if (!nodes) return;
            nodes.forEach((node, childIndex) => {
                let label = this.getNodeLabel(node);
                const isMeasureNode = !node.identity && (!node.children || node.children.length === 0);
                let mappedMeasureIndex = -1;

                if (isMeasureNode) {
                    const src = matrix.valueSources?.[childIndex];
                    if (src) {
                        label = src.displayName;
                        mappedMeasureIndex = childIndex;
                    }
                }

                if (mappedMeasureIndex === -1 && label !== "" && label !== "Total" && matrix.valueSources) {
                    const foundIdx = matrix.valueSources.findIndex(s => s.displayName === label);
                    if (foundIdx >= 0) mappedMeasureIndex = foundIdx;
                }

                const currentPath = [...path];
                if (node.isSubtotal) {
                    currentPath.push("Total");
                    while (currentPath.length < maxDimLevels) currentPath.push("");
                } else {
                    currentPath.push(label);
                }

                if (node.children && node.children.length > 0) {
                    extractLeaves(node.children, currentPath);
                } else {
                    const fullLabels = [...currentPath];
                    while (fullLabels.length < maxDimLevels) fullLabels.push("");

                    // Khóa cứng tọa độ index cố định theo đúng vị trí phân cấp hệ thống cung cấp
                    rawLeafNodes.push({
                        index: nativeLeafCounter++,
                        labels: fullLabels,
                        valueSourceIndex: mappedMeasureIndex >= 0 ? mappedMeasureIndex : -1
                    });
                }
            });
        };

        // Giai đoạn 1: Trích xuất chính xác tọa độ gốc của hệ thống
        extractLeaves(matrix.columns?.root?.children || [], []);

        // Giai đoạn 2: Cấp phát dải tọa độ độc lập cho Measure ảo (Bắt đầu từ mốc cuối của cột hệ thống)
        if (virtualMeasures && Object.keys(virtualMeasures).length > 0 && matrix.valueSources) {
            const prefixSet = new Set<string>();
            const prefixList: string[][] = [];
            rawLeafNodes.forEach(leaf => {
                const prefix = leaf.labels.slice(0, leaf.labels.length - 1);
                const key = prefix.join("|");
                if (!prefixSet.has(key)) {
                    prefixSet.add(key);
                    prefixList.push(prefix);
                }
            });
            if (prefixList.length === 0) prefixList.push([]);

            let virtualLeafCounter = nativeLeafCounter; // Tách biệt scope biến đếm an toàn

            Object.keys(virtualMeasures).forEach(vName => {
                const vMIdx = matrix.valueSources!.findIndex(s => s && s.displayName === vName);
                if (vMIdx >= 0) {
                    prefixList.forEach(prefix => {
                        rawLeafNodes.push({
                            index: virtualLeafCounter++, // Tọa độ an toàn không đè lên vùng dữ liệu thô của Power BI
                            labels: [...prefix, vName],
                            valueSourceIndex: vMIdx
                        });
                    });
                }
            });
        }

        if (rawLeafNodes.length === 0 && matrix.valueSources) {
            matrix.valueSources.forEach((src, mIdx) => {
                rawLeafNodes.push({
                    index: mIdx,
                    labels: [src ? src.displayName : `Measure ${mIdx}`],
                    valueSourceIndex: mIdx
                });
            });
        }

        if (measureOrder && measureOrder.length > 0) {
            rawLeafNodes.sort((a, b) => {
                return measureOrder.indexOf(a.valueSourceIndex) - measureOrder.indexOf(b.valueSourceIndex);
            });
        }

        const buildColLevel = (dataPoints: ColumnLeaf[], depth: number): ColumnNode[] => {
            if (depth >= columnDimensionOrder.length) {
                if ((matrix.valueSources?.length || 0) <= 1 && columnDimensionOrder.length > 0) {
                    return [];
                }
                return dataPoints.map(dp => {
                    // SỬA THÀNH: Khởi tạo bằng chuỗi rỗng ""
                    let finalLabel = "";
                    if (dp.valueSourceIndex >= 0 && matrix.valueSources?.[dp.valueSourceIndex]) {
                        finalLabel = matrix.valueSources[dp.valueSourceIndex].displayName;
                    } else if (dp.labels.length > columnDimensionOrder.length) {
                        finalLabel = dp.labels[dp.labels.length - 1];
                    }
                    return {
                        label: finalLabel,
                        level: depth,
                        children: [],
                        isLeaf: true,
                        colSpan: 1,
                        leafIndex: dp.index,
                        valueSourceIndex: dp.valueSourceIndex
                    } as ColumnNode;
                });
            }

            const dimIdx = columnDimensionOrder[depth];
            const grouped = new Map<string, ColumnLeaf[]>();
            for (const dp of dataPoints) {
                // SỬA THÀNH: Dự phòng chuỗi rỗng "" nếu dữ liệu null
                const lbl = dp.labels[dimIdx] ?? "";
                if (!grouped.has(lbl)) grouped.set(lbl, []);
                grouped.get(lbl)!.push(dp);
            }

            const result: ColumnNode[] = [];
            grouped.forEach((records, lbl) => {
                const children = buildColLevel(records, depth + 1);
                const isLeaf = children.length === 0;
                const node: ColumnNode = {
                    label: lbl,
                    level: depth,
                    children,
                    isLeaf,
                    colSpan: isLeaf ? 1 : children.reduce((s, c) => s + c.colSpan, 0)
                };
                if (isLeaf) {
                    node.leafIndex = records[0].index;
                    node.valueSourceIndex = records[0].valueSourceIndex;
                }
                result.push(node);
            });
            return result;
        };

        this.columnRoots = buildColLevel(rawLeafNodes, 0);

        const flattenLeaves = (nodes: ColumnNode[], currentPath: string[] = []) => {
            nodes.forEach(n => {
                if (n.isLeaf) {
                    this.columnLeafNodes.push({
                        index: n.leafIndex!,
                        labels: [...currentPath],
                        valueSourceIndex: n.valueSourceIndex!,
                        path: [...currentPath, n.label] // Thêm n.label để phân định rõ ràng các measure khác nhau
                    } as any);
                } else {
                    flattenLeaves(n.children, [...currentPath, n.label]);
                }
            });
        };

        flattenLeaves(this.columnRoots, []);

        // Ghi nhớ vị trí xuất hiện đan xen tự nhiên chuẩn ban đầu từ hệ thống Power BI
        this.columnLeafNodes.forEach((leaf, idx) => {
            (leaf as any).preSortedIndex = idx;
        });
    }

    // 🌟 KHÔI PHỤC HOÀN TOÀN VỀ NATIVE: Nhận thêm cấu hình virtualMeasures phục vụ giải toán
    public parseRows(matrix: DataViewMatrix, collapsedKeys: Set<string>, host: IVisualHost, settings?: any, virtualMeasures?: any): TreeNode[] {
        this.host = host;
        this.allNodeMap = new Map();
        this.extractGrandTotals(matrix, virtualMeasures);

        // 🔑 PHÁT HIỆN CHẾ ĐỘ GO-TO-NEXT-LEVEL:
        // Khi người dùng drill "Go to Next Level" từ Level 2 trở đi, Power BI sẽ ngắt
        // khả năng expand/collapse của hierarchy bằng cách set canBeExpanded = false
        // trên TẤT CẢ các levels hiện hành trong matrix.
        // Trong trường hợp này, dấu + phải bị ẩn vì toggleExpandCollapse() sẽ không hoạt động.
        const levels = matrix.rows?.levels || [];
        const rootNodes = matrix.rows?.root?.children || [];
        const firstRootNode = rootNodes[0];
        const isGoToNextLevelMode = (levels.length > 0 && !levels.some(l => l.canBeExpanded === true)) ||
            (!!firstRootNode && firstRootNode.level !== undefined && firstRootNode.level > 0);

        const roots = this.buildFromMatrix(matrix.rows.root.children || [], 0, "", [], collapsedKeys, host, matrix, [], settings, isGoToNextLevelMode, virtualMeasures);
        return roots.filter(n => !n.isSubtotal);
    }

    private extractGrandTotals(matrix: DataViewMatrix, virtualMeasures?: any): void {
        let rootValues = matrix.rows.root.values;
        if ((!rootValues || Object.keys(rootValues).length === 0) && matrix.rows.root.children) {
            const rootSubtotal = matrix.rows.root.children.find(c => c.isSubtotal);
            if (rootSubtotal) {
                rootValues = rootSubtotal.values;
            }
        }

        this.grandTotalValues = [];
        if (rootValues && Object.keys(rootValues).length > 0) {
            this.columnLeafNodes.forEach(leaf => {
                let intersection = rootValues![leaf.index];
                if (!intersection) intersection = (rootValues as any)[leaf.index.toString()];
                const val = intersection ? (intersection.value !== undefined ? intersection.value : intersection) : null;
                this.grandTotalValues[leaf.index] = typeof val === "number" ? val : null;
            });
        }

        // Thực thi giải toán công thức chuỗi phẳng cho riêng hàng Tổng lớn Grand Total theo đúng tọa độ chính xác
        if (virtualMeasures && Object.keys(virtualMeasures).length > 0 && this.grandTotalValues.length > 0) {
            Object.keys(virtualMeasures).forEach(vName => {
                const formula = typeof virtualMeasures[vName] === "string" ? virtualMeasures[vName] : (virtualMeasures[vName]?.formula || "");
                this.columnLeafNodes.forEach((vLeaf) => {
                    const vMeasureName = matrix.valueSources?.[vLeaf.valueSourceIndex]?.displayName;
                    if (vMeasureName === vName) {
                        const prefix = vLeaf.labels.join("|");
                        const context: { [key: string]: number } = {};
                        this.columnLeafNodes.forEach((sLeaf) => {
                            const sPrefix = sLeaf.labels.join("|");
                            if (sPrefix === prefix) {
                                const mName = matrix.valueSources?.[sLeaf.valueSourceIndex]?.displayName;
                                if (mName && mName !== vName) {
                                    const val = this.grandTotalValues[sLeaf.index];
                                    context[mName] = typeof val === "number" ? val : 0;
                                }
                            }
                        });
                        try {
                            let expr = formula;
                            Object.keys(context).forEach(mName => {
                                const escapedMName = mName.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&');
                                const regex = new RegExp(`\\[${escapedMName}\\]`, 'g');
                                expr = expr.replace(regex, context[mName].toString());
                            });
                            if (/^[0-9.+\-*\/()\s]+$/.test(expr)) {
                                const res = new Function(`return (${expr});`)();
                                this.grandTotalValues[vLeaf.index] = (typeof res === "number" && isFinite(res)) ? res : null;
                            } else {
                                this.grandTotalValues[vLeaf.index] = null;
                            }
                        } catch (e) { this.grandTotalValues[vLeaf.index] = null; }
                    }
                });
            });
        }
    }

    // =========================================================================
    // ⚡ ĐOẠN CODE MỚI (CẬP NHẬT HOÀN CHỈNH TRONG DATAPARSER.TS)
    // =========================================================================
    private buildFromMatrix(
        nodes: DataViewMatrixNode[],
        level: number,
        parentKey: string,
        parentPath: string[],
        collapsedKeys: Set<string>,
        host: IVisualHost,
        matrix: DataViewMatrix,
        ancestors: DataViewMatrixNode[],
        settings?: any,
        isGoToNextLevelMode: boolean = false,
        virtualMeasures?: any
    ): TreeNode[] {
        return nodes.map((node, idx) => {
            const isSubtotalNode = !!node.isSubtotal;

            // ĐỒNG BỘ VỚI DIM COL: Nếu dữ liệu gốc rỗng/null thì trả về chuỗi rỗng "" 
            // Giúp giao diện hàng phẳng, thoáng đãng và tối ưu hóa bộ lọc điều kiện ô tìm kiếm
            let label = "";
            if (isSubtotalNode) {
                label = "Total";
            } else {
                label = node.value !== null && node.value !== undefined && node.value.toString().trim() !== ""
                    ? node.value.toString()
                    : "";
            }

            // CHỈNH SỬA: Node subtotal không có identity lọc chéo, tạo key giả lập ổn định
            const identityKey = node.identity ? JSON.stringify(node.identity) : `subtotal_${idx}`;
            const key = parentKey ? `${parentKey}|${identityKey}` : identityKey;
            const currentPath = [...parentPath, label];

            let selectionId: ISelectionId | null = null;
            // Chỉ tạo selectionId lọc chéo cho hàng dữ liệu thường
            if (!isSubtotalNode && host && host.createSelectionIdBuilder && matrix.rows.levels) {
                try {
                    let nodeSelectionBuilder = host.createSelectionIdBuilder();
                    const currentChain = [...ancestors, node];
                    for (let i = 0; i < currentChain.length; i++) {
                        nodeSelectionBuilder = nodeSelectionBuilder.withMatrixNode(currentChain[i], matrix.rows.levels);
                    }
                    selectionId = nodeSelectionBuilder.createSelectionId();
                } catch (e) { }
            }

            let nodeValuesToUse = node.values;
            if ((!nodeValuesToUse || Object.keys(nodeValuesToUse).length === 0) && node.children) {
                const subtotalChild = node.children.find(c => c.isSubtotal);
                if (subtotalChild) {
                    nodeValuesToUse = subtotalChild.values;
                }
            }

            const displayValues: (number | null)[] = [];
            this.columnLeafNodes.forEach(leaf => {
                let intersection = nodeValuesToUse ? nodeValuesToUse[leaf.index] : null;
                if (!intersection && nodeValuesToUse) intersection = (nodeValuesToUse as any)[leaf.index.toString()];
                const val = intersection ? (intersection.value !== undefined ? intersection.value : intersection) : null;
                displayValues[leaf.index] = typeof val === "number" ? val : null;
            });

            // Thực thi bóc tách đối số giải toán công thức chuỗi phẳng cho dòng thường và dòng tổng phụ dọc theo đúng tọa độ chính xác
            if (virtualMeasures && Object.keys(virtualMeasures).length > 0) {
                Object.keys(virtualMeasures).forEach(vName => {
                    const formula = typeof virtualMeasures[vName] === "string" ? virtualMeasures[vName] : (virtualMeasures[vName]?.formula || "");
                    this.columnLeafNodes.forEach((vLeaf) => {
                        const vMeasureName = matrix.valueSources?.[vLeaf.valueSourceIndex]?.displayName;
                        if (vMeasureName === vName) {
                            const prefix = vLeaf.labels.join("|");
                            const context: { [key: string]: number } = {};
                            this.columnLeafNodes.forEach((sLeaf) => {
                                const sPrefix = sLeaf.labels.join("|");
                                if (sPrefix === prefix) {
                                    const mName = matrix.valueSources?.[sLeaf.valueSourceIndex]?.displayName;
                                    if (mName && mName !== vName) {
                                        const val = displayValues[sLeaf.index];
                                        context[mName] = typeof val === "number" ? val : 0;
                                    }
                                }
                            });
                            try {
                                let expr = formula;
                                Object.keys(context).forEach(mName => {
                                    const escapedMName = mName.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&');
                                    const regex = new RegExp(`\\[${escapedMName}\\]`, 'g');
                                    expr = expr.replace(regex, context[mName].toString());
                                });
                                if (/^[0-9.+\-*\/()\s]+$/.test(expr)) {
                                    const res = new Function(`return (${expr});`)();
                                    displayValues[vLeaf.index] = (typeof res === "number" && isFinite(res)) ? res : null;
                                } else {
                                    displayValues[vLeaf.index] = null;
                                }
                            } catch (e) { displayValues[vLeaf.index] = null; }
                        }
                    });
                });
            }

            const currentLevelMetadata = matrix.rows.levels?.[level];
            const totalMatrixLevels = matrix.rows.levels?.length || 1;

            // 🔑 SỬA GO-TO-NEXT-LEVEL BUG:
            // Khi đang ở chế độ go_to_next_level (isGoToNextLevelMode = true),
            // Power BI không hỗ trợ expand/collapse nữa → ẩn dấu + bằng cách
            // ép hasChildren = false, dù node.isCollapsed có giá trị hay không.
            const hasChildren = !isSubtotalNode &&
                !isGoToNextLevelMode &&
                node.isCollapsed !== undefined &&
                currentLevelMetadata?.canBeExpanded === true;

            const isExpanded = isSubtotalNode ? false : (node.isCollapsed === false || node.isCollapsed === undefined);

            const treeNode: TreeNode = {
                key, label, level, children: [], rawValues: nodeValuesToUse ?? null, displayValues,
                isExpanded,
                hasChildren,
                identity: selectionId, pathLabels: currentPath,
                isSubtotal: isSubtotalNode // Ghi nhận vào Model
            };

            if (treeNode.hasChildren && node.children) {
                treeNode.children = this.buildFromMatrix(
                    node.children,
                    level + 1,
                    key,
                    currentPath,
                    collapsedKeys,
                    host,
                    matrix,
                    [...ancestors, node],
                    settings,
                    isGoToNextLevelMode,
                    virtualMeasures  // ← Đẩy tiếp context virtualMeasures xuống sâu
                );
                treeNode.children.forEach(c => c.parent = treeNode);
            }

            this.allNodeMap.set(key, treeNode);
            return treeNode;
        });
    }
}