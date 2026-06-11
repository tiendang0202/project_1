import * as d3 from "d3";
import powerbi from "powerbi-visuals-api";
import DataViewMatrix = powerbi.DataViewMatrix;
import ISelectionManager = powerbi.extensibility.ISelectionManager;
import IVisualHost = powerbi.extensibility.visual.IVisualHost;
import { valueFormatter } from "powerbi-visuals-utils-formattingutils";
import { TreeNode } from "./models";
import { VisualFormattingSettingsModel } from "./settings";
import { DataParser } from "./dataParser";
import { SortRule } from "./visual";

interface RenderRow {
    node: TreeNode;
    pathLabels: string[];
}

export class Renderer {
    public target: HTMLElement;
    public viewport: HTMLElement;
    public theadEl: HTMLElement;
    public tbodyEl: HTMLElement;
    public host!: IVisualHost;

    // Lưu trữ kích thước cột và quản lý trạng thái kéo chặn Sort nhầm

    // Lưu trữ kích thước cột và quản lý trạng thái kéo chặn Sort nhầm
    public columnWidths: number[] = [];
    private isResizing = false;
    public isAutoResize = true; // ↔️ Mặc định bật tự động tính cỡ cột như Power BI

    public onToggleNode?: (key: string) => void;
    public onManualResize?: () => void; // 回 Lắng nghe để tự ngắt Auto Size khi người dùng tự kéo cột
    public onToggleColumnNode?: (key: string) => void;
    public collapsedColKeys: Set<string> = new Set();
    public onSort?: (type: "row-dim" | "col-dim" | "measure-total" | "measure-detail", index: number) => void;
    public selectionManager!: ISelectionManager;
    public tooltipServiceWrapper!: any;

    // Bộ lưu trữ trạng thái bộ lọc cục bộ cho từng cột Row Dimension
    public rowFilters: Map<number, { operator: string, value: string }> = new Map();
    public onFilterChange?: () => void;

    // Khai báo thêm thuộc tính lưu trữ trạng thái Reorder
    public isReorderMeasuresActive: boolean = true;
    public measureOrder: number[] = [];

    // Con trỏ nhận hàm đánh giá biểu thức nâng cao kết hợp đa trục truyền từ visual.ts
    public advancedFilterScript: string = "";
    public evaluateAdvancedFilter?: (context: { [key: string]: string }) => boolean;

    constructor(target: HTMLElement) {
        this.target = target;

        const wrap = document.createElement("div");
        wrap.className = "pm-container";
        // Chuyển sang antialiased giúp tối ưu luồng render phần cứng GPU, loại bỏ độ trễ rasterize khi cuộn
        wrap.style.setProperty("-webkit-font-smoothing", "antialiased");
        wrap.style.setProperty("-moz-osx-font-smoothing", "grayscale");
        wrap.style.setProperty("text-rendering", "optimizeLegibility");

        const toolbar = document.createElement("div");
        toolbar.className = "pm-toolbar";
        toolbar.style.position = "relative";
        wrap.appendChild(toolbar);

        const vp = document.createElement("div");
        vp.className = "pm-viewport";

        const table = document.createElement("table");
        table.className = "pm-table";

        const thead = document.createElement("thead");
        thead.className = "pm-thead";
        const tbody = document.createElement("tbody");
        tbody.className = "pm-tbody";

        table.appendChild(thead);
        table.appendChild(tbody);
        vp.appendChild(table);
        wrap.appendChild(vp);
        this.target.appendChild(wrap);

        this.viewport = vp;
        this.theadEl = thead;
        this.tbodyEl = tbody;

        // 🎯 INJECT STYLE CHI PHỐI CURSOR & HIGHLIGHT TOÀN DIỆN:
        // Cấu hình mượt mà cho trải nghiệm di chuột, dùng !important để đè màu nền inline chính xác tuyệt đối
        const interactiveStyleEl = document.createElement("style");
        interactiveStyleEl.textContent = `
        /* 1. Phân tách Cursor: Bàn tay cho dòng thường có tương tác, Mũi tên cho dòng tổng */
        .pm-data-row {
            cursor: pointer !important;
        }
        .pm-subtotal-row, .pm-grand-total-row {
            cursor: default !important;
        }
        
        /* 2. Highlight cả dòng khi di chuột vào phạm vi dòng dữ liệu (Giống Ma trận gốc Power BI) */
        .pm-data-row:hover td {
            background-color: #f1f5f9 !important; /* Màu xám Slate 100 nhẹ nhàng tinh tế */
        }
        
/* 3. Highlight ô cụ thể nổi bật hơn hẳn khi trỏ trực diện vào ô giá trị đó */
        .pm-value-cell:hover, .pm-row-header:hover {
            background-color: #cbd5e1 !important; /* Màu xám Slate 300 rõ nét tạo chiều sâu */
            filter: brightness(0.96);
        }
        
/* Cho phép bôi đen chọn chữ đối với các ô tiêu đề và ô số */
        .pm-value-cell, .pm-row-header, .pm-col-header {
            user-select: text !important;
            -webkit-user-select: text !important;
        }

        /* Khóa cứng Layer đồ họa (Hardware Acceleration), ép trình duyệt giữ nguyên độ nét của chữ khi đang cuộn ma trận */
        .pm-row-header, .pm-subtotal-cell, .pm-grand-total-cell, .pm-col-header, .pm-value-cell {
            backface-visibility: hidden;
            -webkit-backface-visibility: hidden;
        }
    `;
        this.target.appendChild(interactiveStyleEl);
    }

    public updateViewport(viewport: powerbi.IViewport): void {
        if (!viewport) return;
        this.viewport.style.width = `${viewport.width}px`;
        this.viewport.style.height = `${viewport.height}px`;
    }

    private hexToRgba(hex: string, alpha: number): string {
        if (!hex) return `rgba(0,0,0,${alpha})`;
        hex = hex.replace("#", "");
        if (hex.length === 3) {
            hex = hex.split("").map(s => s + s).join("");
        }
        const num = parseInt(hex, 16);
        const r = (num >> 16) & 255;
        const g = (num >> 8) & 255;
        const b = num & 255;
        return `rgba(${r}, ${g}, ${b}, ${alpha})`;
    }

    // 🚀 ĐÃ CẬP NHẬT: Nhận diện cấu hình showSubtotal (Global & perRowLevel) cho trục dọc
    // 🚀 ĐÃ CẬP NHẬT: Nhận diện cấu hình showSubtotal (Global & perRowLevel) cho trục dọc
    private flattenVisibleRows(nodes: TreeNode[], currentPath: string[] = [], rowSubtotalPosition: string = "Bottom", parsedJsonConfig?: any, matrix?: any, dataParser?: DataParser, isCompact: boolean = true): RenderRow[] {
        let result: RenderRow[] = [];
        if (!nodes) return result;

        // 🌟 KHỞI TẠO DUY NHẤT: Quét trạng thái từ khóa của các ô tìm kiếm hàng nội bộ một lần ở đầu hàm
        const isLocalRowFilteringActive = this.rowFilters && Array.from(this.rowFilters.values()).some(f => (f.value && f.value.trim() !== "") || f.operator === "Blank" || f.operator === "Not blank");

        for (const node of nodes) {
            // 🌟 CẬP NHẬT: Ẩn hoàn toàn dòng subtotal đứng khi bộ lọc nâng cao HOẶC ô tìm kiếm hàng đang hoạt động
            if (node.isSubtotal && ((this.advancedFilterScript && this.advancedFilterScript.trim() !== "") || isLocalRowFilteringActive)) {
                continue;
            }

            if (rowSubtotalPosition === "Top" && node.isSubtotal) {
                continue;
            }

            if (node.isSubtotal) {
                const subtotalConfig = parsedJsonConfig?.subtotals?.rowSubtotals || {};
                let currentStyle = { ...subtotalConfig };
                if (subtotalConfig.perRowLevel === true && subtotalConfig.levels && matrix?.rows?.levels) {
                    const levelName = matrix.rows.levels[node.level]?.sources?.[0]?.displayName;
                    if (levelName) {
                        const targetKey = Object.keys(subtotalConfig.levels).find(
                            k => k.trim().toLowerCase() === levelName.trim().toLowerCase()
                        );
                        if (targetKey && subtotalConfig.levels[targetKey]) {
                            currentStyle = { ...currentStyle, ...subtotalConfig.levels[targetKey] };
                        }
                    }
                } else {
                    currentStyle.showSubtotal = subtotalConfig.showSubtotal;
                }
                if (currentStyle?.showSubtotal === false) {
                    continue;
                }
            }

            const newPath = [...currentPath];
            newPath[node.level] = node.label || "";

            const isExpandedParent = node.hasChildren && node.isExpanded && node.children && node.children.length > 0;

            let shouldPushRow = true;
            if (rowSubtotalPosition === "Top" && isExpandedParent) {
                // 🌟 CẬP NHẬT: Nếu bộ lọc nâng cao HOẶC tìm kiếm hàng đang hoạt động, ẩn luôn dòng subtotal vị trí Top
                if ((this.advancedFilterScript && this.advancedFilterScript.trim() !== "") || isLocalRowFilteringActive) {
                    shouldPushRow = false;
                } else {
                    const subtotalConfig = parsedJsonConfig?.subtotals?.rowSubtotals || {};
                    let currentStyle = { ...subtotalConfig };
                    if (subtotalConfig.perRowLevel === true && subtotalConfig.levels && matrix?.rows?.levels) {
                        const levelName = matrix.rows.levels[node.level]?.sources?.[0]?.displayName;
                        if (levelName) {
                            const targetKey = Object.keys(subtotalConfig.levels).find(
                                k => k.trim().toLowerCase() === levelName.trim().toLowerCase()
                            );
                            if (targetKey && subtotalConfig.levels[targetKey]) {
                                currentStyle = { ...currentStyle, ...subtotalConfig.levels[targetKey] };
                            }
                        }
                    } else {
                        currentStyle.showSubtotal = subtotalConfig.showSubtotal;
                    }
                    if (currentStyle?.showSubtotal === false) {
                        shouldPushRow = false;
                    }
                }
            }

            // SỬA CHÍ MẠNG: Chỉ ẩn dòng cha ở vị trí Bottom nếu ĐANG Ở chế độ Outline (!isCompact). Chế độ Compact bắt buộc phải giữ lại dòng cha để hiện dấu cộng trừ.
            const skipParentRow = (rowSubtotalPosition === "Bottom" && isExpandedParent && !isCompact);

            if (!skipParentRow && shouldPushRow) {
                let matchesFilter = true;
                if (!node.isSubtotal && this.rowFilters && this.rowFilters.size > 0) {
                    for (const [colIdx, filter] of this.rowFilters.entries()) {
                        if (!filter.value && filter.operator !== "Blank" && filter.operator !== "Not blank") continue;

                        const labelAtLevel = newPath[colIdx] || "";
                        const v = labelAtLevel.toLowerCase().trim();
                        const f = filter.value.toLowerCase().trim();

                        let isMatch = false;
                        switch (filter.operator) {
                            case "Contains": isMatch = v.includes(f); break;
                            case "Does not contain": isMatch = !v.includes(f); break;
                            case "Equals": isMatch = v === f; break;
                            case "Does not equal": isMatch = v !== f; break;
                            case "Begins with": isMatch = v.startsWith(f); break;
                            case "Ends with": isMatch = v.endsWith(f); break;
                            case "Blank": isMatch = v === ""; break;
                            case "Not blank": isMatch = v !== ""; break;
                            default: isMatch = true;
                        }
                        if (!isMatch) {
                            matchesFilter = false;
                            break;
                        }
                    }
                }

                if (matchesFilter) {
                    // 🔍 INTERCEPT BIỂU THỨC TRUY VẤN SCRIPT NÂNG CAO CHO TRỤC DỌC (SỬA LỖI ĐỌC DATAPARSER)
                    if (this.advancedFilterScript && this.evaluateAdvancedFilter && dataParser) {
                        const rowSources = matrix?.rows?.levels || [];
                        let isRowValidWithAnyColumn = false;

                        const rowContext: { [key: string]: string } = {};
                        rowSources.forEach((src: any, idx: number) => {
                            const dimName = src?.sources?.[0]?.displayName;
                            if (dimName) {
                                rowContext[dimName] = newPath[idx] || "";
                            }
                        });

                        const activeLeaves = dataParser.columnLeafNodes || [];
                        const colSources = matrix?.columns?.levels || [];

                        if (activeLeaves.length === 0) {
                            if (this.evaluateAdvancedFilter(rowContext)) {
                                isRowValidWithAnyColumn = true;
                            }
                        } else {
                            for (const leaf of activeLeaves) {
                                const leafPath = (leaf as any).path || [];
                                const combinedContext = { ...rowContext };

                                colSources.forEach((cSrc: any, cIdx: number) => {
                                    const cDimName = cSrc?.sources?.[0]?.displayName;
                                    if (cDimName) {
                                        combinedContext[cDimName] = leafPath[cIdx] || "";
                                    }
                                });

                                if (this.evaluateAdvancedFilter(combinedContext)) {
                                    isRowValidWithAnyColumn = true;
                                    break;
                                }
                            }
                        }

                        if (!isRowValidWithAnyColumn) {
                            matchesFilter = false;
                        }
                    }
                }

                if (matchesFilter) {
                    result.push({
                        node: node,
                        pathLabels: newPath
                    });
                }
            }

            if (node.isExpanded && node.children && node.children.length > 0) {
                // SỬA: Đẩy tiếp tham số isCompact xuống luồng đệ quy sâu hạ nguồn
                result = result.concat(this.flattenVisibleRows(node.children, newPath, rowSubtotalPosition, parsedJsonConfig, matrix, dataParser, isCompact));
            }
        }
        return result;
    }

    private applyAdvancedGridAndBorders(table: HTMLElement, formattingSettings: VisualFormattingSettingsModel) {
        const grid = formattingSettings.gridCard;
        const bTop = !!grid?.borderTop?.value;
        const bBottom = !!grid?.borderBottom?.value;
        const bLeft = !!grid?.borderLeft?.value;
        const bRight = !!grid?.borderRight?.value;
        const bColor = grid?.borderColor?.value?.value || "#1e293b";
        const bWidth = grid?.borderWidth?.value !== undefined ? `${grid.borderWidth.value}px` : "1px";

        table.style.borderTop = bTop ? `${bWidth} solid ${bColor}` : "none";
        table.style.borderBottom = bBottom ? `${bWidth} solid ${bColor}` : "none";
        table.style.borderLeft = bLeft ? `${bWidth} solid ${bColor}` : "none";
        table.style.borderRight = bRight ? `${bWidth} solid ${bColor}` : "none";
    }

    private getSafeAlignment(alignmentProperty: any, defaultAlign: string): string {
        const val = alignmentProperty?.value;
        const finalVal = (typeof val === "object" && val ? (val as any).value : val) ?? alignmentProperty ?? defaultAlign;
        return String(finalVal).toLowerCase();
    }

    private applyFontStyles(el: HTMLElement, card: any) {
        if (!card) return;
        const font = card.fontControl ? card.fontControl : card;
        if (font.fontFamily?.value) el.style.fontFamily = font.fontFamily.value;
        if (font.fontSize?.value) el.style.fontSize = font.fontSize.value + "pt";
        el.style.fontWeight = font.bold?.value ? "bold" : "normal";
        el.style.fontStyle = font.italic?.value ? "italic" : "normal";
        el.style.textDecoration = font.underline?.value ? "underline" : "none";
    }

    private applyDynamicJsonFontOverrides(el: HTMLElement, style: any) {
        if (!style) return;
        // 🚀 NÂNG CẤP TOÀN DIỆN PHẦN 3: Đầy đủ tất cả config phông chữ, màu sắc, xuống dòng và căn lề bọc important
        if (style.fontFamily) el.style.setProperty("font-family", style.fontFamily, "important");
        if (style.fontSize) el.style.setProperty("font-size", (typeof style.fontSize === 'number' ? style.fontSize + "pt" : style.fontSize), "important");
        if (style.bold !== undefined) el.style.setProperty("font-weight", style.bold ? "bold" : "normal", "important");
        if (style.italic !== undefined) el.style.setProperty("font-style", style.italic ? "italic" : "normal", "important");
        if (style.underline !== undefined) el.style.setProperty("text-decoration", style.underline ? "underline" : "none", "important");

        // Bổ sung màu chữ, màu nền, textWrap xuống dòng và hướng căn lề lồng thẳng vào hàm lõi
        if (style.textColor) el.style.setProperty("color", style.textColor, "important");
        if (style.backgroundColor) el.style.setProperty("background-color", style.backgroundColor, "important");
        if (style.textWrap !== undefined) el.style.setProperty("white-space", style.textWrap ? "normal" : "nowrap", "important");
        if (style.alignment) el.style.setProperty("text-align", style.alignment.toLowerCase(), "important");
    }

    private interpolateColor(color1: string, color2: string, factor: number): string {
        const c1 = this.parseHex(color1);
        const c2 = this.parseHex(color2);
        const r = Math.round(c1.r + factor * (c2.r - c1.r));
        const g = Math.round(c1.g + factor * (c2.g - c1.g));
        const b = Math.round(c1.b + factor * (c2.b - c1.b));
        return `#${((1 << 24) + (r << 16) + (g << 8) + b).toString(16).slice(1)}`;
    }

    private parseHex(hex: string) {
        hex = hex.replace("#", "");
        if (hex.length === 3) hex = hex.split("").map(s => s + s).join("");
        const num = parseInt(hex, 16);
        return { r: (num >> 16) & 255, g: (num >> 8) & 255, b: num & 255 };
    }

    private applyConditionalFormatting(el: HTMLElement, value: number | null, cfConfig: any, colMin: number, colMax: number) {
        if (value === null || value === undefined || !cfConfig || !cfConfig.type) return;

        if (cfConfig.type === "rules" && Array.isArray(cfConfig.rules)) {
            for (const rule of cfConfig.rules) {
                let match = false;
                const rVal = rule.value;
                switch (rule.operator) {
                    case "<": match = value < rVal; break;
                    case ">": match = value > rVal; break;
                    case "<=": match = value <= rVal; break;
                    case ">=": match = value >= rVal; break;
                    case "==": match = value == rVal; break;
                }
                if (match) {
                    if (rule.backgroundColor) el.style.backgroundColor = rule.backgroundColor;
                    if (rule.textColor) el.style.color = rule.textColor;
                    break;
                }
            }
        }

        if (cfConfig.type === "gradient" && colMax !== colMin) {
            const minColor = cfConfig.minColor || "#ffffff";
            const maxColor = cfConfig.maxColor || "#2563eb";
            const factor = Math.max(0, Math.min(1, (value - colMin) / (colMax - colMin)));
            el.style.backgroundColor = this.interpolateColor(minColor, maxColor, factor);
        }
    }

    public renderHeader(
        matrix: DataViewMatrix,
        formattingSettings: VisualFormattingSettingsModel,
        viewLevel: number,
        allNodeMap: Map<string, TreeNode>,
        dataParser: DataParser,
        sortQueue?: SortRule[],
        parsedJsonConfig?: any // ← Tiêm thêm biến nhận dữ liệu JSON
    ): void {
        // Ghi nhớ ô nhập liệu nào đang được focus trước khi xóa DOM Header
        let activeFilterIdx: number = -1;
        let cursorPosition: number = 0;
        if (document.activeElement && document.activeElement.tagName === "INPUT") {
            const activeInp = document.activeElement as HTMLInputElement;
            if (activeInp.dataset && activeInp.dataset.filterIdx !== undefined) {
                activeFilterIdx = parseInt(activeInp.dataset.filterIdx);
                cursorPosition = activeInp.selectionStart || 0;
            }
        }

        while (this.theadEl.firstChild) this.theadEl.removeChild(this.theadEl.firstChild);
        if (!matrix) return;

        const hStyle = formattingSettings.columnHeadersCard;
        const grid = formattingSettings.gridCard;
        const rStyle = formattingSettings.rowHeadersCard;
        const rowSources = matrix.rows?.levels || [];
        const totalRowLevels = rowSources.length || 1;
        const valueSources = matrix.valueSources || [];

        const layoutVal: any = formattingSettings.layoutCard?.matrixLayout?.value;
        const isCompact = layoutVal === "Compact" || layoutVal?.value === "Compact";

        const hGridEnabled = !!grid?.horizontalGridLines?.value;
        const hGridColor = grid?.horizontalGridLinesColor?.value?.value || "#e2e8f0";
        const hGridWidth = grid?.horizontalGridLinesWidth?.value !== undefined ? `${grid.horizontalGridLinesWidth.value}px` : "1px";

        const vGridEnabled = !!grid?.verticalGridLines?.value;
        const vGridColor = grid?.verticalGridLinesColor?.value?.value || "#e2e8f0";
        const vGridWidth = grid?.verticalGridLinesWidth?.value !== undefined ? `${grid.verticalGridLinesWidth.value}px` : "1px";

        const paddingVal = grid?.rowPadding?.value !== undefined ? `${grid.rowPadding.value}px` : "4px";

        const applyGridStyles = (el: HTMLElement) => {
            el.style.paddingTop = paddingVal;
            el.style.paddingBottom = paddingVal;
            el.style.height = "auto";
            el.style.lineHeight = "normal";

            // 🔥 TÁCH TẦNG LƯỚI: Dùng hiệu ứng đổ bóng nội bộ (inset shadow) thay thế border chống trùng lấp khi scroll
            const shadows: string[] = [];
            if (hGridEnabled) shadows.push(`inset 0 -${hGridWidth} 0 0 ${hGridColor}`);
            if (vGridEnabled) shadows.push(`inset -${vGridWidth} 0 0 0 ${vGridColor}`);

            el.style.boxShadow = shadows.length > 0 ? shadows.join(", ") : "none";
            el.style.border = "none"; // Xóa bỏ viền truyền thống
        };

        const tableEl = this.target.querySelector(".pm-table") as HTMLElement;
        if (tableEl) this.applyAdvancedGridAndBorders(tableEl, formattingSettings);

        const colSources = matrix.columns?.levels || [];
        const totalColDims = colSources.filter(l => !l.sources.some(s => s.isMeasure || (s.roles && s.roles["Values"]))).length;

        const allLeaves = dataParser.columnLeafNodes || [];
        const leaves = allLeaves.filter(leaf => {
            const p = (leaf as any).path || [];
            const isColTotal = p.includes("Total");

            // 🌟 THÊM MỚI: Triệt tiêu ẩn toàn bộ các cột tổng (Subtotal & Grand Total) khỏi Header khi đang filter nâng cao
            if (isColTotal && this.advancedFilterScript && this.advancedFilterScript.trim() !== "") {
                return false;
            }

            // 🚀 Lọc ẩn cột tổng phụ từ cấu hình JSON
            const isColSubtotal = isColTotal && p[0] !== "Total";
            if (isColSubtotal && parsedJsonConfig?.subtotals?.columnSubtotals?.showSubtotal === false) {
                return false;
            }

            // 🚀 Lọc ẩn cột tổng lớn (Column Grand Total) từ cấu hình JSON
            const isColGrandTotal = isColTotal && (p[0] === "Total" || p[0] === "Grand Total");
            if (isColGrandTotal && parsedJsonConfig?.grandTotals?.columnGrandTotal?.showGrandTotal === false) {
                return false;
            }

            for (let r = 0; r < p.length - 1; r++) {
                const parentKey = p.slice(0, r + 1).join("|");
                if (this.collapsedColKeys && this.collapsedColKeys.has(parentKey)) {
                    if (p[r + 1] !== "Total") return false;
                }
            }

            // 🔍 INTERCEPT BỘ LỌC BIỂU THỨC NÂNG CAO (DAX/SQL STYLE) CHO TRỤC NGANG
            if (this.advancedFilterScript && this.evaluateAdvancedFilter) {
                const colSources = matrix?.columns?.levels || [];
                const colContext: { [key: string]: string } = {};
                colSources.forEach((cSrc: any, cIdx: number) => {
                    const cDimName = cSrc?.sources?.[0]?.displayName;
                    if (cDimName) colContext[cDimName] = p[cIdx] || "";
                });

                let isColValidWithAnyRow = false;

                // Khôi phục các biến cục bộ an toàn dựa trên tham số allNodeMap đầu vào của hàm renderHeader
                const extractedRoots = Array.from(allNodeMap.values()).filter(n => n.level === 0);
                const subtotalConfigLocal = parsedJsonConfig?.subtotals?.rowSubtotals || {};
                const rawPosLocal = subtotalConfigLocal?.position?.toLowerCase();
                const rowSubtotalPositionLocal: string = rawPosLocal === "top" ? "Top" : (rawPosLocal === "bottom" ? "Bottom" : "Top");

                // SỬA: Truyền thêm cờ hiệu isCompact vào cuối lệnh gọi
                const visibleRows = this.flattenVisibleRows(extractedRoots, [], rowSubtotalPositionLocal, parsedJsonConfig, matrix, dataParser, isCompact);
                const rowSources = matrix?.rows?.levels || [];

                if (visibleRows.length === 0) {
                    if (this.evaluateAdvancedFilter(colContext)) isColValidWithAnyRow = true;
                } else {
                    for (const rRow of visibleRows) {
                        if (rRow.node.isSubtotal) continue;
                        const combinedContext = { ...colContext };
                        rowSources.forEach((rSrc: any, rIdx: number) => {
                            const rDimName = rSrc?.sources?.[0]?.displayName;
                            if (rDimName) combinedContext[rDimName] = rRow.pathLabels[rIdx] || "";
                        });

                        if (this.evaluateAdvancedFilter(combinedContext)) {
                            // CỘNG THÊM KIỂM TRA: Ô giao điểm cụ thể này bắt buộc phải có dữ liệu thực tế!
                            if (rRow.node.displayValues[leaf.index] !== null && rRow.node.displayValues[leaf.index] !== undefined) {
                                isColValidWithAnyRow = true;
                                break;
                            }
                        }
                    }
                }

                if (!isColValidWithAnyRow) return false; // Triệt tiêu ẩn dải dọc cột
            }

            return true;
        });

        // 🚀 ĐỒNG BỘ TRỤC NGANG: Thu gọn cột Dimension ngang khi xoay trục dọc
        const switchValuesToRows = !!formattingSettings?.valuesCard?.switchValuesToRows?.value;
        let displayCols = leaves;
        if (switchValuesToRows) {
            const seenPaths = new Set<string>();
            displayCols = [];
            leaves.forEach(leaf => {
                const p = (leaf as any).path || [];
                // Chỉ giữ lại các tầng tương ứng với Dimension cột thực tế, loại bỏ tên measure ở cuối path
                const cleanPath = p.slice(0, totalColDims);
                const pathKey = cleanPath.join("|");
                if (!seenPaths.has(pathKey)) {
                    seenPaths.add(pathKey);
                    // Tạo bản sao shallow để cập nhật lại path sạch cho các tầng vẽ tiêu đề phía sau
                    displayCols.push({ ...leaf, path: cleanPath } as any);
                }
            });
        }

        let maxColLevels = 0;
        displayCols.forEach(leaf => {
            const p = (leaf as any).path;
            if (p && p.length > maxColLevels) maxColLevels = p.length;
        });

        // 🎯 VÁ LỖI DUPLICATE 2 DÒNG MEASURE: Khi hiển thị ngang, hạ maxColLevels xuống 1 đơn vị
        // vì tên Measure ở cuối path sẽ được vẽ riêng biệt bởi khối lệnh !switchValuesToRows ở dưới
        if (!switchValuesToRows && maxColLevels > 0) {
            maxColLevels--;
        }

        const headerRows: HTMLTableRowElement[] = [];
        // Đảm bảo tạo ít nhất 1 hàng tiêu đề góc (Row Corners) ngay cả khi không có Dimension cột (maxColLevels = 0)
        const loopMaxRows = Math.max(1, switchValuesToRows ? maxColLevels : maxColLevels + 1);
        for (let r = 0; r < loopMaxRows; r++) {
            headerRows.push(document.createElement("tr"));
        }

        const baseRowHeaderCols = isCompact ? 1 : totalRowLevels;
        const totalRowHeaderCols = baseRowHeaderCols + (switchValuesToRows ? 1 : 0);

        const tableElement = this.target.querySelector(".pm-table") as HTMLTableElement;
        const dataColsCount = switchValuesToRows ? displayCols.length : leaves.length;
        const totalColumnsCount = totalRowHeaderCols + dataColsCount;

        if (tableElement) {
            if (this.isAutoResize) {
                tableElement.style.setProperty("table-layout", "auto", "important");
                tableElement.style.setProperty("width", "max-content", "important");
                tableElement.style.setProperty("min-width", "max-content", "important");

                // 🧠 NÂNG CẤP CHÍ MẠNG: Bộ đo đạc ký tự trần độc lập chỉ đếm dòng thường, loại bỏ Subtotal và Grand Total
                this.columnWidths = Array(totalColumnsCount).fill(0);
                const canvas = document.createElement("canvas");
                const ctx = canvas.getContext("2d");

                const rowFontOpts = formattingSettings.rowHeadersCard?.fontControl;
                const rowFontSize = rowFontOpts?.fontSize?.value || 10;
                const rowFontFamily = rowFontOpts?.fontFamily?.value || "Segoe UI";
                const isRowBold = !!rowFontOpts?.bold?.value;

                // BỔ SUNG: Khai báo hằng số steppedIndent lấy từ Format Pane để phục vụ engine đo chữ
                const steppedIndent = formattingSettings.rowHeadersCard?.steppedIndent?.value ?? 10;

                const headerFontOpts = formattingSettings.columnHeadersCard?.fontControl;
                const headerFontSize = headerFontOpts?.fontSize?.value || 10;
                const headerFontFamily = headerFontOpts?.fontFamily?.value || "Segoe UI";
                const isHeaderBold = !!headerFontOpts?.bold?.value;

                const extractedRoots = Array.from(allNodeMap.values()).filter(n => n.level === 0);
                const subtotalConfigLocal = parsedJsonConfig?.subtotals?.rowSubtotals || {};
                const rawPosLocal = subtotalConfigLocal?.position?.toLowerCase();
                const rowSubtotalPositionLocal: string = rawPosLocal === "top" ? "Top" : (rawPosLocal === "bottom" ? "Bottom" : "Top");
                const visibleRows = this.flattenVisibleRows(extractedRoots, [], rowSubtotalPositionLocal, parsedJsonConfig, matrix, dataParser, isCompact);

                for (let i = 0; i < totalRowHeaderCols; i++) {
                    let maxWidth = 50; // Kích thước min-width an toàn bảo vệ ô nhập Filter không bị sập
                    if (ctx) {
                        ctx.font = `${isHeaderBold ? "bold " : ""}${headerFontSize}pt "${headerFontFamily}"`;
                        let titleText = (i < baseRowHeaderCols) ? (isCompact ? "Row Headers" : (rowSources[i]?.sources?.[0]?.displayName || `Dimension ${i + 1}`)) : "Values";
                        if (sortQueue && sortQueue.some(k => k.type === "row-dim" && k.index === i)) titleText += " ▲ #1";
                        maxWidth = Math.max(maxWidth, ctx.measureText(titleText).width + 32);
                    }

                    visibleRows.forEach(rRow => {
                        if (rRow.node.isSubtotal) return; // 🌟 LOẠI BỎ HOÀN TOÀN DÒNG TỔNG THEO ĐÚNG Ý BẠN!

                        let cellText = "";
                        let extraWidth = 24; // Padding đệm biên mặc định cho ô

                        if (isCompact) {
                            if (i === 0) {
                                cellText = rRow.node.label || "";
                                extraWidth += rRow.node.level * steppedIndent;
                                if (rRow.node.hasChildren && rStyle?.iconsEnabled?.value !== false) extraWidth += 20;
                            }
                        } else {
                            if (i < totalRowHeaderCols - 1) {
                                cellText = rRow.pathLabels[i] || "";
                                if (rRow.node.level === i && rRow.node.hasChildren && rStyle?.iconsEnabled?.value !== false) extraWidth += 20;
                            } else {
                                valueSources.forEach(vSrc => {
                                    if (vSrc && ctx) maxWidth = Math.max(maxWidth, ctx.measureText(vSrc.displayName).width + 32);
                                });
                            }
                        }

                        if (ctx && cellText) {
                            let levelStyle = null;
                            const currentDimLevel = isCompact ? rRow.node.level : i;
                            if (currentDimLevel < rowSources.length && rowSources[currentDimLevel]?.sources?.[0]?.displayName) {
                                const rowDimName = rowSources[currentDimLevel].sources[0].displayName;
                                const rowHeaderConfig = parsedJsonConfig?.headers?.rowHeaders || {};
                                if (rowHeaderConfig.levels) {
                                    const targetKey = Object.keys(rowHeaderConfig.levels).find(k => k.trim().toLowerCase() === rowDimName.trim().toLowerCase());
                                    if (targetKey) levelStyle = rowHeaderConfig.levels[targetKey];
                                }
                            }
                            if (levelStyle) {
                                const fSize = levelStyle.fontSize || rowFontSize;
                                const fFamily = levelStyle.fontFamily || rowFontFamily;
                                const fBold = levelStyle.bold !== undefined ? levelStyle.bold : isRowBold;
                                ctx.font = `${fBold ? "bold " : ""}${fSize}pt "${fFamily}"`;
                            } else {
                                ctx.font = `${isRowBold ? "bold " : ""}${rowFontSize}pt "${rowFontFamily}"`;
                            }
                            maxWidth = Math.max(maxWidth, ctx.measureText(cellText).width + extraWidth);
                        }
                    });
                    this.columnWidths[i] = Math.ceil(maxWidth);
                }
            } else {
                const hasValidWidths = this.columnWidths.length > 0 && this.columnWidths.every(w => w > 0);
                tableElement.style.tableLayout = hasValidWidths ? "fixed" : "";
            }
        }

        let colgroupEl = tableElement.querySelector("colgroup") as HTMLElement;
        if (!colgroupEl) {
            colgroupEl = document.createElement("colgroup");
            tableElement.insertBefore(colgroupEl, this.theadEl);
        }
        while (colgroupEl.firstChild) colgroupEl.removeChild(colgroupEl.firstChild);

        for (let c = 0; c < totalColumnsCount; c++) {
            const colEl = document.createElement("col");
            if ((this.isAutoResize && c < totalRowHeaderCols && this.columnWidths[c] > 0) || (!this.isAutoResize && this.columnWidths[c] > 0)) {
                colEl.style.width = `${this.columnWidths[c]}px`;
                colEl.style.minWidth = `${this.columnWidths[c]}px`;
                colEl.style.maxWidth = `${this.columnWidths[c]}px`;
            }
            colgroupEl.appendChild(colEl);
        }

        for (let i = 0; i < totalRowHeaderCols; i++) {
            const th = document.createElement("th");
            th.className = "pm-col-header pm-row-corner";
            th.style.setProperty("position", "sticky", "important");
            th.style.setProperty("left", "0px", "important"); // Khởi tạo mốc tọa độ liên kết ban đầu
            th.style.setProperty("vertical-align", "middle", "important");
            th.style.setProperty("cursor", "pointer", "important");
            th.rowSpan = loopMaxRows;

            if (i < baseRowHeaderCols) {
                // 🛑 VÁ LỖI Chặn Sort nhầm cho Row Corner khi đang kéo thả kích thước hoặc vừa nhả chuột
                th.onclick = () => { if (this.isResizing) return; if (this.onSort) this.onSort("row-dim", i); };
                let sortSuffix = "";
                if (sortQueue) {
                    const qIdx = sortQueue.findIndex(k => k.type === "row-dim" && k.index === i);
                    if (qIdx > -1) {
                        const foundRule = sortQueue[qIdx];
                        sortSuffix = ` ${foundRule.direction === "asc" ? "▲" : "▼"} #${qIdx + 1}`;
                    }
                }
                const dimName = rowSources[i]?.sources?.[0]?.displayName || `Dimension ${i + 1}`;
                if (isCompact) {
                    th.textContent = "Row Headers" + sortSuffix;
                } else {
                    th.textContent = dimName + sortSuffix;
                }
            } else {
                // Tiêu đề cột phụ hiển thị tên Measure xếp đứng
                th.textContent = "Values";
            }

            applyGridStyles(th);
            th.style.textAlign = this.getSafeAlignment(hStyle?.titleAlignment, "left");
            th.style.whiteSpace = hStyle?.textWrap?.value ? "normal" : "nowrap";

            // Khóa cứng chiều rộng ô trần theo phép toán đo chữ độc lập
            if (this.isAutoResize && this.columnWidths[i] > 0) {
                th.style.setProperty("width", `${this.columnWidths[i]}px`, "important");
                th.style.setProperty("min-width", `${this.columnWidths[i]}px`, "important");
                th.style.setProperty("max-width", `${this.columnWidths[i]}px`, "important");
            }

            if (hStyle) {
                this.applyFontStyles(th, hStyle);
                if (hStyle.fontColor?.value?.value) th.style.color = hStyle.fontColor.value.value;
                if (hStyle.backgroundColor?.value?.value) th.style.backgroundColor = hStyle.backgroundColor.value.value;
            }

            // 🚀 OVERRIDE TỪ JSON WORKSPACE CHO ROW CORNER TITLES (PHẦN 3) - CHUYỂN XUỐNG DƯỚI ĐỂ KHÔNG BỊ HSTYLE ĐÈ LÊN
            if (i < baseRowHeaderCols) {
                const dimName = rowSources[i]?.sources?.[0]?.displayName || `Dimension ${i + 1}`;

                // 🔥 ĐỒNG BỘ THEO Ý TƯỞNG MỚI: Ưu tiên rowCorners riêng biệt, nếu không khai báo sẽ tự động đồng bộ theo columnHeaders tổng thể của trần Header
                const rowCornersConfig = parsedJsonConfig?.headers?.rowCorners || {};
                const colHeadersConfig = parsedJsonConfig?.headers?.columnHeaders || {};
                let cornerStyle = null;

                // Cấp 1: Kiểm tra cấu hình chi tiết từng trường level trong rowCorners
                if (!isCompact && dimName && rowCornersConfig.levels) {
                    const targetKey = Object.keys(rowCornersConfig.levels).find(
                        k => k.trim().toLowerCase() === dimName.trim().toLowerCase()
                    );
                    if (targetKey) cornerStyle = rowCornersConfig.levels[targetKey];
                }
                // Cấp 2: Kiểm tra cấu hình chung của rowCorners
                if (!cornerStyle && Object.keys(rowCornersConfig).length > 0 && rowCornersConfig !== colHeadersConfig) {
                    cornerStyle = rowCornersConfig;
                }
                // Cấp 3: Kiểm tra cấu hình chi tiết từng trường level trong columnHeaders
                if (!cornerStyle && !isCompact && dimName && colHeadersConfig.levels) {
                    const targetKey = Object.keys(colHeadersConfig.levels).find(
                        k => k.trim().toLowerCase() === dimName.trim().toLowerCase()
                    );
                    if (targetKey) cornerStyle = colHeadersConfig.levels[targetKey];
                }
                // Cấp 4: Fallback cuối cùng về columnHeaders chung để giữ tính đồng bộ thiết kế
                if (!cornerStyle) {
                    cornerStyle = colHeadersConfig;
                }

                if (cornerStyle && Object.keys(cornerStyle).length > 0) {
                    this.applyDynamicJsonFontOverrides(th, cornerStyle);
                }
            }
            // Kích hoạt resizer tại biên cho ô góc hàng
            this.addColResizer(th, i, colgroupEl);
            headerRows[0].appendChild(th);
        }

        for (let r = 0; r < maxColLevels; r++) {
            let currentLabel = "";
            let currentTh: HTMLTableHeaderCellElement | null = null;
            let currentSpan = 0;

            displayCols.forEach((leaf, leafIdx) => {
                const p = (leaf as any).path || [];

                // 🚀 CẬP NHẬT: Thay vì return (bỏ qua), ta xác định xem ô hiện tại có nằm ở tầng dưới của ô Tổng hay không
                let isBelowTotal = false;
                for (let k = 0; k < r; k++) {
                    if (p[k] === "Total") {
                        isBelowTotal = true;
                        break;
                    }
                }

                let rawLabel = p[r] !== undefined && p[r] !== null ? String(p[r]) : "";
                // Nếu nằm dưới ô tổng, xóa sạch chữ rác để tránh trùng lặp giá trị danh mục
                let label = isBelowTotal ? "" : rawLabel;
                const isTotalCell = (rawLabel === "Total");

                // Đổi tên nhãn subtotalLabel động cho Header của Cột
                if (label === "Total") {
                    const isColGrandTotal = p[0] === "Total";
                    if (isColGrandTotal) {
                        label = parsedJsonConfig?.grandTotals?.columnGrandTotal?.subtotalLabel || parsedJsonConfig?.grandTotals?.rowGrandTotal?.subtotalLabel || "Grand Total";
                    } else {
                        label = parsedJsonConfig?.subtotals?.columnSubtotals?.subtotalLabel || "Total";
                    }
                }

                let canMerge = false;
                if (currentTh && label === currentLabel) {
                    let parentMatch = true;
                    const prevLeaf = displayCols[leafIdx - 1];
                    if (prevLeaf) {
                        const prevP = (prevLeaf as any).path || [];
                        for (let k = 0; k < r; k++) {
                            if (p[k] !== prevP[k]) { parentMatch = false; break; }
                        }
                    }
                    if (parentMatch) canMerge = true;
                }

                // 🚀 KHÔI PHỤC: Để trống luồng tự nhiên, các measure chung nhóm tổng sẽ tự động gộp ngang (colSpan) chuẩn xác
                if (canMerge && currentTh) {
                    currentSpan++;
                    currentTh.colSpan = currentSpan;
                    // Cập nhật lại chỉ số cột đích xa nhất thuộc phạm vi gộp ô
                    const currentDataColIdx = totalRowHeaderCols + leafIdx;
                    currentTh.dataset.colIdx = currentDataColIdx.toString();
                } else {
                    const th = document.createElement("th");
                    th.className = "pm-col-header pm-col-dim-value";

                    // 🌟 BỎ ROWSPAN BIÊN DỌC: Ép rowSpan về 1 để ô Tổng không đè lên hàng measure/category cấp dưới
                    if (isTotalCell) {
                        th.rowSpan = 1;
                        th.classList.add("pm-col-total-header"); // Đóng dấu nhận diện ô tổng cột chuyên dụng
                        th.style.setProperty("vertical-align", "middle", "important"); // Căn giữa chữ cho đồng bộ layout phẳng
                    }

                    const currentDataColIdx = totalRowHeaderCols + leafIdx;
                    th.dataset.colIdx = currentDataColIdx.toString();
                    // Khởi tạo thanh kéo kích thước cho nhóm danh mục cột
                    this.addColResizer(th, currentDataColIdx, colgroupEl);
                    th.style.textAlign = isTotalCell ? "left" : this.getSafeAlignment(hStyle?.headerAlignment, "right");
                    th.style.whiteSpace = hStyle?.textWrap?.value ? "normal" : "nowrap";

                    const contentWrap = document.createElement("div");
                    contentWrap.style.display = "inline-flex";
                    contentWrap.style.alignItems = isTotalCell ? "flex-start" : "center"; // Nếu là ô tổng, ép flex dồn lên trên cùng
                    contentWrap.style.justifyContent = isTotalCell ? "flex-start" : (th.style.textAlign === "center" ? "center" : (th.style.textAlign === "left" ? "flex-start" : "flex-end"));
                    contentWrap.style.width = "100%";
                    contentWrap.style.height = "100%";

                    const colKey = p.slice(0, r + 1).join("|");
                    const hasColChildren = r < totalColDims - 1 && p[r] !== "Total" && p[r] !== "Grand Total" && p[r] !== "";

                    // 🌟 KHỞI TẠO NATIVE: Tạo sẵn hộp ghim ngay từ tầng lõi để trình duyệt không bị reflow về sau
                    const stickyTextBox = document.createElement("div");
                    stickyTextBox.className = "pm-sticky-col-text";
                    stickyTextBox.style.display = "inline-flex";
                    stickyTextBox.style.alignItems = "center";
                    stickyTextBox.style.width = "max-content";

                    // 🎯 ĐÃ XOÁ BỎ hoàn toàn khối tạo nút bấm exp (+/-) ở Column Headers.
                    // Việc này giúp giao diện trần ma trận thoáng đãng, đồng bộ Native và không bao giờ gây lỗi kẹt lớp với scrolling.

                    const textSpan = document.createElement("span");
                    textSpan.textContent = label === "" ? "" : label;
                    stickyTextBox.appendChild(textSpan); // Đẩy trực tiếp vào hộp ghim

                    contentWrap.appendChild(stickyTextBox);
                    th.appendChild(contentWrap);

                    if (hStyle) {
                        this.applyFontStyles(th, hStyle);
                        if (hStyle.fontColor?.value?.value) th.style.color = hStyle.fontColor.value.value;
                        if (hStyle.backgroundColor?.value?.value) th.style.backgroundColor = hStyle.backgroundColor.value.value;
                    }

                    // 🚀 SỬA LỖI: Xác nhận trạng thái ô Tổng nếu chính cấp độ hiện tại là "Total" HOẶC nằm phía dưới ô Tổng
                    const isCurrentCellColTotal = (p[r] === "Total") || isBelowTotal;

                    if (!isCurrentCellColTotal) {
                        // 🟢 CỘT THƯỜNG: Chỉ áp dụng cấu hình phần 3 (columnHeaders) cho các cột Dimension danh mục thông thường
                        const colDimName = colSources[r]?.sources?.[0]?.displayName;
                        const colHeaderConfig = parsedJsonConfig?.headers?.columnHeaders || {};
                        let colHeaderStyle = null;
                        if (colDimName && colHeaderConfig.levels) {
                            const targetKey = Object.keys(colHeaderConfig.levels).find(
                                k => k.trim().toLowerCase() === colDimName.trim().toLowerCase()
                            );
                            if (targetKey) colHeaderStyle = colHeaderConfig.levels[targetKey];
                        }
                        if (!colHeaderStyle) {
                            colHeaderStyle = colHeaderConfig;
                        }
                        if (colHeaderStyle && Object.keys(colHeaderStyle).length > 0) {
                            this.applyDynamicJsonFontOverrides(th, colHeaderStyle);
                        }
                    } else {
                        // 🛑 CỘT TỔNG: Nếu là cột Tổng (Subtotal/Grand Total), TUYỆT ĐỐI không cho phần 3 (columnHeaders) can thiệp vào
                        const isCellColGrandTotal = p[0] === "Total" || p[0] === "Grand Total";
                        let colTotalHeaderStyle: any = null;

                        if (isCellColGrandTotal) {
                            colTotalHeaderStyle = parsedJsonConfig?.grandTotals?.columnGrandTotal || parsedJsonConfig?.grandTotals?.rowGrandTotal;
                        } else {
                            colTotalHeaderStyle = parsedJsonConfig?.subtotals?.columnSubtotals;
                        }

                        // 🔥 ĐỒNG BỘ KHỐI MÀU: Áp dụng màu chữ và màu nền của Subtotal Header vô điều kiện cho cả các ô trống hàng dưới
                        if (colTotalHeaderStyle) {
                            const activeLabelStyle = colTotalHeaderStyle.labelStyle || colTotalHeaderStyle;

                            this.applyDynamicJsonFontOverrides(th, activeLabelStyle);
                            if (activeLabelStyle.textColor) th.style.setProperty("color", activeLabelStyle.textColor, "important");
                            if (activeLabelStyle.backgroundColor) th.style.setProperty("background-color", activeLabelStyle.backgroundColor, "important");
                            if (activeLabelStyle.alignment) th.style.setProperty("text-align", activeLabelStyle.alignment.toLowerCase(), "important");
                        }
                    }

                    // Ô tiêu đề cột tổng sẽ tự động quy về gốc 100% theo đúng thiết lập từ Power BI Formatting Pane (hStyle), sạch sẽ và nhất quán.
                    // Bước 3: Tự động căn lề hướng nội dung theo chỉ định text-align thực tế cuối cùng của thẻ th
                    const finalAlign = th.style.textAlign || "right";
                    contentWrap.style.setProperty("justify-content", finalAlign === "center" ? "center" : (finalAlign === "left" ? "flex-start" : "flex-end"), "important");
                    applyGridStyles(th);

                    // 🎨 ĐỔI MÀU GRIDLINE NGANG CHO Ô COL TOTAL HEADER TRÙNG VỚI MÀU NỀN (TẠO HIỆU ỨNG MERGE)
                    // Cải tiến: Loại trừ tầng dữ liệu cuối cùng tiếp giáp với tên Measure (!(r === maxColLevels - 1 && !switchValuesToRows))
                    // và sử dụng getPropertyValue để lấy chính xác mã màu đã ép ghi đè từ JSON Workspace.
                    if (isCurrentCellColTotal && !(r === maxColLevels - 1 && !switchValuesToRows)) {
                        let currentBg = th.style.getPropertyValue("background-color") || th.style.backgroundColor;
                        if (!currentBg || currentBg.trim() === "") {
                            currentBg = (hStyle?.backgroundColor?.value?.value) || "#f8fafc";
                        }
                        const shadows: string[] = [];
                        if (hGridEnabled) shadows.push(`inset 0 -${hGridWidth} 0 0 ${currentBg}`);
                        if (vGridEnabled) shadows.push(`inset -${vGridWidth} 0 0 0 ${vGridColor}`);
                        th.style.setProperty("box-shadow", shadows.length > 0 ? shadows.join(", ") : "none", "important");

                        // 🚀 GIẢI PHÁP TRIỆT TIÊU LỖI LAYER DƯỚI: Ép thêm biên border-bottom vật lý cứng 
                        // đồng màu nền để làm tấm màng che chắn, đè bẹp hoàn toàn các đường lưới ẩn của hàng tr bên dưới hiện lên.
                        th.style.setProperty("border-bottom", `${hGridWidth} solid ${currentBg}`, "important");
                    }

                    headerRows[r].appendChild(th);
                    currentTh = th;
                    currentLabel = label;
                    currentSpan = 1;
                    th.colSpan = currentSpan;
                }
            });
        }

        // 🌟 SỬA LỖI CHỒNG CHÉO HÌNH 3: Bù thêm ô tiêu đề placeholder để giữ cân bằng lưới Grid khi không có cột Dimension
        if (maxColLevels === 0 && switchValuesToRows) {
            displayCols.forEach((leaf, leafIdx) => {
                const th = document.createElement("th");
                th.className = "pm-col-header pm-col-dim-placeholder";
                const currentDataColIdx = totalRowHeaderCols + leafIdx;
                th.dataset.colIdx = currentDataColIdx.toString();

                // Tiêm ký tự khoảng trắng đặc để ngăn ô bị sập chiều cao sub-pixel gây hở khe lưới
                th.textContent = "\u00A0";

                // Thiết lập resizer kéo giãn cột và đồng bộ Grid Lines đầy đủ
                this.addColResizer(th, currentDataColIdx, colgroupEl);
                applyGridStyles(th);

                // Ép một nền đặc opaque (mặc định #f8fafc) để che chặn hoàn toàn chữ tầng dữ liệu khi cuộn lên
                th.style.backgroundColor = hStyle?.backgroundColor?.value?.value || "#f8fafc";

                if (hStyle) {
                    this.applyFontStyles(th, hStyle);
                    if (hStyle.fontColor?.value?.value) th.style.color = hStyle.fontColor.value.value;
                }
                headerRows[0].appendChild(th);
            });
        }

        if (!switchValuesToRows) {
            leaves.forEach((leaf, leafIdx) => {
                const src = valueSources[leaf.valueSourceIndex];
                if (src) {
                    const th = document.createElement("th");
                    th.className = "pm-col-header pm-measure-header";
                    th.style.setProperty("cursor", "pointer", "important");
                    th.style.textAlign = this.getSafeAlignment(hStyle?.headerAlignment, "right");
                    th.style.whiteSpace = hStyle?.textWrap?.value ? "normal" : "nowrap";

                    // 🛠️ PHÂN LOẠI THÔNG MINH: Kiểm tra xem cột được click là Grand Total hay cột chi tiết
                    const p = (leaf as any).path || [];
                    const isTotalCol = p.includes("Total") || p.includes("Grand Total");
                    const sortType = isTotalCol ? "measure-total" : "measure-detail";

                    // Nếu là cột Tổng -> truyền mã vùng valueSourceIndex. Nếu là cột Chi tiết -> truyền tọa độ phẳng leaf.index
                    const sortIndex = isTotalCol ? leaf.valueSourceIndex : leaf.index;

                    th.onclick = () => { if (this.isResizing) return; if (this.onSort) this.onSort(sortType, sortIndex); };

                    let sortSuffix = "";
                    if (sortQueue) {
                        const qIdx = sortQueue.findIndex(k => k.type === sortType && k.index === sortIndex);
                        if (qIdx > -1) {
                            const foundRule = sortQueue[qIdx];
                            sortSuffix = ` ${foundRule.direction === "asc" ? "▲" : "▼"} #${qIdx + 1}`;
                        }
                    }

                    th.textContent = src.displayName + sortSuffix;
                    applyGridStyles(th);

                    if (hStyle) {
                        this.applyFontStyles(th, hStyle);
                        if (hStyle.fontColor?.value?.value) th.style.color = hStyle.fontColor.value.value;
                        if (hStyle.backgroundColor?.value?.value) th.style.backgroundColor = hStyle.backgroundColor.value.value;
                    }

                    // 🚀 OVERRIDE TỪ JSON WORKSPACE CHO MEASURE HEADERS (PHẦN NGANG MỞ RỘNG)
                    const measureHeadersConfig = parsedJsonConfig?.headers?.measureHeaders || {};
                    const globalMeasureHeaderStyle = measureHeadersConfig["*"] || parsedJsonConfig?.headers?.columnHeaders || {};
                    const specificMeasureHeaderStyle = measureHeadersConfig[src.displayName] || {};
                    const finalMeasureHeaderStyle = { ...globalMeasureHeaderStyle, ...specificMeasureHeaderStyle };
                    if (finalMeasureHeaderStyle && Object.keys(finalMeasureHeaderStyle).length > 0) {
                        this.applyDynamicJsonFontOverrides(th, finalMeasureHeaderStyle);
                    }

                    // Kích hoạt tính năng kéo giãn kích thước cho cột Measure
                    const currentDataColIdx = totalRowHeaderCols + leafIdx;
                    this.addColResizer(th, currentDataColIdx, colgroupEl);

                    headerRows[maxColLevels].appendChild(th);
                }
            });
        }

        // 🔍 KHỞI TẠO HÀNG BỘ LỌC CỤC BỘ PHÂN CẤP (FILTER ROW) DƯỚI HEADER
        const filterRow = document.createElement("tr");
        filterRow.className = "pm-filter-row";

        // 1. Tạo các ô nhập liệu tìm kiếm cho phần trục hàng (Row Dimensions)
        for (let i = 0; i < totalRowHeaderCols; i++) {
            const th = document.createElement("th");
            th.className = "pm-col-header pm-row-corner pm-filter-cell";
            th.style.setProperty("position", "sticky", "important");
            th.style.setProperty("left", `var(--pm-sticky-left-${i}, 0px)`, "important");
            th.style.setProperty("z-index", "30", "important");
            th.style.backgroundColor = "#f8fafc";
            applyGridStyles(th);

            if (i < baseRowHeaderCols) {
                const filterContainer = document.createElement("div");
                filterContainer.style.cssText = "display: flex; align-items: center; gap: 4px; padding: 2px 6px; background: #ffffff; border: 1px solid #cbd5e1; border-radius: 4px; width: 100%; box-sizing: border-box;";

                if (!this.rowFilters.has(i)) {
                    this.rowFilters.set(i, { operator: "Contains", value: "" });
                }
                const currentFilter = this.rowFilters.get(i)!;

                // Nút chọn toán tử lọc
                const opBtn = document.createElement("button");
                opBtn.style.cssText = "background: none; border: none; cursor: pointer; padding: 0 2px; font-size: 10pt; color: #475569; display: flex; align-items: center; font-weight: bold;";

                const opIcons: { [key: string]: string } = {
                    "Contains": "⚲", "Does not contain": "⚵", "Equals": "=", "Does not equal": "≠",
                    "Begins with": "[A", "Ends with": "A]", "Blank": "∅", "Not blank": "∃"
                };
                opBtn.textContent = opIcons[currentFilter.operator] || "⚲";

                // Thẻ chứa Menu Dropdown danh sách toán tử điều kiện
                const opMenu = document.createElement("div");
                opMenu.className = "pm-filter-op-menu pm-hidden";
                opMenu.style.cssText = "position: absolute; top: 28px; left: 4px; background: #ffffff; border: 1px solid #cbd5e1; box-shadow: 0 4px 12px rgba(0,0,0,0.1); border-radius: 4px; padding: 4px 0; z-index: 6000; min-width: 140px; text-align: left; font-weight: normal; font-family: 'Segoe UI', system-ui;";

                const operators = ["Contains", "Does not contain", "Equals", "Does not equal", "Begins with", "Ends with", "Blank", "Not blank"];
                operators.forEach(op => {
                    const item = document.createElement("div");
                    item.style.cssText = "padding: 6px 12px; cursor: pointer; font-size: 9pt; color: #334155; transition: background 0.1s;";
                    if (op === currentFilter.operator) item.style.backgroundColor = "#e2e8f0";
                    item.textContent = op;

                    item.onclick = (e) => {
                        e.stopPropagation();
                        currentFilter.operator = op;
                        opBtn.textContent = opIcons[op] || "⚲";
                        opMenu.classList.add("pm-hidden");
                        if (op === "Blank" || op === "Not blank") {
                            inp.value = "";
                            currentFilter.value = "";
                            inp.disabled = true;
                            inp.style.backgroundColor = "#f1f5f9";
                        } else {
                            inp.disabled = false;
                            inp.style.backgroundColor = "#ffffff";
                        }
                        if (this.onFilterChange) this.onFilterChange();
                    };
                    item.onmouseenter = () => item.style.backgroundColor = "#f1f5f9";
                    item.onmouseleave = () => { if (op !== currentFilter.operator) item.style.backgroundColor = ""; };
                    opMenu.appendChild(item);
                });

                opBtn.onclick = (e) => {
                    e.stopPropagation();
                    const isCurrentlyHidden = opMenu.classList.contains("pm-hidden");
                    document.querySelectorAll(".pm-filter-op-menu").forEach((m: any) => m.classList.add("pm-hidden"));
                    if (isCurrentlyHidden) opMenu.classList.remove("pm-hidden");
                };
                th.appendChild(opMenu);

                // Ô nhập chuỗi ký tự tìm kiếm (Text Input)
                // Ô nhập chuỗi ký tự tìm kiếm (Text Input)
                const inp = document.createElement("input");
                inp.type = "text";
                inp.value = currentFilter.value;
                inp.placeholder = "Filter...";
                inp.dataset.filterIdx = i.toString(); // Đóng dấu chỉ số cột phục vụ việc khôi phục focus
                inp.disabled = (currentFilter.operator === "Blank" || currentFilter.operator === "Not blank");
                if (inp.disabled) inp.style.backgroundColor = "#f1f5f9";

                // 🎯 SỬA BUG AUTO SIZE PHÌNH TO: Ép thuộc tính size = 1 để giải phóng kích thước chiếm dụng mặc định của ô input
                // Giúp trình duyệt tính toán kích thước tự động thu gọn, vừa vặn hoàn hảo theo độ dài văn bản thực tế!
                inp.size = 1;

                inp.style.cssText += "flex: 1; border: none; outline: none; font-size: 9pt; color: #0f172a; width: 100%; min-width: 40px; padding: 2px 0; background: transparent;";
                inp.oninput = () => {
                    currentFilter.value = inp.value;
                    if (this.onFilterChange) this.onFilterChange();
                };

                filterContainer.appendChild(opBtn);
                filterContainer.appendChild(inp);
                th.appendChild(filterContainer);

                // Đồng bộ chiều rộng ô Filter tuyệt đối bảo vệ Level cuối
                if (this.isAutoResize && this.columnWidths[i] > 0) {
                    th.style.setProperty("width", `${this.columnWidths[i]}px`, "important");
                    th.style.setProperty("min-width", `${this.columnWidths[i]}px`, "important");
                    th.style.setProperty("max-width", `${this.columnWidths[i]}px`, "important");
                }
            }
            filterRow.appendChild(th);
        }

        // 2. Điền các ô trống cho phần cột Giá trị (Values Spacer cells) để giữ nguyên cấu trúc phẳng lưới Grid
        const dataColsCountFilter = switchValuesToRows ? displayCols.length : leaves.length;
        for (let c = 0; c < dataColsCountFilter; c++) {
            const th = document.createElement("th");
            th.className = "pm-col-header pm-filter-cell-spacer";
            th.style.backgroundColor = "#f8fafc";
            applyGridStyles(th);

            // 🎯 BỎ VERTICAL GRIDLINE: Chỉ tái cấu trúc giữ lại đường lưới ngang (Horizontal), loại bỏ lưới dọc cho thoáng khu vực cell value
            const cleanShadows: string[] = [];
            if (hGridEnabled) {
                cleanShadows.push(`inset 0 -${hGridWidth} 0 0 ${hGridColor}`);
            }
            th.style.setProperty("box-shadow", cleanShadows.length > 0 ? cleanShadows.join(", ") : "none", "important");

            filterRow.appendChild(th);
        }
        headerRows.push(filterRow as any);

        headerRows.forEach(row => this.theadEl.appendChild(row));

        // Khôi phục tiêu điểm và vị trí nhấp nháy của con trỏ chuột tức thì (mắt thường không nhận ra)
        if (activeFilterIdx !== -1) {
            const newInp = this.theadEl.querySelector(`input[data-filter-idx="${activeFilterIdx}"]`) as HTMLInputElement;
            if (newInp) {
                newInp.focus();
                newInp.setSelectionRange(cursorPosition, cursorPosition);
            }
        }
    }

    public renderTable(
        matrix: DataViewMatrix,
        formattingSettings: VisualFormattingSettingsModel,
        treeRoots: TreeNode[],
        viewLevel: number,
        allNodeMap: Map<string, TreeNode>,
        dataParser: DataParser,
        warnings?: { type: "Row" | "Column"; dimName: string; measures: string[] }[],
        parsedJsonConfig?: any
    ): void {
        if (!matrix) {
            while (this.tbodyEl.firstChild) this.tbodyEl.removeChild(this.tbodyEl.firstChild);
            return;
        }

        const rStyle = formattingSettings.rowHeadersCard;
        const vStyle = formattingSettings.valuesCard;
        const grid = formattingSettings.gridCard;
        const valueSources = matrix.valueSources || [];
        const rowSources = matrix.rows?.levels || [];
        const totalRowLevels = rowSources.length || 1;

        const layoutValTable: any = formattingSettings.layoutCard?.matrixLayout?.value;
        const isCompact = layoutValTable === "Compact" || layoutValTable?.value === "Compact";
        const isRepeatHeaders = !isCompact && !!formattingSettings.layoutCard?.repeatRowHeaders?.value;

        const hGridEnabled = !!grid?.horizontalGridLines?.value;
        const hGridColor = grid?.horizontalGridLinesColor?.value?.value || "#e2e8f0";
        const hGridWidth = grid?.horizontalGridLinesWidth?.value !== undefined ? `${grid.horizontalGridLinesWidth.value}px` : "1px";

        const vGridEnabled = !!grid?.verticalGridLines?.value;
        const vGridColor = grid?.verticalGridLinesColor?.value?.value || "#e2e8f0";
        const vGridWidth = grid?.verticalGridLinesWidth?.value !== undefined ? `${grid.verticalGridLinesWidth.value}px` : "1px";

        const paddingVal = grid?.rowPadding?.value !== undefined ? `${grid.rowPadding.value}px` : "4px";

        const applyGridStyles = (el: HTMLElement) => {
            el.style.paddingTop = paddingVal;
            el.style.paddingBottom = paddingVal;
            el.style.height = "auto";
            el.style.lineHeight = "normal";

            // 🔥 TÁCH TẦNG LƯỚI CHO CELL: Đảm bảo đường lưới di chuyển đồng bộ tuyệt đối theo z-index của ô số
            const shadows: string[] = [];
            if (hGridEnabled) shadows.push(`inset 0 -${hGridWidth} 0 0 ${hGridColor}`);
            if (vGridEnabled) shadows.push(`inset -${vGridWidth} 0 0 0 ${vGridColor}`);

            el.style.boxShadow = shadows.length > 0 ? shadows.join(", ") : "none";
            el.style.border = "none"; // Xóa bỏ viền truyền thống
        };

        const steppedIndent = rStyle?.steppedIndent?.value ?? 10;
        const colsToRender = isCompact ? 1 : totalRowLevels;

        const allLeaves = dataParser.columnLeafNodes || [];
        const leaves = allLeaves.filter(leaf => {
            const p = (leaf as any).path || [];
            const isColTotal = p.includes("Total");

            // 🌟 THÊM MỚI: Triệt tiêu ẩn toàn bộ dữ liệu cột tổng dưới thân bảng khi đang filter nâng cao
            if (isColTotal && this.advancedFilterScript && this.advancedFilterScript.trim() !== "") {
                return false;
            }

            // 🚀 SỬA LỖI HÌNH 1: Lọc ẩn sạch các ô cell dưới bảng lưới khi trục cột có showSubtotal = false
            const isColSubtotal = isColTotal && p[0] !== "Total";
            if (isColSubtotal && parsedJsonConfig?.subtotals?.columnSubtotals?.showSubtotal === false) {
                return false;
            }

            // 🚀 Lọc ẩn các ô dữ liệu thuộc cột tổng lớn (Column Grand Total)
            const isColGrandTotal = isColTotal && (p[0] === "Total" || p[0] === "Grand Total");
            if (isColGrandTotal && parsedJsonConfig?.grandTotals?.columnGrandTotal?.showGrandTotal === false) {
                return false;
            }

            for (let r = 0; r < p.length - 1; r++) {
                const parentKey = p.slice(0, r + 1).join("|");
                if (this.collapsedColKeys && this.collapsedColKeys.has(parentKey)) {
                    if (p[r + 1] !== "Total") return false;
                }
            }

            // 🔍 ĐỒNG BỘ TUYỆT ĐỐI BỘ LỌC NÂNG CAO CHO CELL VALUE (Độc lập tự chủ tránh lỗi ReferenceError)
            if (this.advancedFilterScript && this.evaluateAdvancedFilter) {
                const colSources = matrix?.columns?.levels || [];
                const colContext: { [key: string]: string } = {};
                colSources.forEach((cSrc: any, cIdx: number) => {
                    const cDimName = cSrc?.sources?.[0]?.displayName;
                    if (cDimName) colContext[cDimName] = p[cIdx] || "";
                });

                let isColValidWithAnyRow = false;
                const extractedRoots = Array.from(allNodeMap.values()).filter(n => n.level === 0);

                // Khởi tạo biệt lập các biến cục bộ phục vụ flatten hàng
                const layoutValTable: any = formattingSettings.layoutCard?.matrixLayout?.value;
                const isCompactTable = layoutValTable === "Compact" || layoutValTable?.value === "Compact";
                const subtotalConfigTable = parsedJsonConfig?.subtotals?.rowSubtotals || {};
                const rawPosTable = subtotalConfigTable?.position?.toLowerCase();
                const rowSubtotalPositionTable: string = rawPosTable === "top" ? "Top" : (rawPosTable === "bottom" ? "Bottom" : "Top");

                const visibleRows = this.flattenVisibleRows(extractedRoots, [], rowSubtotalPositionTable, parsedJsonConfig, matrix, dataParser, isCompactTable);
                const rowSources = matrix?.rows?.levels || [];

                if (visibleRows.length === 0) {
                    if (this.evaluateAdvancedFilter(colContext)) isColValidWithAnyRow = true;
                } else {
                    for (const rRow of visibleRows) {
                        if (rRow.node.isSubtotal) continue;
                        const combinedContext = { ...colContext };
                        rowSources.forEach((rSrc: any, rIdx: number) => {
                            const rDimName = rSrc?.sources?.[0]?.displayName;
                            if (rDimName) combinedContext[rDimName] = rRow.pathLabels[rIdx] || "";
                        });

                        if (this.evaluateAdvancedFilter(combinedContext)) {
                            if (rRow.node.displayValues[leaf.index] !== null && rRow.node.displayValues[leaf.index] !== undefined) {
                                isColValidWithAnyRow = true;
                                break;
                            }
                        }
                    }
                }

                if (!isColValidWithAnyRow) return false;
            }

            return true;
        });
        // ĐỒNG BỘ NATIVE: Khóa chặt luồng hiển thị theo cấu trúc phân cấp mặc định của Power BI API
        // ĐỒNG BỘ NATIVE: Ép kiểu string tường minh để tránh lỗi biên dịch nghiêm ngặt của TS
        // 1. Đọc trực tiếp cấu hình phân cấp Subtotal từ JSON workspace
        // 🧠 SỬA LỖI CASE-SENSITIVITY & DỮ LIỆU ĐỘNG: Đọc cấu hình từ JSON và hạ chữ thường để đối khớp an toàn
        const subtotalConfig = parsedJsonConfig?.subtotals?.rowSubtotals || {};
        const rawPos = subtotalConfig?.position?.toLowerCase();
        const rowSubtotalPosition: string = rawPos === "top" ? "Top" : (rawPos === "bottom" ? "Bottom" : "Top");

        // Helper trích xuất Style Subtotal động theo tên cấp độ Level (Hỗ trợ perRowLevel) kèm đồng bộ Case-insensitive
        const getSubtotalStyleForNode = (nodeLevel: number) => {
            let currentStyle = { ...subtotalConfig };
            if (subtotalConfig.perRowLevel === true && subtotalConfig.levels) {
                const levelName = rowSources[nodeLevel]?.sources?.[0]?.displayName;
                if (levelName) {
                    // Tìm kiếm khóa an toàn bỏ qua khoảng trắng và chữ hoa chữ thường
                    const targetKey = Object.keys(subtotalConfig.levels).find(
                        k => k.trim().toLowerCase() === levelName.trim().toLowerCase()
                    );
                    if (targetKey && subtotalConfig.levels[targetKey]) {
                        currentStyle = { ...currentStyle, ...subtotalConfig.levels[targetKey] };
                    }
                }
            } else {
                // 🚀 SỬA LỖI HÌNH 2: Nếu perRowLevel = false, ép buộc ưu tiên showSubtotal tổng, bỏ qua levels
                currentStyle.showSubtotal = subtotalConfig.showSubtotal;
            }
            return currentStyle;
        };

        // 3. Helper ép cấu hình thuộc tính chữ/nền lên thẻ HTML
        const applySubtotalStyleToElement = (el: HTMLElement, styleObj: any, defaultAlign: string = "right") => {
            if (!styleObj) return;
            if (styleObj.textColor) el.style.color = styleObj.textColor;
            if (styleObj.backgroundColor) el.style.backgroundColor = styleObj.backgroundColor;
            if (styleObj.fontFamily) el.style.fontFamily = styleObj.fontFamily;
            if (styleObj.fontSize) el.style.fontSize = typeof styleObj.fontSize === 'number' ? styleObj.fontSize + "pt" : styleObj.fontSize;
            if (styleObj.bold !== undefined) el.style.fontWeight = styleObj.bold ? "bold" : "normal";
            if (styleObj.italic !== undefined) el.style.fontStyle = styleObj.italic ? "italic" : "normal";
            if (styleObj.underline !== undefined) el.style.textDecoration = styleObj.underline ? "underline" : "none";
            el.style.textAlign = styleObj.alignment ? styleObj.alignment.toLowerCase() : defaultAlign;
        };

        let renderRows: RenderRow[] = [];
        if (viewLevel === -1) {
            // SỬA: Truyền thêm cờ hiệu isCompact vào cuối lệnh gọi
            renderRows = this.flattenVisibleRows(treeRoots, [], rowSubtotalPosition, parsedJsonConfig, matrix, dataParser, isCompact);
        } else {
            const seen = new Set<string>();
            Array.from(allNodeMap.values())
                .filter(n => n.level === viewLevel)
                .forEach(node => {
                    if (!seen.has(node.label)) {
                        seen.add(node.label);
                        renderRows.push({ node, pathLabels: [node.label] });
                    }
                });
        }

        // 🌟 KHỞI TẠO CHUNG: Đưa bộ mảng dự toán gộp dọc lên đầu hàm để dùng chung cho cả 2 chế độ hiển thị
        const outlineRowSpans: number[][] = Array.from({ length: renderRows.length }, () => Array(colsToRender).fill(1));
        const outlineRowSkips: boolean[][] = Array.from({ length: renderRows.length }, () => Array(colsToRender).fill(false));

        if (!isCompact) {
            const isCellEligibleForVerticalMerge = (rIdx: number, colIdx: number): boolean => {
                const rRow = renderRows[rIdx];
                if (rRow.node.isSubtotal) return false;
                const rSubStyle = getSubtotalStyleForNode(rRow.node.level);
                const isTopBannerRow = (rowSubtotalPosition === "Top" && rRow.node.hasChildren && rRow.node.isExpanded && rSubStyle?.showSubtotal !== false);
                if (isTopBannerRow && colIdx > rRow.node.level) return false;
                if (rRow.node.level < colIdx) return false;
                return true;
            };

            for (let i = 0; i < colsToRender; i++) {
                let r = 0;
                while (r < renderRows.length) {
                    if (!isCellEligibleForVerticalMerge(r, i)) { r++; continue; }
                    let span = 1;
                    let nextR = r + 1;
                    while (nextR < renderRows.length) {
                        if (!isCellEligibleForVerticalMerge(nextR, i)) break;
                        const currentRow = renderRows[r];
                        const nextRow = renderRows[nextR];
                        let isMatch = true;
                        for (let lvl = 0; lvl <= i; lvl++) {
                            if ((nextRow.pathLabels[lvl] || "") !== (currentRow.pathLabels[lvl] || "")) { isMatch = false; break; }
                        }
                        if (isMatch) { span++; nextR++; } else { break; }
                    }
                    if (span > 1) {
                        outlineRowSpans[r][i] = span;
                        for (let skipR = r + 1; skipR < r + span; skipR++) { outlineRowSkips[skipR][i] = true; }
                    }
                    r = nextR;
                }
            }
        }

        const leafMinMaxValues = leaves.map(leaf => {
            const values = renderRows
                .filter(r => !r.node.isSubtotal)
                .map(r => r.node.displayValues[leaf.index])
                .filter(v => v !== null && v !== undefined) as number[];
            return {
                min: values.length ? Math.min(...values) : 0,
                max: values.length ? Math.max(...values) : 0
            };
        });

        let prevLabels: string[] = Array(totalRowLevels).fill("");
        const tableFragment = document.createDocumentFragment();

        // 🧠 ĐIỀU PHỐI ĐA LUỒNG TOÀN DIỆN: Kiểm tra thuộc tính switchValuesToRows
        const switchValuesToRows = !!formattingSettings?.valuesCard?.switchValuesToRows?.value;

        if (switchValuesToRows) {
            // =========================================================================
            // 🚀 LUỒNG XOAY TRỤC DỌC TOÀN DIỆN: ĐỒNG BỘ CHO CẢ COMPACT & OUTLINE LAYOUT
            // =========================================================================
            const colSources = matrix.columns?.levels || [];
            const totalColDims = colSources.filter(l => !l.sources.some(s => s.isMeasure || (s.roles && s.roles["Values"]))).length;

            const seenPaths = new Set<string>();
            const displayCols: any[] = [];
            leaves.forEach(leaf => {
                const p = (leaf as any).path || [];
                // Chuẩn hóa loại bỏ phần dư thừa tên measure ra khỏi liên kết dữ liệu trục ngang
                const cleanPath = p.slice(0, totalColDims);
                const pathKey = cleanPath.join("|");
                if (!seenPaths.has(pathKey)) {
                    seenPaths.add(pathKey);
                    displayCols.push({ ...leaf, path: cleanPath } as any);
                }
            });

            const totalRowHeaderCols = colsToRender + 1; // Số cột gốc + 1 cột nhãn phụ Values

            // Xác định mảng chỉ số Measure đã được Reorder hợp lệ
            const orderedMeasureIndices = (this.isReorderMeasuresActive && this.measureOrder && this.measureOrder.length > 0)
                ? this.measureOrder.filter(idx => idx >= 0 && idx < valueSources.length)
                : valueSources.map((_, idx) => idx);

            renderRows.forEach((row, rowIndex) => {
                const isSubtotalRow = !!row.node.isSubtotal;
                const isExpandedParent = row.node.hasChildren && row.node.isExpanded;
                const currentSubStyle = getSubtotalStyleForNode(row.node.level);
                const isCurrentRowSubtotal = isSubtotalRow || (rowSubtotalPosition === "Top" && row.node.hasChildren && row.node.isExpanded && currentSubStyle?.showSubtotal !== false);

                // 🌟 XÁC ĐỊNH KHUNG GIỚI HẠN GỘP NGANG CHO DÒNG TỔNG PHỤ
                let targetTotalIndex = -1;
                if (!isCompact) {
                    if (isSubtotalRow) {
                        targetTotalIndex = row.node.level;
                    } else if (rowSubtotalPosition === "Top" && row.node.hasChildren && row.node.isExpanded && currentSubStyle?.showSubtotal !== false) {
                        targetTotalIndex = row.node.level + 1;
                    }
                }

                // Duyệt vòng lặp theo mảng thứ tự đã Reorder tùy biến
                orderedMeasureIndices.forEach((mIdx) => {
                    const src = valueSources[mIdx];
                    if (!src) return;
                    const tr = document.createElement("tr");
                    tr.className = isCurrentRowSubtotal ? "pm-subtotal-row" : "pm-data-row";

                    tr.onclick = (e: MouseEvent) => {
                        e.stopPropagation();
                        if (!isSubtotalRow && row.node.identity && this.selectionManager) {
                            this.selectionManager.select(row.node.identity, e.ctrlKey || e.metaKey);
                        }
                    };

                    const themeTextColor = this.host?.colorPalette?.getColor("foreground")?.value || "#1e293b";
                    const baseRowColor = rStyle?.fontColor?.value?.value || themeTextColor;

                    for (let i = 0; i < totalRowHeaderCols; i++) {
                        // 1. XỬ LÝ CÁC CỘT DANH MỤC (i < totalRowHeaderCols - 1)
                        if (i < totalRowHeaderCols - 1) {
                            if (!isCompact && targetTotalIndex !== -1 && i > targetTotalIndex) {
                                continue;
                            }

                            // 🌟 ÁP DỤNG NATIVE ROWSPAN: Nếu ô bị trùng lặp dọc, nhảy qua không tạo phần tử DOM thừa
                            if (!isCompact && outlineRowSkips[rowIndex][i]) continue;
                            // Sửa lỗi gộp ô: Chỉ tạo ô chứa chữ danh mục ở hàng Measure đầu tiên của lượt duyệt Reorder
                            if (mIdx !== orderedMeasureIndices[0]) continue;

                            const td = document.createElement("td");
                            const verticalSpan = isCompact ? 1 : outlineRowSpans[rowIndex][i];
                            td.rowSpan = verticalSpan * valueSources.length;

                            if (!isCompact && targetTotalIndex !== -1 && i === targetTotalIndex) {
                                td.colSpan = colsToRender - i;
                            }

                            td.className = i === 0 && isCurrentRowSubtotal ? `pm-subtotal-cell pm-level-${row.node.level}` : (isCurrentRowSubtotal ? "pm-subtotal-cell" : `pm-row-header pm-level-${row.node.level}`);
                            td.classList.add(`pm-row-header-col-${i}`);

                            td.style.setProperty("position", "sticky", "important");
                            td.style.setProperty("left", `var(--pm-sticky-left-${i}, 0px)`, "important");
                            td.style.setProperty("top", "var(--pm-thead-height, 0px)", "important");
                            td.style.setProperty("z-index", "10", "important");
                            // SỬA THÀNH: Tách riêng lề trái/phải để nhường quyền căn lề trên/dưới cho Grid Row Padding từ hệ thống hoạt động mượt mà
                            td.style.setProperty("padding-left", "10px", "important");
                            td.style.setProperty("padding-right", "10px", "important");
                            td.style.setProperty("vertical-align", "top", "important"); // 🔥 SỬA LỖI: Đưa chữ lên đầu khối để nhìn thấy ngay danh mục khi chưa cuộn trang
                            td.style.textAlign = this.getSafeAlignment(rStyle?.alignment, "left");
                            td.style.whiteSpace = rStyle?.textWrap?.value ? "normal" : "nowrap";

                            // 🌟 FIX CHÍ MẠNG BACKGROUND: Đảm bảo TẤT CẢ ô row header luôn luôn có màu nền trắng rõ ràng để che khuất dữ liệu khi cuộn qua
                            td.style.backgroundColor = "#ffffff";

                            if (rStyle && !isSubtotalRow && !isExpandedParent) {
                                this.applyFontStyles(td, rStyle);
                                if (rStyle.fontColor?.value?.value) td.style.color = rStyle.fontColor?.value?.value || "";
                                if (!!rStyle.bandedRowColor?.value && rowIndex % 2 === 1) {
                                    td.style.backgroundColor = "#f8fafc";
                                } else if (rStyle.backgroundColor?.value?.value) {
                                    td.style.backgroundColor = rStyle.backgroundColor?.value?.value || "";
                                }
                            }

                            const currentDimLevel = isCompact ? row.node.level : i;
                            if (currentDimLevel < rowSources.length) {
                                const rowDimName = rowSources[currentDimLevel]?.sources?.[0]?.displayName;
                                const rowHeaderConfig = parsedJsonConfig?.headers?.rowHeaders || {};
                                let rowHeaderStyle = null;
                                if (rowDimName && rowHeaderConfig.levels) {
                                    const targetKey = Object.keys(rowHeaderConfig.levels).find(
                                        k => k.trim().toLowerCase() === rowDimName.trim().toLowerCase()
                                    );
                                    if (targetKey) rowHeaderStyle = rowHeaderConfig.levels[targetKey];
                                }
                                if (!rowHeaderStyle) rowHeaderStyle = rowHeaderConfig;
                                if (rowHeaderStyle && Object.keys(rowHeaderStyle).length > 0) {
                                    this.applyDynamicJsonFontOverrides(td, rowHeaderStyle);
                                }
                            }

                            applyGridStyles(td);
                            const safeLabel = (row.node.label === "" || row.node.label === undefined) ? "" : row.node.label;

                            if (isCompact) {
                                if (i === 0) {
                                    td.style.paddingLeft = `${row.node.level * steppedIndent + 10}px`;

                                    // Xóa sạch text rác hoặc dữ liệu cũ tránh đè chồng lấp cấu hình tiêu đề
                                    td.innerHTML = "";

                                    if (row.node.isSubtotal) {
                                        td.textContent = currentSubStyle.subtotalLabel || "Total";
                                    } else {
                                        if (row.node.hasChildren && rStyle?.iconsEnabled?.value !== false) {
                                            const exp = document.createElement("span");
                                            exp.className = "pm-expander";
                                            exp.textContent = row.node.isExpanded ? "−" : "+";
                                            exp.onclick = (e) => { e.stopPropagation(); if (this.onToggleNode) this.onToggleNode(row.node.key); };
                                            td.appendChild(exp);
                                        } else {
                                            const spacer = document.createElement("span");
                                            spacer.className = "pm-expander-spacer";
                                            td.appendChild(spacer);
                                        }
                                        const textSpan = document.createElement("span");
                                        textSpan.textContent = safeLabel;
                                        td.appendChild(textSpan);
                                    }

                                    if (isCurrentRowSubtotal) {
                                        this.applyDynamicJsonFontOverrides(td, currentSubStyle);
                                        if (currentSubStyle.textColor) td.style.setProperty("color", currentSubStyle.textColor, "important");
                                        if (currentSubStyle.backgroundColor) td.style.setProperty("background-color", currentSubStyle.backgroundColor, "important");
                                        if (currentSubStyle.alignment) td.style.setProperty("text-align", currentSubStyle.alignment.toLowerCase(), "important");
                                    }
                                }
                            } else {
                                // 🌟 OUTLINE LAYOUT PHÂN TẦNG HOÀN CHỈNH CHO TRỤC DỌC XOAY
                                const currentLabel = row.pathLabels[i] || "";
                                if (isSubtotalRow) {
                                    if (i < row.node.level) {
                                        td.textContent = currentLabel === "" ? "" : currentLabel;
                                    } else if (i === row.node.level) {
                                        td.textContent = currentSubStyle.subtotalLabel || "Total";
                                    } else {
                                        td.textContent = "";
                                    }
                                } else {
                                    if (i < row.node.level) {
                                        td.textContent = currentLabel === "" ? "" : currentLabel;
                                    } else if (i === row.node.level) {
                                        if (row.node.hasChildren && rStyle?.iconsEnabled?.value !== false) {
                                            const exp = document.createElement("span");
                                            exp.className = "pm-expander"; exp.textContent = row.node.isExpanded ? "−" : "+";
                                            exp.onclick = (e) => { e.stopPropagation(); if (this.onToggleNode) this.onToggleNode(row.node.key); };
                                            td.appendChild(exp);
                                        } else {
                                            const spacer = document.createElement("span");
                                            spacer.className = "pm-expander-spacer"; td.appendChild(spacer);
                                        }
                                        const textSpan = document.createElement("span");
                                        textSpan.textContent = safeLabel; td.appendChild(textSpan);
                                    } else if (isExpandedParent && rowSubtotalPosition === "Top" && i === row.node.level + 1) {
                                        td.textContent = currentSubStyle.subtotalLabel || "Total";
                                    } else {
                                        td.textContent = "";
                                    }
                                }
                            }

                            let shouldApplyRowSubtotalStyleToLabel = false;
                            if (isCompact) {
                                if (isCurrentRowSubtotal && i === 0) shouldApplyRowSubtotalStyleToLabel = true;
                            } else {
                                if (isSubtotalRow && i === row.node.level) shouldApplyRowSubtotalStyleToLabel = true;
                                if (!isSubtotalRow && rowSubtotalPosition === "Top" && isExpandedParent && i === row.node.level + 1) {
                                    shouldApplyRowSubtotalStyleToLabel = true;
                                }
                            }
                            if (shouldApplyRowSubtotalStyleToLabel && (currentSubStyle.applyToLabels === true || currentSubStyle.labelStyle)) {
                                const activeLabelStyle = currentSubStyle.labelStyle || currentSubStyle;
                                this.applyDynamicJsonFontOverrides(td, activeLabelStyle);
                            }
                            // Cách ly hoàn toàn ô dữ liệu khỏi ảnh hưởng kéo giãn
                            if (this.isAutoResize && this.columnWidths[i] > 0 && (!td.colSpan || td.colSpan <= 1)) {
                                td.style.setProperty("width", `${this.columnWidths[i]}px`, "important");
                                td.style.setProperty("min-width", `${this.columnWidths[i]}px`, "important");
                                td.style.setProperty("max-width", `${this.columnWidths[i]}px`, "important");
                            }
                            tr.appendChild(td);
                        }
                        // 2. XỬ LÝ RIÊNG CỘT TÊN MEASURE DỌC (i === totalRowHeaderCols - 1)
                        else {
                            const td = document.createElement("td");
                            td.className = isSubtotalRow || isExpandedParent ? "pm-subtotal-cell pm-measure-name-vertical" : "pm-row-header pm-measure-name-vertical";
                            td.classList.add(`pm-row-header-col-${i}`);

                            td.style.setProperty("position", "sticky", "important");
                            td.style.setProperty("left", `var(--pm-sticky-left-${i}, 0px)`, "important");
                            td.style.setProperty("z-index", "10", "important");
                            td.style.setProperty("padding", "0 10px", "important");
                            td.style.setProperty("vertical-align", "middle", "important");
                            td.style.textAlign = "left";
                            td.style.whiteSpace = "nowrap";
                            td.style.backgroundColor = "#ffffff"; // 🌟 Đảm bảo có màu nền cố định không bị trong suốt

                            td.textContent = src.displayName;
                            td.style.paddingLeft = "16px";
                            td.style.fontWeight = "500";

                            if (rStyle && !isSubtotalRow && !isExpandedParent) {
                                this.applyFontStyles(td, rStyle);
                                if (rStyle.fontColor?.value?.value) td.style.color = rStyle.fontColor?.value?.value || "";
                                if (rStyle.backgroundColor?.value?.value) td.style.backgroundColor = rStyle.backgroundColor?.value?.value || "";
                            }

                            // 🚀 OVERRIDE TỪ JSON WORKSPACE CHO MEASURE HEADERS (PHẦN DỌC MỞ RỘNG)
                            const measureHeadersConfig = parsedJsonConfig?.headers?.measureHeaders || {};
                            const globalMeasureHeaderStyle = measureHeadersConfig["*"] || {};
                            const specificMeasureHeaderStyle = measureHeadersConfig[src.displayName] || {};
                            const finalMeasureHeaderStyle = { ...globalMeasureHeaderStyle, ...specificMeasureHeaderStyle };
                            if (finalMeasureHeaderStyle && Object.keys(finalMeasureHeaderStyle).length > 0) {
                                this.applyDynamicJsonFontOverrides(td, finalMeasureHeaderStyle);
                            }

                            applyGridStyles(td);
                            if (this.isAutoResize && this.columnWidths[i] > 0) {
                                td.style.setProperty("width", `${this.columnWidths[i]}px`, "important");
                                td.style.setProperty("min-width", `${this.columnWidths[i]}px`, "important");
                                td.style.setProperty("max-width", `${this.columnWidths[i]}px`, "important");
                            }
                            tr.appendChild(td);
                        }
                    }

                    displayCols.forEach((colRep) => {
                        const td = document.createElement("td");
                        td.className = isSubtotalRow || isExpandedParent ? "pm-value-cell pm-subtotal-cell" : "pm-value-cell";

                        const currentMeasureName = src.displayName || "";
                        const measuresConfig = parsedJsonConfig?.measures || {};
                        const globalJsonStyle = measuresConfig["*"] || {};
                        const specificJsonStyle = measuresConfig[currentMeasureName] || {};
                        const measureStyle = { ...globalJsonStyle, ...specificJsonStyle };

                        // Cập nhật hàm so sánh .find() chuẩn hóa theo kích thước chiều rộng thực tế của trục cột để đối khớp chính xác ô số liệu
                        const targetLeaf = leaves.find(l => {
                            const lPath = (l as any).path || [];
                            const cleanLPath = lPath.slice(0, totalColDims);
                            return l.valueSourceIndex === mIdx &&
                                cleanLPath.join("|") === ((colRep as any).path || []).join("|");
                        });

                        const leafPath = targetLeaf ? ((targetLeaf as any).path || []) : [];
                        const isColumnTotal = leafPath.includes("Total");
                        const isColumnGrandTotal = isColumnTotal && leafPath[0] === "Total";
                        const isColumnSubtotal = isColumnTotal && leafPath[0] !== "Total";

                        let totalStyle: any = null;
                        if (isSubtotalRow || isExpandedParent) {
                            // BẮT CHƯỚC LOGIC CHUẨN: Lấy trọn vẹn config đã rẽ nhánh perRowLevel thay vì gọi cụm gốc chung chung
                            totalStyle = currentSubStyle;
                        }
                        if (isColumnSubtotal) {
                            totalStyle = parsedJsonConfig?.subtotals?.columnSubtotals || totalStyle;
                        }
                        if (isColumnGrandTotal) {
                            totalStyle = parsedJsonConfig?.grandTotals?.columnGrandTotal || totalStyle;
                        }

                        if (isSubtotalRow || isExpandedParent || isColumnTotal) {
                            td.style.fontWeight = "600";
                            td.style.textAlign = "right";
                            td.style.whiteSpace = vStyle?.textWrap?.value ? "normal" : "nowrap";
                            if (totalStyle) {
                                // 🔥 FIX CHÍ MẠNG TRỤC DỌC: Đồng bộ cơ chế bóc tách valueStyle cho luồng xoay cột dọc
                                const activeValueStyle = totalStyle.valueStyle || totalStyle;
                                this.applyDynamicJsonFontOverrides(td, activeValueStyle);
                                if (activeValueStyle.textColor) td.style.setProperty("color", activeValueStyle.textColor, "important");
                                if (activeValueStyle.backgroundColor) td.style.setProperty("background-color", activeValueStyle.backgroundColor, "important");
                                if (activeValueStyle.alignment) td.style.setProperty("text-align", activeValueStyle.alignment.toLowerCase(), "important");
                            }
                        } else {
                            this.applyFontStyles(td, vStyle);
                            if (rowIndex % 2 === 1) {
                                td.style.color = measureStyle.alternateTextColor || measureStyle.textColor || vStyle?.alternateFontColor?.value?.value || "#5c6b73";
                                td.style.backgroundColor = measureStyle.alternateBackgroundColor || measureStyle.backgroundColor || vStyle?.alternateBackgroundColor?.value?.value || "#ffffff";
                            } else {
                                td.style.color = measureStyle.textColor || vStyle?.fontColor?.value?.value || "#5c6b73";
                                td.style.backgroundColor = measureStyle.backgroundColor || vStyle?.backgroundColor?.value?.value || "#ffffff";
                            }
                            if (measureStyle.alignment) td.style.textAlign = measureStyle.alignment.toLowerCase();
                            this.applyDynamicJsonFontOverrides(td, measureStyle);
                        }
                        applyGridStyles(td);

                        const rawValue = targetLeaf ? row.node.displayValues[targetLeaf.index] : null;

                        if (!isSubtotalRow && !isExpandedParent && !isColumnTotal && measureStyle.conditionalFormatting && targetLeaf) {
                            const leafIdx = leaves.findIndex(l => l.index === targetLeaf.index);
                            const minMax = leafMinMaxValues[leafIdx >= 0 ? leafIdx : 0] || { min: 0, max: 0 };
                            this.applyConditionalFormatting(td, rawValue, measureStyle.conditionalFormatting, minMax.min, minMax.max);
                        }

                        // 🚀 KHẮC PHỤC: Nếu showSubtotal = false ở vị trí Top, ẩn sạch giá trị ô số (Trống tuyệt đối)
                        const isTopSubtotalOff = (rowSubtotalPosition === "Top" && row.node.hasChildren && row.node.isExpanded && currentSubStyle?.showSubtotal === false);

                        // Tiến hành hòa trộn cấu hình hiển thị cột gốc để giữ tính đồng bộ quy cách số thập phân lên các ô tổng phụ/tổng lớn
                        const activeFormatStyle = (isSubtotalRow || isExpandedParent || isColumnTotal)
                            ? { ...measureStyle, ...((totalStyle || {})?.valueStyle || totalStyle || {}) }
                            : measureStyle;
                        const formattedValue = isTopSubtotalOff ? "" : this.formatValueExtended(rawValue, src, activeFormatStyle);

                        td.textContent = formattedValue;

                        // Thêm tính năng click đúp để Copy nhanh giá trị ô cho luồng dọc
                        td.title = "Double-click to copy value";
                        td.ondblclick = (e) => {
                            e.stopPropagation();
                            if (formattedValue) {
                                navigator.clipboard.writeText(formattedValue).then(() => {
                                    const originalBg = td.style.backgroundColor;
                                    td.style.setProperty("background-color", "#bbf7d0", "important");
                                    setTimeout(() => {
                                        td.style.backgroundColor = originalBg;
                                    }, 400);
                                });
                            }
                        };

                        tr.appendChild(td);
                    });

                    tableFragment.appendChild(tr);
                });
            });

            // Tổng lớn Grand Total đứng dọc (Đã vá triệt để lỗi Object Possibly Undefined)
            // Tổng lớn Grand Total đứng dọc (Đã vá triệt để lỗi Object Possibly Undefined)
            // 🚀 ĐIỀU HƯỚNG GRAND TOTAL HÀNG ĐỘNG (XOAY TRỤC DỌC - FULL CODE):
            const gtRowPosVertical = String(parsedJsonConfig?.grandTotals?.rowGrandTotal?.position || "Bottom").trim().toLowerCase();
            const verticalGtRows: HTMLTableRowElement[] = [];

            // Duyệt vòng lặp Grand Total đứng dọc theo mảng thứ tự đã Reorder tùy biến
            orderedMeasureIndices.forEach((mIdx) => {
                const src = valueSources[mIdx];
                if (!src) return;
                const tr = document.createElement("tr");
                tr.className = "pm-grand-total-row";

                const gtStyle = parsedJsonConfig?.grandTotals?.rowGrandTotal || {};

                for (let i = 0; i < totalRowHeaderCols; i++) {
                    // Cột danh mục tổng lớn bên trái
                    if (i < totalRowHeaderCols - 1) {
                        // Sửa lỗi gộp ô Grand Total: Chỉ gộp ở dòng measure đầu tiên của lượt duyệt Reorder
                        if (mIdx !== orderedMeasureIndices[0]) continue;
                        if (i > 0) continue;   // 🌟 GIẢI PHÁP GỘP NGANG: Bỏ qua cột i > 0 để dồn toàn bộ vào colSpan ở cột i = 0

                        const td = document.createElement("td");
                        td.rowSpan = valueSources.length;    // Gộp dọc trọn vẹn số lượng measure
                        td.colSpan = totalRowHeaderCols - 1; // Gộp ngang trọn vẹn toàn bộ số lượng cột Dimension
                        td.className = "pm-grand-total-cell";
                        td.classList.add(`pm-row-header-col-${i}`);

                        td.style.setProperty("position", "sticky", "important");
                        td.style.setProperty("left", "0px", "important"); // Giữ ghim ngang cố định vách trái khi cuộn ngang
                        td.style.setProperty("z-index", "15", "important"); // Hạ z-index xuống 15 để cuộn dọc trượt tự nhiên dưới header
                        td.style.setProperty("background-color", gtStyle.backgroundColor || "#ffffff", "important"); // Khóa nền đặc chống xuyên thấu chữ

                        applyGridStyles(td);
                        td.textContent = gtStyle.subtotalLabel || "Grand Total";
                        td.style.textAlign = "left";

                        if (rStyle) {
                            this.applyFontStyles(td, rStyle);
                            if (!gtStyle.textColor && rStyle.fontColor?.value?.value) td.style.color = rStyle.fontColor.value.value;
                        }
                        td.style.fontWeight = "700";

                        if (gtStyle.applyToLabels === true || gtStyle.labelStyle) {
                            const activeLabelStyle = gtStyle.labelStyle || gtStyle;
                            this.applyDynamicJsonFontOverrides(td, activeLabelStyle);
                        }
                        tr.appendChild(td);
                    }
                    // Cột hiển thị tên Measure dọc của Grand Total (Cột phụ ngay sát cạnh data)
                    else {
                        const td = document.createElement("td");
                        td.className = "pm-grand-total-cell pm-measure-name-vertical";
                        td.classList.add(`pm-row-header-col-${i}`);

                        td.style.setProperty("position", "sticky", "important");
                        td.style.setProperty("left", `var(--pm-sticky-left-${i}, 0px)`, "important"); // Giữ ghim ngang nối đuôi khối lớn liên thông
                        td.style.setProperty("z-index", "15", "important");
                        td.style.setProperty("background-color", "#ffffff", "important"); // Khóa nền trắng

                        applyGridStyles(td);
                        td.textContent = src.displayName;
                        td.style.paddingLeft = "16px";
                        td.style.textAlign = "left";

                        if (rStyle) {
                            this.applyFontStyles(td, rStyle);
                            if (rStyle.fontColor?.value?.value) td.style.color = rStyle.fontColor.value.value;
                        }
                        td.style.fontWeight = "700";
                        tr.appendChild(td);
                    }
                }

                displayCols.forEach(colRep => {
                    const td = document.createElement("td");
                    td.className = "pm-value-cell pm-grand-total-cell";
                    applyGridStyles(td);

                    // 🌟 GIẢI PHÁP: Loại bỏ hoàn toàn ghim dọc để ô số cuộn trượt tự nhiên cùng với dòng dữ liệu

                    // SỬA LỖI: Chuẩn hóa hàm tìm kiếm cắt lát đường dẫn theo totalColDims để khớp chính xác ô dữ liệu Grand Total khi xoay trục dọc
                    const targetLeaf = leaves.find(l => {
                        const lPath = (l as any).path || [];
                        const cleanLPath = lPath.slice(0, totalColDims);
                        return l.valueSourceIndex === mIdx &&
                            cleanLPath.join("|") === ((colRep as any).path || []).join("|");
                    });

                    const leafPath = targetLeaf ? ((targetLeaf as any).path || []) : [];
                    const isColumnTotal = leafPath.includes("Total");
                    const isColumnGrandTotal = isColumnTotal && leafPath[0] === "Total";
                    const isColumnSubtotal = isColumnTotal && leafPath[0] !== "Total";

                    // Đảm bảo thứ tự ưu tiên: Grand Total luôn thắng Subtotal
                    let totalStyle: any = null;
                    if (isColumnSubtotal) {
                        totalStyle = parsedJsonConfig?.subtotals?.columnSubtotals || totalStyle;
                    }
                    totalStyle = parsedJsonConfig?.grandTotals?.rowGrandTotal || totalStyle;
                    if (isColumnGrandTotal) {
                        totalStyle = parsedJsonConfig?.grandTotals?.columnGrandTotal || totalStyle;
                    }

                    const val = (targetLeaf && dataParser.grandTotalValues) ? dataParser.grandTotalValues[targetLeaf.index] : null;
                    const srcCol = targetLeaf ? valueSources[targetLeaf.valueSourceIndex] : undefined;

                    // Khôi phục đồng bộ cấu hình số thập phân cho hàng tổng lớn luồng xoay dọc
                    const currentMeasureName = srcCol ? srcCol.displayName : "";
                    const measuresConfig = parsedJsonConfig?.measures || {};
                    const globalJsonStyle = measuresConfig["*"] || {};
                    const specificJsonStyle = measuresConfig[currentMeasureName] || {};
                    const measureStyle = { ...globalJsonStyle, ...specificJsonStyle };
                    const activeFormatStyle = { ...measureStyle, ...((totalStyle || gtStyle)?.valueStyle || totalStyle || gtStyle || {}) };

                    td.textContent = this.formatValueExtended(val, srcCol, activeFormatStyle);

                    // Trích xuất cấu hình style áp dụng động
                    // SỬA LỖI CHÍ MẠNG: Hòa trộn đồng bộ cấu hình cụ thể của từng Measure từ JSON Workspace vào ô giá trị Grand Total dọc
                    const activeStyle = totalStyle || gtStyle || {};
                    const activeValueStyle = activeStyle.valueStyle || activeStyle;
                    const combinedCellStyle = { ...measureStyle, ...activeValueStyle };

                    // Thiết lập kiểu dáng mặc định của Grand Total trước, sau đó để JSON Workspace ghi đè lên toàn vẹn
                    td.style.fontWeight = "700";
                    td.style.textAlign = "right";
                    td.style.whiteSpace = vStyle?.textWrap?.value ? "normal" : "nowrap";

                    this.applyDynamicJsonFontOverrides(td, combinedCellStyle);
                    tr.appendChild(td);
                });

                // Thay vì append trực tiếp, ta lưu hàng này vào mảng tạm
                verticalGtRows.push(tr);
            });

            // Thực hiện chèn cụm hàng Grand Total đứng dọc nếu showGrandTotal không bị tắt và không có filter nâng cao hoạt động
            // Thực hiện chèn cụm hàng Grand Total đứng dọc nếu showGrandTotal không bị tắt và không bị vướng bộ lọc
            const showRowGrandTotalVertical = parsedJsonConfig?.grandTotals?.rowGrandTotal?.showGrandTotal !== false;
            const isLocalRowFilteringActive = this.rowFilters && Array.from(this.rowFilters.values()).some(f => (f.value && f.value.trim() !== "") || f.operator === "Blank" || f.operator === "Not blank");

            if (showRowGrandTotalVertical && !(this.advancedFilterScript && this.advancedFilterScript.trim() !== "") && !isLocalRowFilteringActive) {
                if (gtRowPosVertical === "top") {
                    // Chèn ngược từ phần tử cuối lên đầu tiên của tableFragment để giữ đúng thứ tự các Measure
                    for (let k = verticalGtRows.length - 1; k >= 0; k--) {
                        tableFragment.insertBefore(verticalGtRows[k], tableFragment.firstChild);
                    }
                } else {
                    // Mặc định thả xuống dưới cùng của tableFragment
                    verticalGtRows.forEach(tr => tableFragment.appendChild(tr));
                }
            }

        } else {
            // =========================================================================
            // 🚀 LUỒNG 3: CHẾ ĐỘ MA TRẬN NGANG GỐC (SWITCHVALUESTOROWS === FALSE)
            // =========================================================================

            // 🚀 KHỞI TẠO BỘ MẢNG DỰ TOÁN ROWSPAN VÀ SKIP CHO CHẾ ĐỘ OUTLINE LAYOUT TRỤC DỌC (BÀI TOÁN 1)
            // 🚀 KHỞI TẠO BỘ MẢNG DỰ TOÁN ROWSPAN VÀ SKIP CHO CHẾ ĐỘ OUTLINE LAYOUT TRỤC DỌC (BÀI TOÁN 1)
            const outlineRowSpans: number[][] = Array.from({ length: renderRows.length }, () => Array(colsToRender).fill(1));
            const outlineRowSkips: boolean[][] = Array.from({ length: renderRows.length }, () => Array(colsToRender).fill(false));

            if (!isCompact) {
                // Bộ lọc kiểm tra tính hợp lệ của ô dữ liệu trước khi cho phép gộp dọc (Chống nhiễm chéo ô Banner ngang)
                const isCellEligibleForVerticalMerge = (rIdx: number, colIdx: number): boolean => {
                    const rRow = renderRows[rIdx];

                    // 🌟 CẢI TIẾN CHÍ MẠNG: Dòng tổng phụ vẫn được gộp dọc các cột thuộc cấp cha của nó (colIdx < level)
                    if (rRow.node.isSubtotal && colIdx >= rRow.node.level) return false;

                    // Kiểm tra xem dòng hiện tại có đang đóng vai trò làm Banner Tổng phía trên (Top Subtotal Banner) hay không
                    const rSubStyle = getSubtotalStyleForNode(rRow.node.level);
                    const isTopBannerRow = (rowSubtotalPosition === "Top" && rRow.node.hasChildren && rRow.node.isExpanded && rSubStyle?.showSubtotal !== false);

                    if (isTopBannerRow && colIdx > rRow.node.level) {
                        return false;
                    }

                    if (!rRow.node.isSubtotal && rRow.node.level < colIdx) return false;
                    return true;
                };

                for (let i = 0; i < colsToRender; i++) {
                    let r = 0;
                    while (r < renderRows.length) {
                        // Nếu ô hiện tại không đủ điều kiện làm danh mục (ví dụ đang là ô Banner tổng chạy ngang), bỏ qua sang hàng kế tiếp
                        if (!isCellEligibleForVerticalMerge(r, i)) {
                            r++;
                            continue;
                        }

                        let span = 1;
                        let nextR = r + 1;
                        while (nextR < renderRows.length) {
                            // Nếu hàng tiếp theo không hợp lệ để gộp dọc, ngắt cụm lập tức
                            if (!isCellEligibleForVerticalMerge(nextR, i)) break;

                            const currentRow = renderRows[r];
                            const nextRow = renderRows[nextR];

                            let isMatch = true;
                            for (let lvl = 0; lvl <= i; lvl++) {
                                if ((nextRow.pathLabels[lvl] || "") !== (currentRow.pathLabels[lvl] || "")) {
                                    isMatch = false;
                                    break;
                                }
                            }
                            if (isMatch) {
                                span++;
                                nextR++;
                            } else {
                                break;
                            }
                        }

                        if (span > 1) {
                            outlineRowSpans[r][i] = span;
                            for (let skipR = r + 1; skipR < r + span; skipR++) {
                                outlineRowSkips[skipR][i] = true;
                            }
                        }
                        r = nextR;
                    }
                }
            }

            renderRows.forEach((row, rowIndex) => {
                const tr = document.createElement("tr");
                const isSubtotalRow = !!row.node.isSubtotal;

                const currentSubStyle = getSubtotalStyleForNode(row.node.level);
                const isCurrentRowSubtotal = isSubtotalRow || (rowSubtotalPosition === "Top" && row.node.hasChildren && row.node.isExpanded && currentSubStyle?.showSubtotal !== false);
                tr.className = isCurrentRowSubtotal ? "pm-subtotal-row" : "pm-data-row";

                tr.onclick = (e: MouseEvent) => {
                    e.stopPropagation();
                    if (!isSubtotalRow && row.node.identity && this.selectionManager) {
                        this.selectionManager.select(row.node.identity, e.ctrlKey || e.metaKey);
                    }
                };

                tr.oncontextmenu = (e: MouseEvent) => {
                    e.preventDefault();
                    e.stopPropagation();
                    if (!isSubtotalRow && row.node.identity && this.selectionManager) {
                        this.selectionManager.showContextMenu(row.node.identity, { x: e.clientX, y: e.clientY }, "rows");
                    }
                };

                const themeTextColor = this.host?.colorPalette?.getColor("foreground")?.value || "#1e293b";
                const baseRowColor = rStyle?.fontColor?.value?.value || themeTextColor;

                let targetTotalIndex = -1;
                if (!isCompact) {
                    if (isSubtotalRow) {
                        targetTotalIndex = row.node.level;
                    } else if (rowSubtotalPosition === "Top" && row.node.hasChildren && row.node.isExpanded && currentSubStyle?.showSubtotal !== false) {
                        targetTotalIndex = row.node.level + 1;
                    }
                }

                for (let i = 0; i < colsToRender; i++) {
                    // SỬA: Trong chế độ Compact, bắt buộc mọi dòng phải sinh ô td tiêu đề, không bao giờ bỏ qua (skip)
                    if (!isCompact && targetTotalIndex !== -1 && i > targetTotalIndex) {
                        continue;
                    }

                    // 🚀 BÀI TOÁN 1 (OUTLINE SKIPS): Bỏ qua nếu ô nằm trong dải gộp khối dòng của Outline layout
                    if (!isCompact && outlineRowSkips[rowIndex][i]) {
                        continue;
                    }

                    const td = document.createElement("td");

                    // SỬA: Chỉ áp dụng rowSpan gộp ô dọc khi ĐANG Ở chế độ Outline Layout (!isCompact)
                    if (!isCompact && !isSubtotalRow) {
                        const span = outlineRowSpans[rowIndex][i];
                        if (span > 1) {
                            td.rowSpan = span;
                        }
                    }
                    td.className = i === 0 && isCurrentRowSubtotal ? `pm-subtotal-cell pm-level-${row.node.level}` : (isCurrentRowSubtotal ? "pm-subtotal-cell" : `pm-row-header pm-level-${row.node.level}`);
                    td.classList.add(`pm-row-header-col-${i}`);

                    td.style.setProperty("position", "sticky", "important");
                    td.style.setProperty("left", `var(--pm-sticky-left-${i}, 0px)`, "important");
                    td.style.setProperty("top", "var(--pm-thead-height, 0px)", "important"); // 🔥 KHÔI PHỤC: Bắt buộc phải có để chữ chạy float dọc theo khối rowSpan
                    td.style.setProperty("z-index", "10", "important");

                    // Giữ nguyên lề đệm và hướng đẩy chữ lên đỉnh ô (vertical-align: top) cho cấu hình Outline chuẩn
                    td.style.setProperty("padding-left", "10px", "important");
                    td.style.setProperty("padding-right", "10px", "important");
                    td.style.setProperty("vertical-align", "top", "important");
                    td.style.textAlign = this.getSafeAlignment(rStyle?.alignment, "left");
                    td.style.whiteSpace = rStyle?.textWrap?.value ? "normal" : "nowrap";

                    if (rStyle) {
                        this.applyFontStyles(td, rStyle);
                        if (rStyle.fontColor?.value?.value) td.style.color = rStyle.fontColor?.value?.value || "";
                        if (!!rStyle.bandedRowColor?.value && rowIndex % 2 === 1) {
                            td.style.backgroundColor = "#f8fafc";
                        } else if (rStyle.backgroundColor?.value?.value) {
                            td.style.backgroundColor = rStyle.backgroundColor?.value?.value || "";
                        }
                    }

                    let isSubtotalLabelCell = false;
                    if (isCompact) {
                        if (isCurrentRowSubtotal && i === 0) isSubtotalLabelCell = true;
                    } else {
                        if (isSubtotalRow && i === row.node.level) isSubtotalLabelCell = true;
                        if (rowSubtotalPosition === "Top" && row.node.isExpanded && row.node.children && row.node.children.some(c => c.isSubtotal) && i === row.node.level + 1) isSubtotalLabelCell = true;
                    }

                    const currentDimLevel = isCompact ? row.node.level : i;
                    if (currentDimLevel < rowSources.length && !isSubtotalLabelCell) {
                        const rowDimName = rowSources[currentDimLevel]?.sources?.[0]?.displayName;
                        const rowHeaderConfig = parsedJsonConfig?.headers?.rowHeaders || {};
                        let rowHeaderStyle = null;
                        if (rowDimName && rowHeaderConfig.levels) {
                            const targetKey = Object.keys(rowHeaderConfig.levels).find(
                                k => k.trim().toLowerCase() === rowDimName.trim().toLowerCase()
                            );
                            if (targetKey) rowHeaderStyle = rowHeaderConfig.levels[targetKey];
                        }
                        if (!rowHeaderStyle) {
                            rowHeaderStyle = rowHeaderConfig;
                        }
                        if (rowHeaderStyle && Object.keys(rowHeaderStyle).length > 0) {
                            this.applyDynamicJsonFontOverrides(td, rowHeaderStyle);
                        }
                    }

                    applyGridStyles(td);

                    const safeLabel = (row.node.label === "" || row.node.label === undefined) ? "" : row.node.label;

                    if (isCompact) {
                        if (i === 0) {
                            td.style.paddingLeft = `${row.node.level * steppedIndent + 10}px`;

                            // Xóa sạch text rác hoặc text kế thừa cũ để tránh xung đột render dữ liệu
                            td.innerHTML = "";

                            // QUYẾT ĐỊNH CHÍ MẠNG: Chỉ dùng chữ "Tổng Kênh Bán" nếu đây thực sự là nút tổng kết chuyên dụng (node.isSubtotal)
                            // Nếu là dòng danh mục cha ở vị trí Top Banner, bắt buộc phải giữ lại tên danh mục gốc (safeLabel) và dấu cộng/trừ!
                            if (row.node.isSubtotal) {
                                td.textContent = currentSubStyle.subtotalLabel || "Total";
                            } else {
                                if (row.node.hasChildren && rStyle?.iconsEnabled?.value !== false) {
                                    const exp = document.createElement("span");
                                    exp.className = "pm-expander";
                                    exp.textContent = row.node.isExpanded ? "−" : "+";
                                    exp.onclick = (e) => { e.stopPropagation(); if (this.onToggleNode) this.onToggleNode(row.node.key); };
                                    td.appendChild(exp);
                                } else {
                                    const spacer = document.createElement("span");
                                    spacer.className = "pm-expander-spacer";
                                    td.appendChild(spacer);
                                }
                                const textSpan = document.createElement("span");
                                textSpan.textContent = safeLabel;
                                td.appendChild(textSpan);
                            }

                            // Chỉ áp dụng màu sắc, định dạng phông chữ nâng cao của ô tổng chứ tuyệt đối không đè chữ danh mục
                            if (isCurrentRowSubtotal) {
                                this.applyDynamicJsonFontOverrides(td, currentSubStyle);
                                if (currentSubStyle.textColor) td.style.setProperty("color", currentSubStyle.textColor, "important");
                                if (currentSubStyle.backgroundColor) td.style.setProperty("background-color", currentSubStyle.backgroundColor, "important");
                                if (currentSubStyle.alignment) td.style.setProperty("text-align", currentSubStyle.alignment.toLowerCase(), "important");
                            }
                        }
                    } else {
                        // 🟢 CHẾ ĐỘ OUTLINE LAYOUT NÂNG CẤP (ĐÃ KHẮC PHỤC HOÀN TOÀN BÀI TOÁN 1 & 2)
                        const currentLabel = row.pathLabels[i] || "";

                        if (isSubtotalRow) {
                            if (i === row.node.level) {
                                td.textContent = currentSubStyle.subtotalLabel || "Total";
                                td.colSpan = colsToRender - i;
                                this.applyDynamicJsonFontOverrides(td, currentSubStyle);
                                if (currentSubStyle.textColor) td.style.setProperty("color", currentSubStyle.textColor, "important");
                                if (currentSubStyle.backgroundColor) td.style.setProperty("background-color", currentSubStyle.backgroundColor, "important");
                                if (currentSubStyle.alignment) td.style.setProperty("text-align", currentSubStyle.alignment.toLowerCase(), "important");
                            } else {
                                td.textContent = "\u00A0";
                            }
                        } else {
                            if (viewLevel !== -1) {
                                if (i === 0) td.textContent = safeLabel;
                                else td.textContent = "\u00A0";
                            } else {
                                if (i < row.node.level) {
                                    // 🚀 BÀI TOÁN 1 & 2: Vì trục đứng đã được khóa cứng và gộp khối qua rowSpan, 
                                    // ta cho hiển thị trực tiếp chuỗi nhãn chữ để trình duyệt tự động thực hiện hiệu ứng trượt lướt mượt mà.
                                    td.textContent = currentLabel === "" ? "" : currentLabel;
                                    td.style.color = baseRowColor;
                                } else if (i === row.node.level) {
                                    if (row.node.hasChildren && rStyle?.iconsEnabled?.value !== false) {
                                        const exp = document.createElement("span");
                                        exp.className = "pm-expander"; exp.textContent = row.node.isExpanded ? "−" : "+";
                                        exp.onclick = (e) => { e.stopPropagation(); if (this.onToggleNode) this.onToggleNode(row.node.key); };
                                        td.appendChild(exp);
                                    } else {
                                        const spacer = document.createElement("span");
                                        spacer.className = "pm-expander-spacer"; td.appendChild(spacer);
                                    }
                                    const textSpan = document.createElement("span");
                                    textSpan.textContent = safeLabel; td.appendChild(textSpan);
                                } else if (rowSubtotalPosition === "Top" && row.node.isExpanded && row.node.children && row.node.children.some(c => c.isSubtotal) && i === row.node.level + 1) {
                                    if (currentSubStyle?.showSubtotal !== false) {
                                        td.textContent = currentSubStyle.subtotalLabel || "Total";
                                        td.colSpan = colsToRender - i;

                                        if (currentSubStyle.applyToLabels === true || currentSubStyle.labelStyle) {
                                            const activeLabelStyle = currentSubStyle.labelStyle || currentSubStyle;
                                            this.applyDynamicJsonFontOverrides(td, activeLabelStyle);
                                            if (activeLabelStyle.textColor) td.style.setProperty("color", activeLabelStyle.textColor, "important");
                                            if (activeLabelStyle.backgroundColor) td.style.setProperty("background-color", activeLabelStyle.backgroundColor, "important");
                                            if (activeLabelStyle.alignment) td.style.setProperty("text-align", activeLabelStyle.alignment.toLowerCase(), "important");
                                        }
                                    } else {
                                        td.textContent = "\u00A0";
                                    }
                                } else {
                                    td.textContent = "\u00A0";
                                }
                            }
                        }
                    }

                    const isExpandedParentLocal = row.node.hasChildren && row.node.isExpanded;
                    let shouldApplyRowSubtotalStyleToLabel = false;
                    if (isCompact) {
                        if (isCurrentRowSubtotal && i === 0) shouldApplyRowSubtotalStyleToLabel = true;
                    } else {
                        if (isSubtotalRow && i === row.node.level) shouldApplyRowSubtotalStyleToLabel = true;
                        if (!isSubtotalRow && rowSubtotalPosition === "Top" && isExpandedParentLocal && i === row.node.level + 1) {
                            shouldApplyRowSubtotalStyleToLabel = true;
                        }
                    }

                    if (shouldApplyRowSubtotalStyleToLabel && (currentSubStyle.applyToLabels === true || currentSubStyle.labelStyle)) {
                        const activeLabelStyle = currentSubStyle.labelStyle || currentSubStyle;
                        this.applyDynamicJsonFontOverrides(td, activeLabelStyle);
                        if (activeLabelStyle.textColor) td.style.setProperty("color", activeLabelStyle.textColor, "important");
                        if (activeLabelStyle.backgroundColor) td.style.setProperty("background-color", activeLabelStyle.backgroundColor, "important");
                        if (activeLabelStyle.alignment) td.style.setProperty("text-align", activeLabelStyle.alignment.toLowerCase(), "important");
                    }

                    // Chặn đứng hành vi kéo giãn colSpan bậy bạ của dòng Total lên cột dữ liệu
                    if (this.isAutoResize && this.columnWidths[i] > 0 && (!td.colSpan || td.colSpan <= 1)) {
                        td.style.setProperty("width", `${this.columnWidths[i]}px`, "important");
                        td.style.setProperty("min-width", `${this.columnWidths[i]}px`, "important");
                        td.style.setProperty("max-width", `${this.columnWidths[i]}px`, "important");
                    }

                    tr.appendChild(td);
                }

                // ─── PHẦN 2: DỰNG CÁC Ô SỐ GIÁ TRỊ (VALUE CELLS PHÍA SAU) ───
                leaves.forEach((leaf, leafIdx) => {
                    const td = document.createElement("td");
                    td.className = isCurrentRowSubtotal ? "pm-value-cell pm-subtotal-cell" : "pm-value-cell";
                    applyGridStyles(td);

                    const src = valueSources[leaf.valueSourceIndex];
                    const currentMeasureName = src ? src.displayName : "";
                    const measuresConfig = parsedJsonConfig?.measures || {};
                    const globalJsonStyle = measuresConfig["*"] || {};
                    const specificJsonStyle = measuresConfig[currentMeasureName] || {};
                    const measureStyle = { ...globalJsonStyle, ...specificJsonStyle };

                    const leafPath = (leaf as any).path || [];
                    const isColumnTotal = leafPath.includes("Total");
                    const isColumnGrandTotal = isColumnTotal && leafPath[0] === "Total";
                    const isColumnSubtotal = isColumnTotal && leafPath[0] !== "Total";

                    let totalStyle: any = null;
                    if (isCurrentRowSubtotal) {
                        totalStyle = currentSubStyle;
                    }
                    if (isColumnSubtotal) {
                        totalStyle = parsedJsonConfig?.subtotals?.columnSubtotals || totalStyle;
                    }
                    if (isColumnGrandTotal) {
                        totalStyle = parsedJsonConfig?.grandTotals?.columnGrandTotal || totalStyle;
                    }

                    // 🚀 CHỈ ÁP DỤNG MÀU SẮC, UNDERLINE TỪ JSON WORKSPACE CHO RIÊNG CÁC CELL SỐ
                    if (isCurrentRowSubtotal || isColumnTotal) {
                        td.style.fontWeight = "600";
                        td.style.textAlign = "right";
                        td.style.whiteSpace = vStyle?.textWrap?.value ? "normal" : "nowrap";

                        if (totalStyle) {
                            // 🔥 FIX CHÍ MẠNG: Ép trục số của ô Subtotal đọc sâu vào valueStyle để lấy đúng màu đỏ cấp độ level
                            const activeValueStyle = totalStyle.valueStyle || totalStyle;
                            this.applyDynamicJsonFontOverrides(td, activeValueStyle);
                            if (activeValueStyle.textColor) td.style.setProperty("color", activeValueStyle.textColor, "important");
                            if (activeValueStyle.backgroundColor) td.style.setProperty("background-color", activeValueStyle.backgroundColor, "important");
                            if (activeValueStyle.alignment) td.style.setProperty("text-align", activeValueStyle.alignment.toLowerCase(), "important");
                        }
                    } else {
                        this.applyFontStyles(td, vStyle);
                        if (rowIndex % 2 === 1) {
                            td.style.color = measureStyle.alternateTextColor || measureStyle.textColor || vStyle?.alternateFontColor?.value?.value || "#5c6b73";
                            td.style.backgroundColor = measureStyle.alternateBackgroundColor || measureStyle.backgroundColor || vStyle?.alternateBackgroundColor?.value?.value || "#ffffff";
                        } else {
                            td.style.color = measureStyle.textColor || vStyle?.fontColor?.value?.value || "#5c6b73";
                            td.style.backgroundColor = measureStyle.backgroundColor || vStyle?.backgroundColor?.value?.value || "#ffffff";
                        }
                        if (measureStyle.alignment) td.style.textAlign = measureStyle.alignment.toLowerCase();
                        this.applyDynamicJsonFontOverrides(td, measureStyle);
                    }

                    const rawValue = row.node.displayValues[leaf.index];

                    if (!isCurrentRowSubtotal && !isColumnTotal && measureStyle.conditionalFormatting) {
                        const minMax = leafMinMaxValues[leafIdx] || { min: 0, max: 0 };
                        this.applyConditionalFormatting(td, rawValue, measureStyle.conditionalFormatting, minMax.min, minMax.max);
                    }

                    // 🚀 KHẮC PHỤC: Nếu showSubtotal = false ở vị trí Top, ẩn sạch giá trị ô số (Trống tuyệt đối)
                    const isTopSubtotalOff = (rowSubtotalPosition === "Top" && row.node.hasChildren && row.node.isExpanded && currentSubStyle?.showSubtotal === false);

                    // Hòa trộn cấu hình cột gốc vào ô tổng phụ để bảo toàn quy cách định dạng thập phân và đơn vị rút gọn
                    const activeFormatStyle = (isCurrentRowSubtotal || isColumnTotal)
                        ? { ...measureStyle, ...((totalStyle || {})?.valueStyle || totalStyle || {}) }
                        : measureStyle;
                    const formattedValue = isTopSubtotalOff ? "" : this.formatValueExtended(rawValue, src, activeFormatStyle);

                    td.textContent = formattedValue;

                    // Thêm tính năng click đúp để Copy nhanh giá trị ô
                    td.title = "Double-click to copy value";
                    td.ondblclick = (e) => {
                        e.stopPropagation();
                        if (formattedValue) {
                            navigator.clipboard.writeText(formattedValue).then(() => {
                                // Hiệu ứng nhấp nháy xanh nhẹ báo hiệu copy thành công
                                const originalBg = td.style.backgroundColor;
                                td.style.setProperty("background-color", "#bbf7d0", "important");
                                setTimeout(() => {
                                    td.style.backgroundColor = originalBg;
                                }, 400);
                            });
                        }
                    };

                    const nodeIdentity = row.node.identity;
                    if (this.tooltipServiceWrapper && !isCurrentRowSubtotal) {
                        this.tooltipServiceWrapper.addTooltip(
                            d3.select(td),
                            () => [{ displayName: currentMeasureName || "Measure", value: formattedValue }],
                            nodeIdentity ? () => nodeIdentity : undefined
                        );
                    }
                    tr.appendChild(td);
                });

                tableFragment.appendChild(tr);
            });

            // Tổng ngang Grand Total của luồng Native
            // 🚀 ĐIỀU HƯỚNG GRAND TOTAL HÀNG ĐỘNG (MA TRẬN NGANG):
            // 🚀 ĐIỀU HƯỚNG VÀ ẨN HIỆN GRAND TOTAL HÀNG ĐỘNG (MA TRẬN NGANG):
            // Tổng ngang Grand Total của luồng Native (Tự động ẩn hoàn toàn nếu đang lọc nâng cao)
            // 🚀 ĐIỀU HƯỚNG VÀ ẨN HIỆN GRAND TOTAL HÀNG ĐỘNG (MA TRẬN NGANG):
            const showRowGrandTotalHorizontal = parsedJsonConfig?.grandTotals?.rowGrandTotal?.showGrandTotal !== false;
            // 🌟 THÊM MỚI: Định nghĩa biến quét trạng thái từ khóa của các ô tìm kiếm hàng nội bộ
            const isLocalRowFilteringActive = this.rowFilters && Array.from(this.rowFilters.values()).some(f => (f.value && f.value.trim() !== "") || f.operator === "Blank" || f.operator === "Not blank");

            // 🌟 CẬP NHẬT: Thêm điều kiện ẩn hàng tổng ngang nếu tìm kiếm nội bộ đang hoạt động (&& !isLocalRowFilteringActive)
            if (showRowGrandTotalHorizontal && !(this.advancedFilterScript && this.advancedFilterScript.trim() !== "") && !isLocalRowFilteringActive) {
                const gtRowPos = String(parsedJsonConfig?.grandTotals?.rowGrandTotal?.position || "Bottom").trim().toLowerCase();
                const grandTotalRowEl = this.buildGrandTotalRow(valueSources, formattingSettings, dataParser.grandTotalValues, leaves, colsToRender, parsedJsonConfig);

                if (gtRowPos === "top") {
                    tableFragment.insertBefore(grandTotalRowEl, tableFragment.firstChild); // Đẩy lên dòng đầu tiên của bảng
                } else {
                    tableFragment.appendChild(grandTotalRowEl); // Giữ ở dưới cùng như cũ
                }
            }
        }

        while (this.tbodyEl.firstChild) {
            this.tbodyEl.removeChild(this.tbodyEl.firstChild);
        }
        this.tbodyEl.appendChild(tableFragment);

        // Kích hoạt tính toán lại mạng lưới tọa độ ghim cố định phân tầng
        requestAnimationFrame(() => {
            this.recalculateStickyOffsets();
        });
    }

    // 🌟 HÀM TÍNH TOÁN LẠI TỌA ĐỘ GHIM CHỐNG TRÔI KHI CÁC CỘT THAY ĐỔI CỠ PIXEL
    public recalculateStickyOffsets(): void {
        let accumulatedLeft = 0;
        const rowCorners = this.theadEl.querySelectorAll("tr:first-child .pm-row-corner");
        const table = this.target.querySelector(".pm-table") as HTMLElement;

        rowCorners.forEach((th: any, i: number) => {
            th.style.setProperty("position", "sticky", "important");
            th.style.setProperty("left", `${accumulatedLeft}px`, "important");
            // ⚡ CẬP NHẬT SIÊU TỐC: Chỉ đổi đúng 1 dòng biến CSS, trình duyệt tự động trượt thẳng hàng ngàn row trong 0.1ms
            if (table) {
                table.style.setProperty(`--pm-sticky-left-${i}`, `${accumulatedLeft}px`);
            }
            accumulatedLeft += th.offsetWidth;
        });

        // 🚀 CẬP NHẬT: Đo và gán chiều cao thực tế của thead lên CSS Variable để làm mốc sticky top cho các ô td dữ liệu trượt dọc
        if (table && this.theadEl) {
            table.style.setProperty("--pm-thead-height", `${this.theadEl.offsetHeight}px`);
        }

        let rowHeadersWidth = 0;
        const firstRowCorners = this.theadEl.querySelectorAll("tr:first-child .pm-row-corner");
        firstRowCorners.forEach((corner: any) => {
            rowHeadersWidth += corner.offsetWidth;
        });

        // NEW CODE - Khôi phục khung sticky th chuẩn của bạn, vá lỗi lẹm chữ Level 1 bằng padding đệm
        const mergedCols = this.theadEl.querySelectorAll(".pm-col-dim-value");

        // Xác định dòng đầu tiên của thead để làm cột mốc định vị Level 1
        const firstRowEl = this.theadEl.querySelector("tr:first-child");
        const allRowsInThead = Array.from(this.theadEl.querySelectorAll("tr"));

        // ==========================================
        // ⚡ ĐOẠN CODE MỚI (CẬP NHẬT HOÀN CHỈNH TRONG RENDERER.TS)
        // ==========================================
        mergedCols.forEach((th: any) => {
            // SỬA LỖI SCROLL Ô TỔNG CỘT: Chỉ giải phóng ghim khi ô tổng đứng đơn lẻ (colSpan === 1)
            // Nếu ô tổng gộp nhiều cột giá trị (colSpan > 1), cho phép chạy tiếp xuống dưới để nhận cấu hình "position: sticky" giúp chữ tự động trượt nổi (float) theo thanh cuộn ngang trong phạm vi khối của nó.
            if (th.classList.contains("pm-col-total-header") && th.colSpan === 1) {
                const rowIndex = allRowsInThead.indexOf(th.parentElement);
                const computedZIndex = 25 - (rowIndex >= 0 ? rowIndex : 0);

                th.style.setProperty("position", "relative", "important"); // Dùng relative để kích hoạt ngữ cảnh định vị giúp z-index có hiệu lực
                th.style.removeProperty("left"); // Không ghim biên trái để cuộn ngang tự do theo cột dữ liệu
                th.style.setProperty("z-index", computedZIndex.toString(), "important"); // Ép nổi lên tầng trên cùng để không bị che khuất chữ
                return;
            }

            if (th.colSpan > 1) {
                // Tính toán z-index phân tầng giảm dần theo cấp độ hàng (Row cao hơn sẽ lớn hơn) để bảo vệ diện tích rowSpan không bị đè khuất
                const rowIndex = allRowsInThead.indexOf(th.parentElement);
                const computedZIndex = 25 - (rowIndex >= 0 ? rowIndex : 0);

                // 🔥 KHỒI PHỤC CHUẨN: Giữ cố định thuộc tính sticky cho TẤT CẢ các cấp th để không bị lướt qua ngay từ đầu
                th.style.setProperty("position", "sticky", "important");
                th.style.setProperty("left", `${rowHeadersWidth}px`, "important");
                th.style.setProperty("z-index", computedZIndex.toString(), "important"); // Đảm bảo nổi trên các cell số liệu khi cuộn lướt qua

                const currentAlign = th.style.textAlign || "left";
                th.style.setProperty("text-align", currentAlign, "important");
                th.style.setProperty("overflow", "visible", "important");

                const wrap = th.querySelector("div");
                if (wrap) {
                    wrap.style.setProperty("display", "flex", "important");

                    // Ép nội dung chữ luôn dồn về vách trái của vùng sticky hiển thị để không bao giờ bị khuất chữ
                    wrap.style.setProperty("justify-content", "flex-start", "important");
                    wrap.style.setProperty("width", "100%", "important");

                    // 🔥 SỬA TRIỆT ĐỂ LỖI LEVEL 1 BỊ LẸM CHỮ (/ALID):
                    // Nếu ô th thuộc hàng đầu tiên (Level 1), ta tiêm thêm 4px padding-left để đẩy chữ V 
                    // thoát ra khỏi tầm che khuất của đường biên ô góc cố định một cách an toàn.
                    if (th.parentElement === firstRowEl) {
                        wrap.style.setProperty("padding-left", "4px", "important");
                    } else {
                        wrap.style.removeProperty("padding-left");
                    }

                    const stickyTextBox = wrap.querySelector(".pm-sticky-col-text") as HTMLElement;
                    if (stickyTextBox) {
                        // Giữ nguyên trạng thái static hoàn hảo theo đúng khúc code chuẩn của bạn
                        stickyTextBox.style.position = "static";
                    }
                }
            }
        });

        // 🔄 PHÁ VỠ BỨC TƯỜNG MAX-CONTENT: Ép cứng tổng kích thước thực tế lên thẻ Table để mở khóa tính năng co cụm sâu
        if (table && table.style.tableLayout === "fixed") {
            const totalWidth = this.columnWidths.reduce((sum, w) => sum + (w > 0 ? w : 0), 0);
            if (totalWidth > 0) {
                table.style.setProperty("width", `${totalWidth}px`, "important");
                table.style.setProperty("min-width", `${totalWidth}px`, "important");
            }
        }
    }

    private addColResizer(th: HTMLElement, initialColIdx: number, colgroupEl: HTMLElement): void {
        th.style.setProperty("position", "relative", "important");
        th.style.setProperty("cursor", "default", "important");

        const oldResizer = th.querySelector(".pm-col-resizer");
        if (oldResizer) oldResizer.remove();

        const resizer = document.createElement("div");
        resizer.className = "pm-col-resizer";

        // Khóa resizer về đúng hình thể dải dọc 6px biên phải
        resizer.style.setProperty("position", "absolute", "important");
        resizer.style.setProperty("right", "0px", "important");
        resizer.style.setProperty("left", "auto", "important");
        resizer.style.setProperty("top", "0px", "important");
        resizer.style.setProperty("bottom", "0px", "important");
        resizer.style.setProperty("width", "6px", "important");
        resizer.style.setProperty("z-index", "50", "important");
        resizer.style.setProperty("cursor", "col-resize", "important");

        // Mặc định khóa xuyên thấu để triệt tiêu hoàn toàn lỗi nhận diện bậy của trình duyệt
        resizer.style.setProperty("pointer-events", "none", "important");

        // 🎯 BỘ ĐO TOẠ ĐỘ LIÊN TẦNG DỰ PHÒNG:
        // Theo dõi chuột dịch chuyển trên ô gộp, lấy mốc tọa độ thực tế của ô Measure tự do ở hàng cuối cùng làm chuẩn biên
        th.onmousemove = (e: MouseEvent) => {
            const firstRow = this.theadEl.querySelector("tr:first-child");
            const totalRowHeaderCols = firstRow ? firstRow.querySelectorAll(".pm-row-corner").length : 0;
            const targetColIdx = th.dataset.colIdx ? parseInt(th.dataset.colIdx) : initialColIdx;

            // Nếu là ô đơn lẻ hoặc ô góc hàng, không bị dính bug Chrome, mở cho tương tác tự nhiên
            if (th.classList.contains("pm-row-corner") || !(th.getAttribute("colSpan") && parseInt(th.getAttribute("colSpan")!) > 1)) {
                th.style.setProperty("cursor", "default", "important");
                resizer.style.setProperty("pointer-events", "auto", "important");
                return;
            }

            const lastRow = this.theadEl.querySelector("tr:last-child");
            if (!lastRow) return;

            // Lấy ô con tương ứng ở hàng cuối cùng (ô này không bị sticky ngang nên di chuyển toạ độ chuẩn xác 100%)
            const dataColIdx = targetColIdx - totalRowHeaderCols;
            const correspondingCell = lastRow.children[dataColIdx] as HTMLElement;

            if (correspondingCell) {
                const trueRightGridline = correspondingCell.getBoundingClientRect().right;
                const distance = Math.abs(e.clientX - trueRightGridline);

                // Chỉ kích hoạt con trỏ resize khi chuột nằm trong phạm vi 6px của đường lưới thực tế
                if (distance <= 6) {
                    th.style.setProperty("cursor", "col-resize", "important");
                    resizer.style.setProperty("pointer-events", "auto", "important");
                } else {
                    th.style.setProperty("cursor", "default", "important");
                    resizer.style.setProperty("pointer-events", "none", "important");
                }
            }
        };

        th.onmouseleave = () => {
            th.style.setProperty("cursor", "default", "important");
            resizer.style.setProperty("pointer-events", "none", "important");
        };

        resizer.onclick = (e) => {
            e.stopPropagation();
            e.preventDefault();
        };

        // 🛠️ CHỨC NĂNG 1: KÉO THẢ TỊNH TIẾN KÍCH THƯỚC QUA CHUỘT (DRAG & DROP)
        // Toàn bộ logic xử lý tính toán pixel kéo thả nguyên bản của ông được giữ vẹn nguyên 100%
        resizer.onmousedown = (e: MouseEvent) => {
            e.preventDefault();
            e.stopPropagation();

            const table = this.target.querySelector(".pm-table") as HTMLTableElement;
            const cols = colgroupEl.children;

            const firstRow = this.theadEl.querySelector("tr:first-child");
            const lastRow = this.theadEl.querySelector("tr:last-child");

            if (table && table.style.tableLayout !== "fixed" && firstRow && lastRow) {
                const totalColumnsCount = cols.length;
                const totalRowHeaderCols = firstRow.querySelectorAll(".pm-row-corner").length;

                const rowCorners = firstRow.querySelectorAll(".pm-row-corner");
                rowCorners.forEach((cell: any, i: number) => {
                    if (i < totalRowHeaderCols) this.columnWidths[i] = cell.offsetWidth;
                });

                const lastRowCells = lastRow.children;
                let dataCellIdx = 0;
                for (let i = 0; i < lastRowCells.length; i++) {
                    const cell = lastRowCells[i] as HTMLElement;
                    if (!cell.classList.contains("pm-row-corner")) {
                        const colIdx = totalRowHeaderCols + dataCellIdx;
                        if (colIdx < totalColumnsCount) this.columnWidths[colIdx] = cell.offsetWidth;
                        dataCellIdx++;
                    }
                }

                for (let c = 0; c < totalColumnsCount; c++) {
                    const colEl = cols[c] as HTMLElement;
                    if (colEl && this.columnWidths[c] > 0) {
                        colEl.style.width = `${this.columnWidths[c]}px`;
                        colEl.style.minWidth = `${this.columnWidths[c]}px`;
                        colEl.style.maxWidth = `${this.columnWidths[c]}px`;
                    }
                }

                table.style.tableLayout = "fixed";
                this.recalculateStickyOffsets();
            }

            const targetColIdx = th.dataset.colIdx ? parseInt(th.dataset.colIdx) : initialColIdx;
            const startX = e.clientX;

            const colEl = cols[targetColIdx] as HTMLElement;
            if (!colEl) return;

            const startWidth = this.columnWidths[targetColIdx] > 0 ? this.columnWidths[targetColIdx] : colEl.offsetWidth;

            resizer.classList.add("dragging");
            let hasMoved = false;

            const onMouseMove = (ev: MouseEvent) => {
                ev.preventDefault();
                const deltaX = ev.clientX - startX;
                if (Math.abs(deltaX) > 2) {
                    this.isResizing = true;
                    hasMoved = true;

                    if (this.isAutoResize) {
                        this.isAutoResize = false;
                        if (this.onManualResize) this.onManualResize();
                    }
                }

                const newWidth = Math.max(15, startWidth + deltaX);
                this.columnWidths[targetColIdx] = newWidth;

                colEl.style.width = `${newWidth}px`;
                colEl.style.minWidth = `${newWidth}px`;
                colEl.style.maxWidth = `${newWidth}px`;

                this.recalculateStickyOffsets();
            };

            const onMouseUp = () => {
                resizer.classList.remove("dragging");
                window.removeEventListener("mousemove", onMouseMove);
                window.removeEventListener("mouseup", onMouseUp);

                if (hasMoved) {
                    setTimeout(() => { this.isResizing = false; }, 50);
                } else {
                    this.isResizing = false;
                }
            };

            window.addEventListener("mousemove", onMouseMove);
            window.addEventListener("mouseup", onMouseUp);
        };

        th.appendChild(resizer);
    }

    private buildGrandTotalRow(
        sources: any[],
        formattingSettings: VisualFormattingSettingsModel,
        grandTotalValues: (number | null)[],
        leaves: any[],
        rowHeaderCols: number,
        parsedJsonConfig?: any
    ): HTMLTableRowElement {
        const grid = formattingSettings.gridCard;
        const hGridEnabled = !!grid?.horizontalGridLines?.value;
        const hGridColor = grid?.horizontalGridLinesColor?.value?.value || "#e2e8f0";
        const hGridWidth = grid?.horizontalGridLinesWidth?.value !== undefined ? `${grid.horizontalGridLinesWidth.value}px` : "1px";

        const vGridEnabled = !!grid?.verticalGridLines?.value;
        const vGridColor = grid?.verticalGridLinesColor?.value?.value || "#e2e8f0";
        const vGridWidth = grid?.verticalGridLinesWidth?.value !== undefined ? `${grid.verticalGridLinesWidth.value}px` : "1px";

        const paddingVal = grid?.rowPadding?.value !== undefined ? `${grid.rowPadding.value}px` : "4px";

        const applyGridStyles = (el: HTMLElement) => {
            el.style.paddingTop = paddingVal;
            el.style.paddingBottom = paddingVal;
            el.style.height = "auto";
            el.style.lineHeight = "normal";

            const shadows: string[] = [];
            if (hGridEnabled) shadows.push(`inset 0 -${hGridWidth} 0 0 ${hGridColor}`);
            if (vGridEnabled) shadows.push(`inset -${vGridWidth} 0 0 0 ${vGridColor}`);

            el.style.boxShadow = shadows.length > 0 ? shadows.join(", ") : "none";
            el.style.border = "none";
        };

        const tr = document.createElement("tr");
        tr.className = "pm-grand-total-row";

        const gtStyle = parsedJsonConfig?.grandTotals?.rowGrandTotal || {};
        const rStyle = formattingSettings.rowHeadersCard;

        // Trích xuất nhánh labelStyle riêng biệt cho phần chữ của Grand Total
        const activeGtLabelStyle = gtStyle.labelStyle || gtStyle;

        // Lấy thông tin vị trí từ cấu hình JSON Workspace để điều hướng mốc ghim cố định
        const gtRowPos = String(gtStyle.position || "Bottom").trim().toLowerCase();

        for (let i = 0; i < rowHeaderCols; i++) {
            if (i > 0) continue; // 🌟 GIẢI PHÁP GỘP NGANG: Bỏ qua cột i > 0 để dồn toàn bộ vào colSpan ở cột i = 0 giống như luồng switch dọc

            const td = document.createElement("td");
            td.colSpan = rowHeaderCols; // Gộp ngang trọn vẹn toàn bộ các cột danh mục hàng
            td.className = "pm-grand-total-cell";
            td.classList.add(`pm-row-header-col-${i}`);

            td.style.setProperty("position", "sticky", "important");
            td.style.setProperty("left", "0px", "important"); // Khóa cứng điểm neo ghim ở vách trái 0px

            // 🔥 SỬA LỖI ĐÈ DÒNG: Nếu Grand Total ở trên đầu, chỉ ghim ngang (left), bỏ ghim dọc (top) để nhường không gian cho dòng thường float
            if (gtRowPos === "top") {
                td.style.setProperty("z-index", "15", "important"); // Hạ z-index bằng dòng thường để cuộn trượt tự nhiên dưới header
            } else {
                td.style.setProperty("bottom", "0px", "important"); // Nếu dưới đáy (Bottom) thì giữ nguyên ghim cứng
                td.style.setProperty("z-index", "25", "important");
            }

            td.style.setProperty("padding", "0 10px", "important");
            td.style.setProperty("vertical-align", "middle", "important");

            td.textContent = gtStyle.subtotalLabel || "Grand Total";
            td.style.textAlign = "left";

            applyGridStyles(td);

            if (rStyle) {
                this.applyFontStyles(td, rStyle);
                if (rStyle.fontColor?.value?.value) td.style.color = rStyle.fontColor.value.value;
                if (rStyle.backgroundColor?.value?.value) td.style.backgroundColor = rStyle.backgroundColor.value.value;
            }
            td.style.fontWeight = "700";

            // Áp dụng định dạng nâng cao lên ô nhãn chữ nếu được cấu hình labelStyle độc lập
            if (gtStyle.applyToLabels === true || gtStyle.labelStyle) {
                if (activeGtLabelStyle.backgroundColor) td.style.backgroundColor = activeGtLabelStyle.backgroundColor;
                if (activeGtLabelStyle.textColor) td.style.color = activeGtLabelStyle.textColor;
                if (activeGtLabelStyle.fontFamily) td.style.fontFamily = activeGtLabelStyle.fontFamily;
                if (activeGtLabelStyle.fontSize) td.style.fontSize = typeof activeGtLabelStyle.fontSize === 'number' ? activeGtLabelStyle.fontSize + "pt" : activeGtLabelStyle.fontSize;
                td.style.fontWeight = activeGtLabelStyle.bold !== undefined ? (activeGtLabelStyle.bold ? "bold" : "normal") : "700";
                if (activeGtLabelStyle.italic !== undefined) td.style.fontStyle = activeGtLabelStyle.italic ? "italic" : "normal";
                if (activeGtLabelStyle.underline !== undefined) td.style.textDecoration = activeGtLabelStyle.underline ? "underline" : "none";
                if (activeGtLabelStyle.alignment) td.style.textAlign = activeGtLabelStyle.alignment.toLowerCase();
            }
            tr.appendChild(td);
        }

        const vStyle = formattingSettings.valuesCard;

        leaves.forEach(leaf => {
            const td = document.createElement("td");
            td.className = "pm-value-cell pm-grand-total-cell";
            applyGridStyles(td);

            // 🔥 SỬA LỖI ĐÈ DÒNG CELL SỐ: Nếu Grand Total ở trên đầu, bỏ ghim dọc để ô số cuộn trượt tự nhiên theo luồng bảng
            if (gtRowPos === "top") {
                td.style.setProperty("z-index", "5", "important");
            } else {
                td.style.setProperty("position", "sticky", "important");
                td.style.setProperty("bottom", "0px", "important");
                td.style.setProperty("z-index", "20", "important");
            }
            const val = grandTotalValues && grandTotalValues[leaf.index] !== undefined ? grandTotalValues[leaf.index] : null;

            const leafPath = (leaf as any).path || [];
            const isColumnTotal = leafPath.includes("Total");
            const isColumnGrandTotal = isColumnTotal && leafPath[0] === "Total";
            const isColumnSubtotal = isColumnTotal && leafPath[0] !== "Total";

            let totalStyle: any = null;
            if (isColumnSubtotal) {
                totalStyle = parsedJsonConfig?.subtotals?.columnSubtotals || totalStyle;
            }
            totalStyle = parsedJsonConfig?.grandTotals?.rowGrandTotal || totalStyle;
            if (isColumnGrandTotal) {
                totalStyle = parsedJsonConfig?.grandTotals?.columnGrandTotal || totalStyle;
            }

            // Trích xuất nhánh valueStyle riêng biệt cho phần số của Grand Total
            const activeStyle = totalStyle || gtStyle || {};
            const activeValueStyle = activeStyle.valueStyle || activeStyle;

            // Hòa trộn đồng bộ cấu hình số thập phân cột gốc cho ô tổng lớn Grand Total hàng ngang
            const srcCol = sources[leaf.valueSourceIndex];
            const currentMeasureName = srcCol ? srcCol.displayName : "";
            const measuresConfig = parsedJsonConfig?.measures || {};
            const globalJsonStyle = measuresConfig["*"] || {};
            const specificJsonStyle = measuresConfig[currentMeasureName] || {};
            const measureStyle = { ...globalJsonStyle, ...specificJsonStyle };
            const combinedFormatStyle = { ...measureStyle, ...activeValueStyle };

            td.textContent = this.formatValueExtended(val, srcCol, combinedFormatStyle);

            // SỬA LỖI ĐỒNG BỘ: Hòa trộn cấu hình riêng của từng Measure từ JSON Workspace vào ô giá trị Grand Total ngang
            const combinedCellStyle = { ...measureStyle, ...activeValueStyle };
            td.style.fontWeight = "700";
            td.style.whiteSpace = vStyle?.textWrap?.value ? "normal" : "nowrap";

            this.applyDynamicJsonFontOverrides(td, combinedCellStyle);

            tr.appendChild(td);
        });
        return tr;
    }

    private formatValueExtended(val: any, src?: powerbi.DataViewMetadataColumn, measureStyle?: any): string {
        if (val === null || val === undefined) return "";
        let formatString = src?.format || "";

        let unitValue: number | undefined = undefined;
        let precision: number | undefined = undefined;

        if (measureStyle) {
            const unitStr = measureStyle.displayUnits;
            if (unitStr === "Thousands" || unitStr === "K") unitValue = 1000;
            else if (unitStr === "Millions" || unitStr === "M") unitValue = 1000000;
            else if (unitStr === "Billions" || unitStr === "B") unitValue = 1000000000;
            else if (unitStr === "Trillions" || unitStr === "T") unitValue = 1000000000000;

            if (measureStyle.decimalPlaces !== null && measureStyle.decimalPlaces !== undefined) {
                precision = measureStyle.decimalPlaces;
            }
        }

        // NÂNG CẤP CHÍ MẠNG: Nếu người dùng định nghĩa số chữ số thập phân (decimalPlaces),
        // chủ động tái cấu trúc lại chuỗi mặt nạ định dạng để đè bẹp giới hạn làm tròn số nguyên của hệ thống gốc.
        if (precision !== undefined) {
            const isPercent = formatString.includes("%");
            let baseMask = "#,0";
            if (precision > 0) {
                baseMask += "." + "0".repeat(precision);
            }
            formatString = isPercent ? baseMask + "%" : baseMask;
        } else if (!formatString || formatString.trim() === "") {
            // Fallback bảo vệ mặc định cho cột ảo/cột trống
            formatString = "#,0.00";
        }

        const formatOptions: any = {
            format: formatString,
            allowFormatBeautification: true,
            cultureSelector: this.host?.locale
        };
        if (unitValue !== undefined) formatOptions.value = unitValue;
        if (precision !== undefined) formatOptions.precision = precision;

        const formatter = valueFormatter.create(formatOptions);
        return formatter.format(val);
    }
}