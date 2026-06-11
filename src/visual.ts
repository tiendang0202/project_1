"use strict";

import powerbi from "powerbi-visuals-api";
import { FormattingSettingsService } from "powerbi-visuals-utils-formattingmodel";
// @ts-ignore
import "../style/visual.less";

import VisualConstructorOptions = powerbi.extensibility.visual.VisualConstructorOptions;
import VisualUpdateOptions = powerbi.extensibility.visual.VisualUpdateOptions;
import IVisual = powerbi.extensibility.visual.IVisual;
import DataView = powerbi.DataView;
import DataViewMatrix = powerbi.DataViewMatrix;
import IVisualHost = powerbi.extensibility.visual.IVisualHost;
import ISelectionManager = powerbi.extensibility.ISelectionManager;

import { VisualFormattingSettingsModel } from "./settings";
import { TreeNode } from "./models";
import { DataParser } from "./dataParser";
import { Renderer } from "./renderer";
import { createTooltipServiceWrapper, ITooltipServiceWrapper } from "powerbi-visuals-utils-tooltiputils";

export interface SortRule {
    type: "row-dim" | "col-dim" | "measure-total" | "measure-detail";
    index: number;
    direction: "asc" | "desc";
}

export class Visual implements IVisual {
    private backdrop!: HTMLElement;
    private host!: IVisualHost;
    private formattingSettings!: VisualFormattingSettingsModel;

    // CHÈN VÀO ĐÂY: Khai báo mảng chứa các nút toolbar
    private toolbarItems: HTMLElement[] = [];
    private formattingSettingsService!: FormattingSettingsService;

    private dataParser!: DataParser;
    private renderer!: Renderer;
    private selectionManager!: ISelectionManager;
    private tooltipServiceWrapper!: ITooltipServiceWrapper;

    private collapsedKeys: Set<string> = new Set();
    private collapsedColKeys: Set<string> = new Set();
    private measureOrder: number[] = [];
    private lastMatrix: DataViewMatrix | null = null;
    private treeRoots: TreeNode[] = [];
    private sortPopup!: HTMLElement;
    private checkFixPopup!: HTMLElement;
    private isSortTotalExpanded: boolean = true;  // Mặc định hiển thị mở Khung số tổng
    private isSortDetailExpanded: boolean = true; // Mặc định hiển thị mở Khung chi tiết cột
    private jsonWorkspacePopup!: HTMLElement;
    private virtualMeasuresPopup!: HTMLElement; // 🧮 THÊM MỚI: Khai báo DOM popup cho Measure ảo tách riêng
    private advancedFilterPopup!: HTMLElement; // Khai báo DOM popup lọc nâng cao
    private reorderPopup!: HTMLElement; // ⇄ THÊM MỚI: Khai báo thực thể DOM cho cửa sổ Reorder Measures
    private advancedFilterScript: string = ""; // Khai báo chuỗi lưu script truy vấn
    private lastAppliedTemplate: string = "Custom"; // Theo dõi trạng thái template mẫu đang chạy

    private sortQueue: SortRule[] = [];
    private viewLevel: number = -1;
    private isAutoResize: boolean = true; // Biến quản lý trạng thái lưu ngầm
    private btnAutoResize!: HTMLButtonElement; // Quản lý dom của nút bấm thay đổi giao diện
    private btnAdvancedFilter!: HTMLButtonElement; // 🔍 THÊM MỚI: Quản lý DOM nút Advanced Filter trạng thái ngoài
    private btnSortAdvanced!: HTMLButtonElement; // ⇅ THÊM MỚI: Quản lý thuộc tính nút Sort Advanced toàn cục
    private btnReorderMeasures!: HTMLButtonElement; // ⇄ THÊM MỚI: Quản lý thuộc tính nút Reorder Measures toàn cục
    private btnJsonWorkspace!: HTMLButtonElement; // <> THÊM MỚI: Quản lý thuộc tính nút JSON Workspace toàn cục

    private isSortAdvancedActive: boolean = true;
    private isReorderMeasuresActive: boolean = true;
    private sortAdvancedToggleSwitch!: HTMLElement;
    private sortAdvancedToggleCircle!: HTMLElement;
    private reorderMeasuresToggleSwitch!: HTMLElement;
    private reorderMeasuresToggleCircle!: HTMLElement;
    private toolbarToggleSwitch!: HTMLElement; // 🌟 THÊM MỚI: Quản lý dải gạt ngoài Toolbar
    private toolbarToggleCircle!: HTMLElement; // 🌟 THÊM MỚI: Quản lý con chạy dải gạt ngoài Toolbar

    // 🧮 THÊM MỚI: Thực thể điều khiển dải gạt On/Off trực tiếp của Measure ảo trên thanh công cụ
    private isVirtualMeasuresActive: boolean = true;
    private btnVirtualMeasuresToolbar!: HTMLButtonElement;
    private virtualToggleSwitch!: HTMLElement;
    private virtualToggleCircle!: HTMLElement;

    // Khai báo duy nhất một mảng quản lý các phần tử để tính toán co dãn

    private metaRows: string[] = [];
    private metaCols: string[] = [];
    private metaValues: string[] = [];

    public parsedJsonConfig: any = {};
    private prevPaneValues: any = null;
    private isSyncingFromJson: boolean = false;

    constructor(options?: VisualConstructorOptions) {
        if (!options) return;
        this.host = options.host;
        this.formattingSettingsService = new FormattingSettingsService();

        this.selectionManager = this.host.createSelectionManager();
        this.tooltipServiceWrapper = createTooltipServiceWrapper(this.host.tooltipService, options.element);

        this.dataParser = new DataParser();
        this.renderer = new Renderer(options.element);
        this.renderer.host = this.host;
        this.renderer.selectionManager = this.selectionManager;
        this.renderer.tooltipServiceWrapper = this.tooltipServiceWrapper;

        this.renderer.onToggleNode = this.toggleNode.bind(this);
        this.renderer.onSort = this.handleSort.bind(this);
        this.renderer.onToggleColumnNode = this.toggleColumnNode.bind(this);

        // Ra lệnh vẽ lại dữ liệu cây thư mục ma trận ngay lập tức khi người dùng nhập chuỗi tìm kiếm mới
        this.renderer.onFilterChange = () => {
            this.updateTreeAndRender();
        };

        // Lắng nghe sự kiện click chuột bên ngoài để thu hồi menu dropdown toán tử bộ lọc điều kiện
        document.addEventListener("click", () => {
            document.querySelectorAll(".pm-filter-op-menu").forEach((m: any) => m.classList.add("pm-hidden"));
        });

        const container = options.element.querySelector(".pm-container");
        const toolbar = options.element.querySelector(".pm-toolbar") as HTMLElement;

        if (toolbar) {
            // 🎨 Inject CSS style phẳng hiện đại (Xóa sạch màu neon cũ, đồng bộ Slate Gray)
            const styleElement = document.createElement("style");
            styleElement.textContent = `
                .pm-toolbar {
                    display: flex !important;
                    align-items: center !important;
                    gap: 8px !important;
                    padding: 6px 12px !important;
                    background-color: #ffffff !important;
                    border-bottom: 1px solid #e2e8f0 !important;
                    flex-wrap: nowrap !important;
                    /* SỬA THÀNH: overflow: visible để dropdown menu con rớt ra ngoài thoải mái, không bị nuốt chữ */
                    overflow: visible !important;
                    box-sizing: border-box !important;
                    height: 42px !important;
                    width: 100% !important;
                }
                .pm-toolbar-item-wrap {
                    display: inline-flex !important;
                    align-items: center !important;
                    background-color: #ffffff !important;
                    border: 1px solid #cbd5e1 !important;
                    border-radius: 4px !important;
                    color: #334155 !important;
                    padding: 4px 10px !important;
                    font-size: 9pt !important;
                    font-weight: 500 !important;
                    font-family: system-ui, -apple-system, sans-serif !important;
                    height: 28px !important;
                    box-sizing: border-box !important;
                    white-space: nowrap !important;
                    cursor: pointer !important;
                    gap: 6px !important;
                    user-select: none !important;
                    margin: 0 !important;
                }
                .pm-toolbar-item-wrap span {
                    color: inherit !important;
                }
                /* THÊM MỚI: Định dạng riêng biệt cho khối chứa Icon giúp tăng kích thước và căn giữa hoàn hảo */
                .pm-t-icon {
                    font-size: 11pt !important;
                    line-height: 1 !important;
                    display: inline-flex !important;
                    align-items: center !important;
                    justify-content: center !important;
                    color: inherit !important;
                }
                .pm-toolbar-item-wrap:hover {
                    background-color: #f8fafc !important;
                    border-color: #94a3b8 !important;
                }
                .pm-toolbar-switch {
                    position: relative !important;
                    width: 32px !important;
                    height: 16px !important;
                    border-radius: 8px !important;
                    transition: background 0.2s !important;
                    cursor: pointer !important;
                }
                .pm-toolbar-circle {
                    position: absolute !important;
                    top: 2px !important;
                    width: 12px !important;
                    height: 12px !important;
                    background: #ffffff !important;
                    border-radius: 50% !important;
                    transition: left 0.2s !important;
                }
                .pm-other-dropdown-wrapper {
                    position: relative !important;
                    display: inline-block !important;
                    margin-left: auto !important;
                }
                .pm-other-dropdown-content {
                    position: absolute !important;
                    top: 34px !important;
                    right: 0 !important;
                    background-color: #ffffff !important;
                    border: 1px solid #cbd5e1 !important;
                    box-shadow: 0 10px 15px -3px rgba(0,0,0,0.1) !important;
                    /* THÊM MỚI: Thọc sâu padding đệm và gap tạo khoảng cách đều đặn vuông vắn cho các khung nút con */
                    padding: 6px !important;
                    border-radius: 6px !important;
                    z-index: 5000 !important;
                    display: flex !important;
                    flex-direction: column !important;
                    gap: 6px !important;
                    min-width: 190px !important;
                    box-sizing: border-box !important;
                }
                /* THÊM MỚI: Khóa cứng lớp ẩn để đè bẹp hoàn toàn thuộc tính display: flex khi đóng dropdown */
                .pm-other-dropdown-content.pm-hidden {
                    display: none !important;
                }
                .pm-other-dropdown-content .pm-toolbar-item-wrap {
                    width: 100% !important;
                    /* THÊM MỚI: Tạo khung viền nhạt, bo góc và bọc nền chuyên nghiệp cho từng nút bấm dự phòng */
                    border: 1px solid #e2e8f0 !important;
                    border-radius: 4px !important;
                    justify-content: flex-start !important;
                    height: 30px !important;
                    padding: 6px 10px !important;
                    background-color: #f8fafc !important;
                    color: #334155 !important;
                    box-sizing: border-box !important;
                }
                .pm-other-dropdown-content .pm-toolbar-item-wrap:hover {
                    background-color: #f1f5f9 !important;
                    border-color: #cbd5e1 !important;
                    color: #1e293b !important;
                }
            `;
            options.element.appendChild(styleElement);
            toolbar.innerHTML = ""; // Xóa cấu trúc cũ

            // 1. Nút 1: Auto Size (Ưu tiên số 1)
            this.btnAutoResize = document.createElement("button");
            this.btnAutoResize.className = "pm-toolbar-item-wrap";
            this.btnAutoResize.onclick = () => {
                this.isAutoResize = !this.isAutoResize;
                this.updateAutoResizeButtonUI();
                this.updateTreeAndRender();
                this.persistInternalState();
            };

            this.renderer.onManualResize = () => {
                this.isAutoResize = false;
                this.updateAutoResizeButtonUI();
                this.persistInternalState();
            };

            // 2. Khối 2: Sort Advanced (Thành cụm tích hợp Toggle Switch)
            const sortAdvancedContainer = document.createElement("div");
            sortAdvancedContainer.className = "pm-toolbar-item-wrap";
            sortAdvancedContainer.style.cursor = "default";

            this.btnSortAdvanced = document.createElement("button");
            this.btnSortAdvanced.style.cssText = "background:none; border:none; padding:0; font-size:inherit; font-family:inherit; color:inherit; cursor:pointer;";
            this.btnSortAdvanced.innerHTML = '<span class="pm-t-icon">⇅</span> Sort Advanced';
            this.btnSortAdvanced.onclick = () => this.toggleSortPopup();

            this.sortAdvancedToggleSwitch = document.createElement("div");
            this.sortAdvancedToggleSwitch.className = "pm-toolbar-switch";
            this.sortAdvancedToggleCircle = document.createElement("div");
            this.sortAdvancedToggleCircle.className = "pm-toolbar-circle";
            this.sortAdvancedToggleSwitch.appendChild(this.sortAdvancedToggleCircle);

            this.sortAdvancedToggleSwitch.onclick = (e: MouseEvent) => {
                e.stopPropagation();
                this.isSortAdvancedActive = !this.isSortAdvancedActive;
                this.updateSortAdvancedButtonUI();
                this.updateTreeAndRender();
                this.persistInternalState();
            };
            sortAdvancedContainer.appendChild(this.btnSortAdvanced);
            sortAdvancedContainer.appendChild(this.sortAdvancedToggleSwitch);

            // 3. Nút 3: Reset Sort
            const btnResetSort = document.createElement("button");
            btnResetSort.className = "pm-toolbar-item-wrap";
            btnResetSort.innerHTML = '<span class="pm-t-icon">↻</span> Reset Sort';
            btnResetSort.onclick = () => {
                this.sortQueue = [];
                this.updateTreeAndRender();
                this.persistInternalState();
            };

            // ⇄ Khối Reorder Measures (Thành cụm tích hợp Toggle Switch)
            const reorderContainer = document.createElement("div");
            reorderContainer.className = "pm-toolbar-item-wrap";
            reorderContainer.style.cursor = "default";

            this.btnReorderMeasures = document.createElement("button");
            this.btnReorderMeasures.style.cssText = "background:none; border:none; padding:0; font-size:inherit; font-family:inherit; color:inherit; cursor:pointer;";
            this.btnReorderMeasures.innerHTML = '<span class="pm-t-icon">⇄</span> Reorder Measures';
            this.btnReorderMeasures.onclick = () => this.toggleReorderPopup();

            this.reorderMeasuresToggleSwitch = document.createElement("div");
            this.reorderMeasuresToggleSwitch.className = "pm-toolbar-switch";
            this.reorderMeasuresToggleCircle = document.createElement("div");
            this.reorderMeasuresToggleCircle.className = "pm-toolbar-circle";
            this.reorderMeasuresToggleSwitch.appendChild(this.reorderMeasuresToggleCircle);

            this.reorderMeasuresToggleSwitch.onclick = (e: MouseEvent) => {
                e.stopPropagation();
                this.isReorderMeasuresActive = !this.isReorderMeasuresActive;
                this.updateReorderMeasuresButtonUI();
                this.updateTreeAndRender();
                this.persistInternalState();
            };
            reorderContainer.appendChild(this.btnReorderMeasures);
            reorderContainer.appendChild(this.reorderMeasuresToggleSwitch);

            // 4. Khối 4: Virtual Measures
            const virtualContainer = document.createElement("div");
            virtualContainer.className = "pm-toolbar-item-wrap";
            virtualContainer.style.cursor = "default";

            this.btnVirtualMeasuresToolbar = document.createElement("button");
            this.btnVirtualMeasuresToolbar.style.cssText = "background:none; border:none; padding:0; font-size:inherit; font-family:inherit; color:inherit; cursor:pointer;";
            this.btnVirtualMeasuresToolbar.innerHTML = '<span class="pm-t-icon">ƒx</span> Virtual Measures';
            this.btnVirtualMeasuresToolbar.onclick = () => this.toggleVirtualMeasuresPopup();

            this.virtualToggleSwitch = document.createElement("div");
            this.virtualToggleSwitch.className = "pm-toolbar-switch";
            this.virtualToggleCircle = document.createElement("div");
            this.virtualToggleCircle.className = "pm-toolbar-circle";
            this.virtualToggleSwitch.appendChild(this.virtualToggleCircle);

            this.virtualToggleSwitch.onclick = (e: MouseEvent) => {
                e.stopPropagation();
                this.isVirtualMeasuresActive = !this.isVirtualMeasuresActive;
                this.updateVirtualMeasuresButtonUI();
                this.updateTreeAndRender();
                this.persistInternalState();
            };
            virtualContainer.appendChild(this.btnVirtualMeasuresToolbar);
            virtualContainer.appendChild(this.virtualToggleSwitch);

            // 5. Khối 5: Advanced Filter (Tăng size icon ⌕ qua class mới)
            const filterContainer = document.createElement("div");
            filterContainer.className = "pm-toolbar-item-wrap";
            filterContainer.style.cursor = "default";

            this.btnAdvancedFilter = document.createElement("button");
            this.btnAdvancedFilter.style.cssText = "background:none; border:none; padding:0; font-size:inherit; font-family:inherit; color:inherit; cursor:pointer;";
            this.btnAdvancedFilter.innerHTML = '<span class="pm-t-icon">⌕</span> Advanced Filter';
            this.btnAdvancedFilter.onclick = () => this.toggleAdvancedFilterPopup();

            this.toolbarToggleSwitch = document.createElement("div");
            this.toolbarToggleSwitch.className = "pm-toolbar-switch";
            this.toolbarToggleCircle = document.createElement("div");
            this.toolbarToggleCircle.className = "pm-toolbar-circle";
            this.toolbarToggleSwitch.appendChild(this.toolbarToggleCircle);

            this.toolbarToggleSwitch.onclick = (e: MouseEvent) => {
                e.stopPropagation();
                this.isAdvancedFilterActive = !this.isAdvancedFilterActive;
                this.renderer.advancedFilterScript = this.isAdvancedFilterActive ? this.advancedFilterScript : "";
                this.persistInternalState();
                this.updateAdvancedFilterButtonUI();
                this.renderer.evaluateAdvancedFilter = this.compileAdvancedFilter(this.advancedFilterScript);
                this.updateTreeAndRender();
            };
            filterContainer.appendChild(this.btnAdvancedFilter);
            filterContainer.appendChild(this.toolbarToggleSwitch);

            // 6. Nút 6: Style JSON Workspace - Đã chuyển đổi sang thuộc tính Class
            this.btnJsonWorkspace = document.createElement("button");
            this.btnJsonWorkspace.className = "pm-toolbar-item-wrap";
            this.btnJsonWorkspace.innerHTML = '<span class="pm-t-icon"><></span> Style JSON Workspace';
            this.btnJsonWorkspace.onclick = () => this.toggleJsonWorkspacePopup();

            // 7. Nút 7: Live DOM Profiler (Tăng size icon 🛠 qua class mới)
            const btnCheckFix = document.createElement("button");
            btnCheckFix.className = "pm-toolbar-item-wrap";
            btnCheckFix.innerHTML = '<span class="pm-t-icon">🛠</span> Live DOM Profiler';
            btnCheckFix.onclick = () => this.toggleCheckFixPopup();

            // 🗄️ Khởi tạo Khối gom nhóm tự động "Other" làm vùng chứa dự phòng
            const otherWrapper = document.createElement("div");
            otherWrapper.className = "pm-other-dropdown-wrapper pm-hidden";

            const btnOtherTrigger = document.createElement("button");
            btnOtherTrigger.className = "pm-toolbar-item-wrap";
            btnOtherTrigger.style.backgroundColor = "#f8fafc";
            btnOtherTrigger.innerHTML = '<span class="pm-t-icon">☰</span> Other <span style="font-size:7pt; color:inherit; margin-left:4px;">▼</span>';

            const otherContent = document.createElement("div");
            otherContent.className = "pm-other-dropdown-content pm-hidden";
            otherWrapper.appendChild(btnOtherTrigger);
            otherWrapper.appendChild(otherContent);

            btnOtherTrigger.onclick = (e) => {
                e.stopPropagation();
                otherContent.classList.toggle("pm-hidden");
            };
            document.addEventListener("click", () => otherContent.classList.add("pm-hidden"));
            otherContent.onclick = (e) => e.stopPropagation();

            // Sắp xếp mảng lưu vết theo đúng thứ tự ưu tiên từ trái qua phải bao gồm các container chứa Toggle Switch mới
            this.toolbarItems = [
                this.btnAutoResize,
                sortAdvancedContainer,
                btnResetSort,
                reorderContainer,
                virtualContainer,
                filterContainer,
                this.btnJsonWorkspace,
                btnCheckFix
            ];

            // Dàn phẳng các nút lên thanh công cụ
            this.toolbarItems.forEach((item: HTMLElement) => toolbar.appendChild(item));
            toolbar.appendChild(otherWrapper);

            // Đăng ký ResizeObserver để tự động tính toán co cụm dồn nút thời gian thực
            if (typeof ResizeObserver !== "undefined") {
                const ro = new ResizeObserver(() => this.adjustToolbarOverflow());
                ro.observe(toolbar);
            }

            this.updateAutoResizeButtonUI();
            this.updateAdvancedFilterButtonUI();
            this.updateVirtualMeasuresButtonUI();
        }

        if (container) {
            this.backdrop = document.createElement("div");
            this.backdrop.className = "pm-modal-backdrop pm-hidden";
            container.appendChild(this.backdrop);

            this.sortPopup = document.createElement("div");
            this.sortPopup.className = "pm-reorder-popup pm-hidden";
            this.sortPopup.style.width = "680px";
            container.appendChild(this.sortPopup);

            this.checkFixPopup = document.createElement("div");
            this.checkFixPopup.className = "pm-reorder-popup pm-hidden";
            this.checkFixPopup.style.width = "560px";
            this.checkFixPopup.style.backgroundColor = "#ffffff";
            container.appendChild(this.checkFixPopup);

            this.jsonWorkspacePopup = document.createElement("div");
            this.jsonWorkspacePopup.className = "pm-reorder-popup pm-hidden";
            this.jsonWorkspacePopup.style.width = "920px";
            this.jsonWorkspacePopup.style.height = "560px";
            this.jsonWorkspacePopup.style.backgroundColor = "#ffffff";
            container.appendChild(this.jsonWorkspacePopup);

            // 🧮 THÊM MỚI: Khởi tạo vùng khung DOM biệt lập cho cửa sổ thiết lập Measure ảo
            this.virtualMeasuresPopup = document.createElement("div");
            this.virtualMeasuresPopup.className = "pm-reorder-popup pm-hidden";
            this.virtualMeasuresPopup.style.width = "860px";
            this.virtualMeasuresPopup.style.height = "520px";
            this.virtualMeasuresPopup.style.backgroundColor = "#ffffff";
            container.appendChild(this.virtualMeasuresPopup);

            // 🧱 THÊM MỚI: Cấp phát thực thể DOM cho cửa sổ Bộ lọc biểu thức nâng cao nâng cấp
            this.advancedFilterPopup = document.createElement("div");
            this.advancedFilterPopup.className = "pm-reorder-popup pm-hidden";
            this.advancedFilterPopup.style.width = "860px";
            this.advancedFilterPopup.style.height = "520px";
            this.advancedFilterPopup.style.backgroundColor = "#ffffff";
            container.appendChild(this.advancedFilterPopup);

            // ⇄ THÊM MỚI: Cấp phát cấu trúc khối cho cửa sổ Reorder Measures Popup
            this.reorderPopup = document.createElement("div");
            this.reorderPopup.className = "pm-reorder-popup pm-hidden";
            this.reorderPopup.style.width = "420px";
            this.reorderPopup.style.backgroundColor = "#ffffff";
            container.appendChild(this.reorderPopup);

            this.backdrop.onclick = () => this.closeAllPopups();
        }
    }

    private adjustToolbarOverflow(): void {
        const toolbar = this.renderer.target.querySelector(".pm-toolbar") as HTMLElement;
        if (!toolbar) return;

        const otherWrapper = toolbar.querySelector(".pm-other-dropdown-wrapper") as HTMLElement;
        const otherContent = toolbar.querySelector(".pm-other-dropdown-content") as HTMLElement;
        if (!otherWrapper || !otherContent) return;

        // Trả toàn bộ nút về thanh chính để đo đạc lại kích thước tự nhiên
        this.toolbarItems.forEach((item: HTMLElement) => {
            toolbar.insertBefore(item, otherWrapper);
        });
        otherWrapper.classList.add("pm-hidden");

        const toolbarWidth = toolbar.clientWidth;
        const gap = 8;
        const otherBtnWidth = 95; // Kích thước dự phòng cho nút Other ▼

        let accumulatedWidth = 24; // Padding đệm lề trái
        let splitIndex = this.toolbarItems.length;

        let totalNaturalWidth = 0;
        for (let i = 0; i < this.toolbarItems.length; i++) {
            totalNaturalWidth += this.toolbarItems[i].offsetWidth + (i > 0 ? gap : 0);
        }

        if (totalNaturalWidth + 24 <= toolbarWidth) {
            // Đủ không gian hiển thị phẳng toàn bộ, không cần gom nhóm
            return;
        }

        // Xác định vị trí nút bắt đầu bị tràn biên
        for (let i = 0; i < this.toolbarItems.length; i++) {
            const itemWidth = this.toolbarItems[i].offsetWidth;
            if (accumulatedWidth + itemWidth + gap + otherBtnWidth > toolbarWidth) {
                splitIndex = i;
                break;
            }
            accumulatedWidth += itemWidth + gap;
        }

        // Di chuyển các nút không đủ chỗ hiển thị vào Dropdown ẩn của Other
        for (let i = splitIndex; i < this.toolbarItems.length; i++) {
            otherContent.appendChild(this.toolbarItems[i]);
        }

        if (otherContent.children.length > 0) {
            otherWrapper.classList.remove("pm-hidden");
        }
    }

    private persistInternalState(): void {
        if (this.host && this.host.persistProperties) {
            this.host.persistProperties({
                merge: [{
                    objectName: "internalState",
                    properties: {
                        measureOrder: JSON.stringify(this.measureOrder),
                        sortQueue: JSON.stringify(this.sortQueue),
                        collapsedColKeys: JSON.stringify(Array.from(this.collapsedColKeys)),
                        columnAutosize: this.isAutoResize,
                        advancedFilterScript: this.advancedFilterScript, // 🌟 LƯU TRỮ LẠI ĐOẠN SCRIPT TRUY VẤN
                        isAdvancedFilterActive: this.isAdvancedFilterActive, // 🌟 LƯU TRỮ TRẠNG THÁI BẬT TẮT BỘ LỌC
                        isVirtualMeasuresActive: this.isVirtualMeasuresActive, // 🌟 LƯU TRỮ TRẠNG THÁI BẬT TẮT VIRTUAL MEASURES
                        isSortAdvancedActive: this.isSortAdvancedActive,
                        isReorderMeasuresActive: this.isReorderMeasuresActive
                    },
                    selector: null as any
                }]
            });
        }
    }

    public update(options: VisualUpdateOptions): void {
        const dataView: DataView = options.dataViews && options.dataViews[0];
        if (!dataView || !dataView.matrix) return;

        if (dataView.metadata && dataView.metadata.columns) {
            this.metaRows = dataView.metadata.columns.filter(c => c.roles && c.roles["rows"]).map(c => c.displayName);
            this.metaCols = dataView.metadata.columns.filter(c => c.roles && c.roles["columns"]).map(c => c.displayName);
            this.metaValues = dataView.metadata.columns.filter(c => c.roles && c.roles["values"]).map(c => c.displayName);
        }

        this.formattingSettings = this.formattingSettingsService.populateFormattingSettingsModel(VisualFormattingSettingsModel, dataView);
        this.lastMatrix = dataView.matrix;

        // Đọc thông tin cấu hình cũ lên để giữ trạng thái nút bấm ổn định
        if (dataView.metadata && dataView.metadata.objects) {
            const internalState: any = dataView.metadata.objects["internalState"];
            if (internalState) {
                if (internalState.columnAutosize !== undefined) {
                    this.isAutoResize = internalState.columnAutosize;
                }
                // ĐỔI LẠI THỨ TỰ: Đọc trạng thái Bật/Tắt của bộ lọc trước
                if (internalState.isAdvancedFilterActive !== undefined) {
                    this.isAdvancedFilterActive = internalState.isAdvancedFilterActive;
                }
                if (internalState.isVirtualMeasuresActive !== undefined) {
                    this.isVirtualMeasuresActive = internalState.isVirtualMeasuresActive;
                }
                if (internalState.isSortAdvancedActive !== undefined) {
                    this.isSortAdvancedActive = internalState.isSortAdvancedActive;
                }
                if (internalState.isReorderMeasuresActive !== undefined) {
                    this.isReorderMeasuresActive = internalState.isReorderMeasuresActive;
                }
                if (internalState.advancedFilterScript !== undefined) {
                    this.advancedFilterScript = internalState.advancedFilterScript;
                    // ĐỒNG BỘ: Khôi phục chính xác trạng thái chuỗi theo cờ hiệu lưu trữ ngầm
                    this.renderer.advancedFilterScript = this.isAdvancedFilterActive ? this.advancedFilterScript : "";
                }
                // ⇄ THÊM MỚI: Khôi phục trạng thái thứ tự Reorder cũ từ bộ nhớ lưu trữ hệ thống Power BI
                if (internalState.measureOrder !== undefined && internalState.measureOrder !== "") {
                    try { this.measureOrder = JSON.parse(internalState.measureOrder); } catch (e) { }
                }
            }
        }
        this.updateAutoResizeButtonUI();
        this.updateAdvancedFilterButtonUI(); // Khôi phục trạng thái màu sắc nút gạt ngoài rìa
        this.updateVirtualMeasuresButtonUI(); // Khôi phục trạng thái dải gạt cam ngoài rìa
        this.updateSortAdvancedButtonUI();
        this.updateReorderMeasuresButtonUI();

        const vCard = this.formattingSettings.valuesCard;
        const currentPaneValues = {
            textColor: vCard?.fontColor?.value?.value || "#5c6b73",
            backgroundColor: vCard?.backgroundColor?.value?.value || "#ffffff",
            alternateTextColor: vCard?.alternateFontColor?.value?.value || "#5c6b73", // 🚀 THÊM MỚI
            alternateBackgroundColor: vCard?.alternateBackgroundColor?.value?.value || "#ffffff", // 🚀 THÊM MỚI
            fontFamily: vCard?.fontControl?.fontFamily?.value || "Segoe UI",
            fontSize: vCard?.fontControl?.fontSize?.value || 10,
            bold: !!vCard?.fontControl?.bold?.value,
            italic: !!vCard?.fontControl?.italic?.value,
            underline: !!vCard?.fontControl?.underline?.value,
            textWrap: !!vCard?.textWrap?.value,
            switchValuesToRows: !!vCard?.switchValuesToRows?.value // 🚀 THÊM MỚI
        };

        let rawJsonStr = this.formattingSettings.advancedFormatting?.jsonConfig?.value || "";

        // Trích xuất lựa chọn Template hiện thời của người dùng trên Formatting Pane
        // Trích xuất lựa chọn Template hiện thời của người dùng trên Formatting Pane
        const advFormattingCard = this.formattingSettings.advancedFormatting;
        const rawTemplateValue = advFormattingCard?.styleTemplate?.value;

        // Ép kiểu tường minh về chuỗi phẳng để vượt qua bộ lọc nghiêm ngặt strictNullChecks của TypeScript
        const selectedTemplate: string = typeof rawTemplateValue === "object" && rawTemplateValue !== null
            ? String(rawTemplateValue.value)
            : String(rawTemplateValue ?? "Custom");

        if (selectedTemplate !== "Custom" && selectedTemplate !== this.lastAppliedTemplate) {
            const templateJsonString = this.getTemplateJson(selectedTemplate);
            if (templateJsonString) {
                rawJsonStr = templateJsonString;
                this.lastAppliedTemplate = selectedTemplate;
                // Đồng bộ ghi đè chuỗi cấu hình mới thẳng lên cổng lưu trữ ngầm hệ thống
                this.host.persistProperties({
                    merge: [{
                        objectName: "advancedFormatting",
                        properties: { jsonConfig: templateJsonString },
                        selector: null as any
                    }]
                });
            }
        } else if (selectedTemplate === "Custom") {
            this.lastAppliedTemplate = "Custom";
        }

        this.parsedJsonConfig = {};

        if (rawJsonStr) {
            try {
                let cleanStr = rawJsonStr.trim();
                if (cleanStr.startsWith("{") && cleanStr.endsWith("}")) {
                    let innerText = cleanStr.substring(1, cleanStr.length - 1).trim();
                    let idx = 0;

                    while (idx < innerText.length) {
                        let openQuote = innerText.indexOf('"', idx);
                        if (openQuote === -1) break;
                        let closeQuote = innerText.indexOf('"', openQuote + 1);
                        while (closeQuote !== -1 && innerText[closeQuote - 1] === '\\') {
                            closeQuote = innerText.indexOf('"', closeQuote + 1);
                        }
                        if (closeQuote === -1) break;

                        let keyName = innerText.substring(openQuote + 1, closeQuote);
                        let colonIdx = innerText.indexOf(':', closeQuote + 1);
                        if (colonIdx === -1) break;
                        let openBrace = innerText.indexOf('{', colonIdx + 1);
                        if (openBrace === -1) break;

                        let braceCount = 1; let scanIdx = openBrace + 1; let inString = false;
                        while (scanIdx < innerText.length && braceCount > 0) {
                            let c = innerText[scanIdx];
                            if (c === '"' && innerText[scanIdx - 1] !== '\\') inString = !inString;
                            if (!inString) {
                                if (c === '{') braceCount++;
                                if (c === '}') braceCount--;
                            }
                            scanIdx++;
                        }

                        let objectText = innerText.substring(openBrace, scanIdx);
                        try {
                            let parsedSubObj = JSON.parse(objectText);
                            if (!this.parsedJsonConfig[keyName]) {
                                this.parsedJsonConfig[keyName] = {};
                            }

                            let oldSubObj = this.parsedJsonConfig[keyName];

                            // 🚀 ENGINE TRỘN HỎA LỰC CHẠY NGẦM: Ưu tiên Mẫu 3 -> Mẫu 2 -> Mẫu 1 khi vẽ lên lưới bảng Grid
                            for (let prop in parsedSubObj) {
                                if (prop === "conditionalFormatting") {
                                    if (oldSubObj.conditionalFormatting) {
                                        let oldType = oldSubObj.conditionalFormatting.type;
                                        let newType = parsedSubObj.conditionalFormatting.type;
                                        // Quy tắc Rules (Mẫu 3) được quyền ghi đè dải màu Gradient (Mẫu 2)
                                        if (newType === "rules" || (newType === "gradient" && oldType !== "rules")) {
                                            oldSubObj.conditionalFormatting = parsedSubObj.conditionalFormatting;
                                        }
                                    } else {
                                        oldSubObj.conditionalFormatting = parsedSubObj.conditionalFormatting;
                                    }
                                } else {
                                    // Đối với thuộc tính cơ bản (Mẫu 1): Ưu tiên thuộc tính khai báo trực tiếp ở cột đè lên thuộc tính chung "*"
                                    oldSubObj[prop] = parsedSubObj[prop];
                                }
                            }
                        } catch (e) { }
                        idx = scanIdx;
                    }
                }
            } catch (e) {
                console.warn("Cấu trúc JSON chưa đúng cú pháp.", e);
            }

            // 🚀 BỔ SUNG QUAN TRỌNG: Tự động điền thuộc tính mới vào cấu hình cũ nếu bộ nhớ bị khuyết
            // 🚀 BỔ SUNG QUAN TRỌNG: Tự động điền thuộc tính mới vào cấu hình cũ nếu bộ nhớ bị khuyết
            if (this.parsedJsonConfig.measures && this.parsedJsonConfig.measures["*"]) {
                const star = this.parsedJsonConfig.measures["*"];
                if (star.alternateTextColor === undefined) star.alternateTextColor = currentPaneValues.alternateTextColor;
                if (star.alternateBackgroundColor === undefined) star.alternateBackgroundColor = currentPaneValues.alternateBackgroundColor;
                if (star.switchValuesToRows === undefined) star.switchValuesToRows = currentPaneValues.switchValuesToRows;
            }
        }

        // 🚀 ENGINE HOÀ TRỘN CẤU HÌNH TỔNG CHO PHÍM QUY ĐỊNH CHUNG "*"
        if (this.parsedJsonConfig.grandTotals) {
            const gtStar = this.parsedJsonConfig.grandTotals["*"];
            if (gtStar) {
                this.parsedJsonConfig.grandTotals.rowGrandTotal = {
                    ...gtStar,
                    ...this.parsedJsonConfig.grandTotals.rowGrandTotal,
                    labelStyle: { ...(gtStar.labelStyle || {}), ...(this.parsedJsonConfig.grandTotals.rowGrandTotal?.labelStyle || {}) },
                    valueStyle: { ...(gtStar.valueStyle || {}), ...(this.parsedJsonConfig.grandTotals.rowGrandTotal?.valueStyle || {}) }
                };
                this.parsedJsonConfig.grandTotals.columnGrandTotal = {
                    ...gtStar,
                    ...this.parsedJsonConfig.grandTotals.columnGrandTotal,
                    labelStyle: { ...(gtStar.labelStyle || {}), ...(this.parsedJsonConfig.grandTotals.columnGrandTotal?.labelStyle || {}) },
                    valueStyle: { ...(gtStar.valueStyle || {}), ...(this.parsedJsonConfig.grandTotals.columnGrandTotal?.valueStyle || {}) }
                };
            }
        }
        // 🚀 ENGINE HOÀ TRỘN ĐỒNG BỘ NÂNG CAO CHO SUBTOTALS (ĐỒNG NHẤT 100% LOGIC VỚI PHẦN 3)
        const subtotalGlobalStar = this.parsedJsonConfig.subtotals?.["*"] || {};
        const existingRowSubtotals = this.parsedJsonConfig.subtotals?.rowSubtotals || {};
        const existingColSubtotals = this.parsedJsonConfig.subtotals?.columnSubtotals || this.parsedJsonConfig.columnSubtotals || {};

        // Tầng 1 -> Tầng 2: Hòa trộn cấu hình "Chung (*)" vào cấu hình "Trục hàng/cột riêng biệt" (Hỗ trợ Deep Merge nâng cao)
        const blendedRowSubtotals = {
            ...subtotalGlobalStar,
            ...existingRowSubtotals,
            labelStyle: { ...(subtotalGlobalStar.labelStyle || {}), ...(existingRowSubtotals.labelStyle || {}) },
            valueStyle: { ...(subtotalGlobalStar.valueStyle || {}), ...(existingRowSubtotals.valueStyle || {}) }
        };
        const blendedColSubtotals = {
            ...subtotalGlobalStar,
            ...existingColSubtotals,
            labelStyle: { ...(subtotalGlobalStar.labelStyle || {}), ...(existingColSubtotals.labelStyle || {}) },
            valueStyle: { ...(subtotalGlobalStar.valueStyle || {}), ...(existingColSubtotals.valueStyle || {}) }
        };

        // Tầng 2 -> Tầng 3: Hòa trộn bắc cầu từ Trục hàng vào chi tiết từng cấp độ "levels" của Row (Deep Merge liên thông toàn vẹn)
        const existingRowLevels = existingRowSubtotals.levels || subtotalGlobalStar.levels || {};
        const blendedRowLevels: any = {};
        for (const lvKey in existingRowLevels) {
            blendedRowLevels[lvKey] = {
                ...blendedRowSubtotals,
                ...existingRowLevels[lvKey],
                labelStyle: { ...(blendedRowSubtotals.labelStyle || {}), ...(existingRowLevels[lvKey].labelStyle || {}) },
                valueStyle: { ...(blendedRowSubtotals.valueStyle || {}), ...(existingRowLevels[lvKey].valueStyle || {}) }
            };
        }
        blendedRowSubtotals.levels = blendedRowLevels;

        // Đồng bộ dữ liệu sạch sẽ về các đường dẫn đầu ra để renderer.ts truy xuất ổn định
        if (!this.parsedJsonConfig.subtotals) {
            this.parsedJsonConfig.subtotals = {};
        }
        this.parsedJsonConfig.subtotals.rowSubtotals = blendedRowSubtotals;
        this.parsedJsonConfig.subtotals.columnSubtotals = blendedColSubtotals;
        this.parsedJsonConfig.columnSubtotals = blendedColSubtotals;

        // 🚀 ENGINE HOÀ TRỘN ĐỒNG BỘ HEADERS: Đổ phẳng từ headers["*"] ra ngoài, giữ nguyên cấu trúc phẳng của row/col headers
        if (this.parsedJsonConfig.headers) {
            const headerGlobalStar = this.parsedJsonConfig.headers["*"] || {};

            // 🔥 BỔ SUNG: Xử lý cấp bậc ưu tiên cho bộ ô góc chuyên dụng Row Corners (levels -> rowCorners -> headers["*"])
            const existingRowCorners = this.parsedJsonConfig.headers.rowCorners || {};
            const existingCornerLevels = existingRowCorners.levels || {};
            const blendedRowCorners = { ...headerGlobalStar, ...existingRowCorners };
            const blendedCornerLevels: any = {};
            for (const lvKey in existingCornerLevels) {
                blendedCornerLevels[lvKey] = { ...blendedRowCorners, ...existingCornerLevels[lvKey] };
            }
            blendedRowCorners.levels = blendedCornerLevels;
            this.parsedJsonConfig.headers.rowCorners = blendedRowCorners;

            // 1. Xử lý cấp bậc ưu tiên cho Row Headers (levels -> rowHeaders -> headers["*"])
            const existingRowHeaders = this.parsedJsonConfig.headers.rowHeaders || {};
            const existingRowLevels = existingRowHeaders.levels || {};

            const blendedRowHeaders = {
                ...headerGlobalStar,
                ...existingRowHeaders
            };

            const blendedRowLevels: any = {};
            for (const lvKey in existingRowLevels) {
                blendedRowLevels[lvKey] = {
                    ...blendedRowHeaders,
                    ...existingRowLevels[lvKey]
                };
            }
            blendedRowHeaders.levels = blendedRowLevels;
            this.parsedJsonConfig.headers.rowHeaders = blendedRowHeaders;

            // 2. Xử lý cấp bậc ưu tiên cho Column Headers (levels -> columnHeaders -> headers["*"])
            const existingColHeaders = this.parsedJsonConfig.headers.columnHeaders || {};
            const existingColLevels = existingColHeaders.levels || {};

            const blendedColHeaders = {
                ...headerGlobalStar,
                ...existingColHeaders
            };

            const blendedColLevels: any = {};
            for (const lvKey in existingColLevels) {
                blendedColLevels[lvKey] = {
                    ...blendedColHeaders,
                    ...existingColLevels[lvKey]
                };
            }
            blendedColHeaders.levels = blendedColLevels;
            this.parsedJsonConfig.headers.columnHeaders = blendedColHeaders;
        }

        this.prevPaneValues = currentPaneValues;

        if (options.viewport) {
            this.renderer.updateViewport(options.viewport);
        }

        // ⇄ SỬA LỖI: Loại bỏ hoàn toàn ô nhiễm tích tụ bằng cách chỉ đếm các Measure gốc thực sự (bỏ qua virtual_)
        const nativeSources = (this.lastMatrix.valueSources || []).filter(s => s && !s.queryName?.startsWith("virtual_"));
        const activeVirtuals = this.isVirtualMeasuresActive ? this.parsedJsonConfig?.virtualMeasures : undefined;
        const virtualCount = activeVirtuals ? Object.keys(activeVirtuals).length : 0;
        const totalMeasuresCount = nativeSources.length + virtualCount;

        // Đảm bảo measureOrder chứa đầy đủ tất cả các số chỉ mục từ 0 đến totalMeasuresCount - 1
        if (!Array.isArray(this.measureOrder) || this.measureOrder.length === 0) {
            this.measureOrder = [];
            for (let i = 0; i < totalMeasuresCount; i++) this.measureOrder.push(i);
        } else {
            // Lọc bỏ chỉ mục vượt quá giới hạn hiện tại (nếu người dùng xóa bớt measure ảo từ JSON Workspace)
            this.measureOrder = this.measureOrder.filter(idx => idx >= 0 && idx < totalMeasuresCount);
            // Bổ sung chỉ mục mới tự động vào cuối danh sách nếu chưa tồn tại
            for (let i = 0; i < totalMeasuresCount; i++) {
                if (!this.measureOrder.includes(i)) {
                    this.measureOrder.push(i);
                }
            }
        }

        this.updateTreeAndRender();
    } // Hết hàm update()

    // 🌟 CHÈN THÊM ĐOẠN NÀY VÀO ĐÂY ĐỂ HIỂN THỊ LẠI TAB VISUAL
    public getFormattingModel(): any {
        if (!this.formattingSettings) {
            return { cards: [] };
        }
        return this.formattingSettingsService.buildFormattingModel(this.formattingSettings);
    }

    private handleSort(type: "row-dim" | "col-dim" | "measure-total" | "measure-detail", index: number): void {
        const existingIdx = this.sortQueue.findIndex(k => k.type === type && k.index === index);

        if (existingIdx === 0) {
            const primary = this.sortQueue[0];
            if (primary.direction === "asc") {
                primary.direction = "desc";
            } else {
                this.sortQueue.shift();
            }
        } else {
            let direction: "asc" | "desc" = "asc";
            if (existingIdx > 0) {
                direction = this.sortQueue[existingIdx].direction;
                this.sortQueue.splice(existingIdx, 1);
            }
            this.sortQueue.unshift({ type, index, direction });
        }
        this.updateTreeAndRender();
        this.persistInternalState();

        if (!this.sortPopup.classList.contains("pm-hidden")) {
            this.renderSortPopupContent();
        }
    }

    private updateAutoResizeButtonUI(): void {
        if (!this.btnAutoResize) return;
        if (this.isAutoResize) {
            // Trạng thái BẬT: Đổi màu xanh Fluent UI đồng bộ và tiêm class tăng size icon
            this.btnAutoResize.style.backgroundColor = "#eff6ff";
            this.btnAutoResize.style.borderColor = "#bfdbfe";
            this.btnAutoResize.style.color = "#2563eb";
            this.btnAutoResize.style.fontWeight = "600";
            this.btnAutoResize.innerHTML = '<span class="pm-t-icon">⬌</span> Auto Size: ON';
        } else {
            // Trạng thái TẮT: Nút quay về tông màu xám trắng cơ bản tinh tế
            this.btnAutoResize.style.backgroundColor = "#ffffff";
            this.btnAutoResize.style.borderColor = "#cbd5e1";
            this.btnAutoResize.style.color = "#475569";
            this.btnAutoResize.style.fontWeight = "normal";
            this.btnAutoResize.innerHTML = '<span class="pm-t-icon">⊘</span> Auto Size: OFF';
        }
    }

    private updateAdvancedFilterButtonUI(): void {
        if (!this.btnAdvancedFilter) return;
        if (this.isAdvancedFilterActive) {
            if (this.toolbarToggleSwitch) this.toolbarToggleSwitch.style.backgroundColor = "#2563eb";
            if (this.toolbarToggleCircle) this.toolbarToggleCircle.style.left = "18px";
            this.btnAdvancedFilter.style.color = "#2563eb";
            this.btnAdvancedFilter.style.fontWeight = "600";
        } else {
            if (this.toolbarToggleSwitch) this.toolbarToggleSwitch.style.backgroundColor = "#cbd5e1";
            if (this.toolbarToggleCircle) this.toolbarToggleCircle.style.left = "2px";
            // ĐỒNG BỘ: Ép về màu Slate đậm #334155 và độ đậm 500 cho bằng anh bằng em với nút Sort bên cạnh
            this.btnAdvancedFilter.style.color = "#334155";
            this.btnAdvancedFilter.style.fontWeight = "500";
        }
    }

    private updateVirtualMeasuresButtonUI(): void {
        if (!this.btnVirtualMeasuresToolbar) return;
        if (this.isVirtualMeasuresActive) {
            if (this.virtualToggleSwitch) this.virtualToggleSwitch.style.backgroundColor = "#2563eb";
            if (this.virtualToggleCircle) this.virtualToggleCircle.style.left = "18px";
            this.btnVirtualMeasuresToolbar.style.color = "#2563eb";
            this.btnVirtualMeasuresToolbar.style.fontWeight = "600";
        } else {
            if (this.virtualToggleSwitch) this.virtualToggleSwitch.style.backgroundColor = "#cbd5e1";
            if (this.virtualToggleCircle) this.virtualToggleCircle.style.left = "2px";
            this.btnVirtualMeasuresToolbar.style.color = "#334155";
            this.btnVirtualMeasuresToolbar.style.fontWeight = "500";
        }
    }

    // ⇅ THÊM MỚI: Tự động phát sáng nút Sort Advanced nếu có cấu hình sắp xếp đa tầng đang chạy
    private updateSortAdvancedButtonUI(): void {
        if (!this.btnSortAdvanced) return;
        if (this.isSortAdvancedActive) {
            if (this.sortAdvancedToggleSwitch) this.sortAdvancedToggleSwitch.style.backgroundColor = "#2563eb";
            if (this.sortAdvancedToggleCircle) this.sortAdvancedToggleCircle.style.left = "18px";
            this.btnSortAdvanced.style.setProperty("color", "#2563eb", "important");
            this.btnSortAdvanced.style.setProperty("font-weight", "600", "important");
        } else {
            if (this.sortAdvancedToggleSwitch) this.sortAdvancedToggleSwitch.style.backgroundColor = "#cbd5e1";
            if (this.sortAdvancedToggleCircle) this.sortAdvancedToggleCircle.style.left = "2px";
            this.btnSortAdvanced.style.setProperty("color", "#334155", "important");
            this.btnSortAdvanced.style.setProperty("font-weight", "500", "important");
        }
    }

    private updateReorderMeasuresButtonUI(): void {
        if (!this.btnReorderMeasures) return;
        if (this.isReorderMeasuresActive) {
            if (this.reorderMeasuresToggleSwitch) this.reorderMeasuresToggleSwitch.style.backgroundColor = "#2563eb";
            if (this.reorderMeasuresToggleCircle) this.reorderMeasuresToggleCircle.style.left = "18px";
            this.btnReorderMeasures.style.setProperty("color", "#2563eb", "important");
            this.btnReorderMeasures.style.setProperty("font-weight", "600", "important");
        } else {
            if (this.reorderMeasuresToggleSwitch) this.reorderMeasuresToggleSwitch.style.backgroundColor = "#cbd5e1";
            if (this.reorderMeasuresToggleCircle) this.reorderMeasuresToggleCircle.style.left = "2px";
            this.btnReorderMeasures.style.setProperty("color", "#334155", "important");
            this.btnReorderMeasures.style.setProperty("font-weight", "500", "important");
        }
    }

    // <> THÊM MỚI: Tự động phát sáng nút JSON Workspace đồng bộ theo cơ chế phản hồi cao cấp
    // <> ĐÃ CẬP NHẬT: Giữ nút JSON Workspace luôn ở trạng thái tiêu chuẩn phẳng, không phát sáng gây nhiễu UI
    private updateJsonWorkspaceButtonUI(): void {
        if (!this.btnJsonWorkspace) return;

        this.btnJsonWorkspace.style.setProperty("background-color", "#ffffff", "important");
        this.btnJsonWorkspace.style.setProperty("border-color", "#cbd5e1", "important");
        this.btnJsonWorkspace.style.setProperty("color", "#334155", "important");
        this.btnJsonWorkspace.style.setProperty("font-weight", "500", "important");
    }

    private updateTreeAndRender(): void {
        const matrix = this.lastMatrix;
        if (!matrix) return;

        // Đồng bộ trạng thái từ Visual xuống cho Renderer xử lý layout trước khi render mẫu trần
        this.renderer.isAutoResize = this.isAutoResize;

        // 🌟 KIỂM TRA TRẠNG THÁI: Chỉ nạp cấu hình tính toán Measure ảo nếu dải gạt ngoài Toolbar đang bật (ON)
        const activeVirtuals = this.isVirtualMeasuresActive ? this.parsedJsonConfig?.virtualMeasures : undefined;

        // KIỂM TRA TRẠNG THÁI REORDER: Nếu tắt, truyền undefined để đưa cột về thứ tự mặc định của Power BI gốc
        const currentMeasureOrder = this.isReorderMeasuresActive ? this.measureOrder : undefined;

        this.dataParser.parseColumns(matrix, currentMeasureOrder, activeVirtuals);
        this.treeRoots = this.dataParser.parseRows(matrix, this.collapsedKeys, this.host, this.formattingSettings, activeVirtuals);

        this.applyQueueSorting();
        this.renderer.collapsedColKeys = this.collapsedColKeys;

        // Truyền trạng thái Reorder sang Renderer
        this.renderer.isReorderMeasuresActive = this.isReorderMeasuresActive;
        this.renderer.measureOrder = this.measureOrder;

        this.renderer.renderHeader(matrix, this.formattingSettings, this.viewLevel, this.dataParser.allNodeMap, this.dataParser, this.sortQueue, this.parsedJsonConfig); this.renderer.renderTable(matrix, this.formattingSettings, this.treeRoots, this.viewLevel, this.dataParser.allNodeMap, this.dataParser, undefined, this.parsedJsonConfig);

        // 🌟 THÊM MỚI: Thực thi kiểm tra trạng thái đồng loạt để chiếu sáng/tắt đèn các nút cấu hình thời gian thực
        this.updateSortAdvancedButtonUI();
        this.updateReorderMeasuresButtonUI();
        this.updateJsonWorkspaceButtonUI();
    }

    private checkMissingRelationships(): { type: "Row" | "Column", dimName: string, measures: string[] }[] {
        const warnings: { type: "Row" | "Column", dimName: string, measures: string[] }[] = [];
        const matrix = this.lastMatrix;
        if (!matrix || this.treeRoots.length === 0) return warnings;

        const rowSources = matrix.rows?.levels || [];
        const colSources = (matrix.columns?.levels || []).filter(l =>
            !l.sources.some(s => s.isMeasure || (s.roles && s.roles["Values"]))
        );

        const valueSources = matrix.valueSources || [];
        const leaves = this.dataParser.columnLeafNodes || [];

        const realLeavesWithIdx = leaves
            .map((l, idx) => ({ leaf: l, globalIdx: idx }))
            .filter(item => {
                const path = (item.leaf as any).path || [];
                return !path.some((p: string) => p === "Total" || p === "" || p === "Grand Total");
            });

        const trackingMap = new Map<string, Set<string>>();

        const siblingGroups = new Map<string, TreeNode[]>();
        this.dataParser.allNodeMap.forEach(node => {
            const parentKey = node.pathLabels.slice(0, node.level).join("|") + `_Lv${node.level}`;
            if (!siblingGroups.has(parentKey)) {
                siblingGroups.set(parentKey, []);
            }
            siblingGroups.get(parentKey)!.push(node);
        });

        siblingGroups.forEach((nodes) => {
            if (nodes.length <= 1) return;
            const levelIdx = nodes[0].level;
            const dimName = rowSources[levelIdx] ? rowSources[levelIdx].sources[0].displayName : `Dimension Row ${levelIdx + 1}`;

            valueSources.forEach((src, mIdx) => {
                if (!src) return;

                const measureLeafPositions = realLeavesWithIdx.filter(item => item.leaf.valueSourceIndex === mIdx);

                measureLeafPositions.forEach(item => {
                    const globalIdx = item.globalIdx;
                    const rawValues = nodes.map(n => n.displayValues[globalIdx]);
                    const validValues = rawValues.filter(v => v !== null && v !== undefined && v !== 1);

                    if (validValues.length >= 2) {
                        const firstVal = validValues[0];
                        if (validValues.every(v => v === firstVal)) {
                            const mapKey = `Row|${dimName}`;
                            if (!trackingMap.has(mapKey)) trackingMap.set(mapKey, new Set());
                            trackingMap.get(mapKey)!.add(src.displayName);
                        }
                    }
                });
            });
        });

        if (colSources.length > 0 && realLeavesWithIdx.length > 0) {
            colSources.forEach((colDim, cLevel) => {
                const dimName = colDim.sources[0].displayName;

                valueSources.forEach((src, mIdx) => {
                    if (!src) return;

                    const measureLeafPositions = realLeavesWithIdx.filter(item => item.leaf.valueSourceIndex === mIdx);
                    if (measureLeafPositions.length <= 1) return;

                    const colSiblingGroups = new Map<string, typeof measureLeafPositions>();
                    measureLeafPositions.forEach(item => {
                        const path = (item.leaf as any).path || [];
                        const parentPathKey = path.slice(0, cLevel).join("|");
                        if (!colSiblingGroups.has(parentPathKey)) {
                            colSiblingGroups.set(parentPathKey, []);
                        }
                        colSiblingGroups.get(parentPathKey)!.push(item);
                    });

                    this.dataParser.allNodeMap.forEach(node => {
                        colSiblingGroups.forEach((siblingItems) => {
                            if (siblingItems.length <= 1) return;

                            const rawValues = siblingItems.map(item => node.displayValues[item.globalIdx]);
                            const validValues = rawValues.filter(v => v !== null && v !== undefined && v !== 1);

                            if (validValues.length >= 2) {
                                const firstVal = validValues[0];
                                if (validValues.every(v => v === firstVal)) {
                                    const mapKey = `Column|${dimName}`;
                                    if (!trackingMap.has(mapKey)) trackingMap.set(mapKey, new Set());
                                    trackingMap.get(mapKey)!.add(src.displayName);
                                }
                            }
                        });
                    });
                });
            });
        }

        trackingMap.forEach((measuresSet, key) => {
            const [type, dimName] = key.split("|");
            warnings.push({
                type: type as "Row" | "Column",
                dimName: dimName,
                measures: Array.from(measuresSet)
            });
        });

        return warnings;
    }

    private applyQueueSorting(): void {
        // KIỂM TRA TRẠNG THÁI SORT: Nếu tắt nút gạt (OFF), ép khóa về rỗng để bỏ qua logic sort tùy biến
        const isSortEnabled = this.isSortAdvancedActive && this.sortQueue.length > 0;
        const rowSortKeys = isSortEnabled ? this.sortQueue.filter(k => k.type === "row-dim" || k.type === "measure-total" || k.type === "measure-detail") : [];
        const colSortKeys = isSortEnabled ? this.sortQueue.filter(k => k.type === "col-dim") : [];

        if (isSortEnabled && rowSortKeys.length > 0) {
            // ĐỒNG BỘ NATIVE: Thêm : string để trình biên dịch chấp nhận các điều kiện so sánh động phía dưới
            const rowSubtotalPosition: string = "Bottom";

            const sortRowNodes = (nodes: TreeNode[]) => {
                if (!nodes || nodes.length === 0) return;

                const dataNodes = nodes.filter(n => !n.isSubtotal);
                const subtotalNodes = nodes.filter(n => n.isSubtotal);

                if (dataNodes.length === 0) return;
                const currentLevel = dataNodes[0].level;

                dataNodes.sort((a, b) => {
                    for (const key of rowSortKeys) {
                        if (key.type === "measure-total" || key.type === "measure-detail") {
                            let targetColumnLeafIdx = key.index;

                            if (key.type === "measure-total") {
                                // Tự động truy quét tìm đúng vị trí ô cột Grand Total của riêng measure này trên lưới
                                const gtLeaf = this.dataParser.columnLeafNodes.find(l =>
                                    l.valueSourceIndex === key.index &&
                                    (((l as any).path || []).includes("Total") || ((l as any).path || []).includes("Grand Total"))
                                );
                                if (gtLeaf) {
                                    targetColumnLeafIdx = gtLeaf.index;
                                } else {
                                    const firstLeaf = this.dataParser.columnLeafNodes.find(l => l.valueSourceIndex === key.index);
                                    if (firstLeaf) targetColumnLeafIdx = firstLeaf.index;
                                }
                            }
                            // Nếu là type "measure-detail", targetColumnLeafIdx chính là leaf.index được lưu trực tiếp trong key.index

                            const getMeasureValue = (node: TreeNode): number | null => {
                                if (!node || !node.displayValues) return null;
                                const val = node.displayValues[targetColumnLeafIdx];
                                return typeof val === "number" ? val : null;
                            };

                            const valA = getMeasureValue(a);
                            const valB = getMeasureValue(b);
                            const hasA = valA !== null && valA !== undefined;
                            const hasB = valB !== null && valB !== undefined;
                            if (!hasA && !hasB) continue;
                            if (!hasA) return 1;
                            if (!hasB) return -1;
                            if (valA !== valB) return key.direction === "asc" ? valA - valB : valB - valA;
                        } else if (key.type === "row-dim") {
                            if (currentLevel === key.index) {
                                const labelA = a.label || "";
                                const labelB = b.label || "";
                                const comp = labelA.localeCompare(labelB, undefined, { numeric: true, sensitivity: "base" });
                                if (comp !== 0) return key.direction === "asc" ? comp : -comp;
                            }
                        }
                    }
                    return 0;
                });

                nodes.length = 0;
                if (String(rowSubtotalPosition) === "Top") {
                    nodes.push(...subtotalNodes, ...dataNodes);
                } else {
                    nodes.push(...dataNodes, ...subtotalNodes);
                }

                nodes.forEach(node => {
                    if (node.children && node.children.length > 0) {
                        sortRowNodes(node.children);
                    }
                });
            };
            sortRowNodes(this.treeRoots);
        }

        if (this.dataParser && this.dataParser.columnLeafNodes) {
            const colSubtotalPos = String(this.parsedJsonConfig?.columnSubtotals?.position || this.parsedJsonConfig?.subtotals?.columnSubtotals?.position || "Right").trim().toLowerCase();

            this.dataParser.columnLeafNodes.sort((a: any, b: any) => {
                const pathA = a.path || [];
                const pathB = b.path || [];
                const maxLevel = Math.max(pathA.length, pathB.length);

                for (let i = 0; i < maxLevel; i++) {
                    const labelA = pathA[i] !== undefined ? String(pathA[i]) : "";
                    const labelB = pathB[i] !== undefined ? String(pathB[i]) : "";

                    if (labelA !== labelB) {
                        const isGrandA = (pathA[0] === "Total" || pathA[0] === "Grand Total");
                        const isGrandB = (pathB[0] === "Total" || pathB[0] === "Grand Total");
                        const gtColPos = String(this.parsedJsonConfig?.grandTotals?.columnGrandTotal?.position || "Right").trim().toLowerCase();

                        if (isGrandA && !isGrandB) return gtColPos === "left" ? -1 : 1;
                        if (!isGrandA && isGrandB) return gtColPos === "left" ? 1 : -1;
                        if (isGrandA && isGrandB) {
                            const rule = colSortKeys.find(k => k.type === "col-dim" && k.index === i);
                            if (rule) {
                                const comp = labelA.localeCompare(labelB, undefined, { numeric: true, sensitivity: "base" });
                                return rule.direction === "asc" ? comp : -comp;
                            }
                            return a.preSortedIndex - b.preSortedIndex;
                        }

                        // =========================================================================
                        //  ĐOẠN CODE MỚI (CẬP NHẬT HOÀN CHỈNH TRONG VISUAL.TS)
                        // =========================================================================
                        const cleanLhA = labelA.trim().toLowerCase();
                        const cleanLhB = labelB.trim().toLowerCase();

                        // SỬA LỖI GIỚI HẠN PHẠM VI: Chỉ quét kiểm tra "Total" từ cấp độ hiện tại hắt ngược về trước (slice(0, i + 1))
                        // Tránh việc nhìn trước tương lai ở các tầng con sâu bên dưới làm lệch vị trí ô tổng của tầng cha hiện tại
                        const isTotalA = (cleanLhA === "total" || pathA.slice(0, i + 1).some((p: any) => String(p).toLowerCase().includes("total")));
                        const isTotalB = (cleanLhB === "total" || pathB.slice(0, i + 1).some((p: any) => String(p).toLowerCase().includes("total")));

                        if (isTotalA && !isTotalB) return colSubtotalPos === "left" ? -1 : 1;
                        if (!isTotalA && isTotalB) return colSubtotalPos === "left" ? 1 : -1;
                        if (isTotalA && isTotalB) return a.preSortedIndex - b.preSortedIndex;

                        const rule = colSortKeys.find(k => k.type === "col-dim" && k.index === i);
                        if (rule) {
                            const comp = labelA.localeCompare(labelB, undefined, { numeric: true, sensitivity: "base" });
                            return rule.direction === "asc" ? comp : -comp;
                        }

                        // Sử dụng preSortedIndex để giữ vững thứ tự phân đoạn danh mục cột lồng ghép tự nhiên
                        return a.preSortedIndex - b.preSortedIndex;
                    }
                }
                return a.preSortedIndex - b.preSortedIndex;
            });
        }
    }

    private toggleNode(key: string): void {
        const node = this.dataParser.allNodeMap.get(key);
        if (!node || !node.identity) return;

        if (this.selectionManager && this.selectionManager.toggleExpandCollapse) {
            this.selectionManager.toggleExpandCollapse(node.identity);
        }
    }

    private closeAllPopups(): void {
        this.sortPopup.classList.add("pm-hidden");
        this.checkFixPopup.classList.add("pm-hidden");
        this.jsonWorkspacePopup.classList.add("pm-hidden");
        this.virtualMeasuresPopup.classList.add("pm-hidden"); // 🧮 THÊM MỚI: Tự đóng popup measure ảo khi click ra ngoài biên
        this.advancedFilterPopup.classList.add("pm-hidden"); // Ép ẩn popup nâng cao khi click ra ngoài
        this.reorderPopup.classList.add("pm-hidden"); // ⇄ THÊM MỚI: Ép thu hồi cửa sổ Reorder Measures khi click ra ngoài biên
        this.backdrop.classList.add("pm-hidden");

        const colorDropdown = this.jsonWorkspacePopup.querySelector(".pm-fluent-color-dropdown");
        if (colorDropdown) colorDropdown.classList.add("pm-hidden");

        if (this.host && this.host.switchFocusModeState) {
            this.host.switchFocusModeState(false);
        }
    }

    private toggleSortPopup(): void {
        this.checkFixPopup.classList.add("pm-hidden");
        this.jsonWorkspacePopup.classList.add("pm-hidden");
        const isHidden = this.sortPopup.classList.toggle("pm-hidden");

        if (!isHidden) {
            this.backdrop.classList.remove("pm-hidden");
            this.renderSortPopupContent();
            if (this.host && this.host.switchFocusModeState) {
                this.host.switchFocusModeState(true);
            }
        } else {
            this.closeAllPopups();
        }
    }

    // ⇄ THÊM MỚI: Phương thức quản lý trạng thái hiển thị của Reorder Popup
    private toggleReorderPopup(): void {
        this.sortPopup.classList.add("pm-hidden");
        this.checkFixPopup.classList.add("pm-hidden");
        this.jsonWorkspacePopup.classList.add("pm-hidden");
        this.virtualMeasuresPopup.classList.add("pm-hidden");
        this.advancedFilterPopup.classList.add("pm-hidden");

        const isHidden = this.reorderPopup.classList.toggle("pm-hidden");

        if (!isHidden) {
            this.backdrop.classList.remove("pm-hidden");
            this.renderReorderPopupContent();
            if (this.host && this.host.switchFocusModeState) {
                this.host.switchFocusModeState(true);
            }
        } else {
            this.closeAllPopups();
        }
    }

    // ⇄ THÊM MỚI: Phương thức vẽ cấu trúc danh sách kéo thả Reorder Measures
    private renderReorderPopupContent(): void {
        const popup = this.reorderPopup;
        while (popup.firstChild) popup.removeChild(popup.firstChild);

        const header = document.createElement("div");
        header.className = "pm-popup-header";
        header.textContent = "⇄ Measure Sequence Customizer";
        popup.appendChild(header);

        const body = document.createElement("div");
        body.className = "pm-popup-body";
        body.style.padding = "16px";
        popup.appendChild(body);

        const metricLabels: string[] = (this.lastMatrix?.valueSources || []).map(src => src ? src.displayName : "Measure");

        // Gọi hàm lõi Drag & Drop HTML5 có sẵn để hiển thị dải danh sách
        this.createReorderSection(body, "Drag & Drop elements to reorder positions", this.measureOrder, metricLabels, (newOrder) => {
            this.measureOrder = newOrder;
            this.updateTreeAndRender();
            this.persistInternalState();
            this.renderReorderPopupContent(); // Vẽ lại giao diện để đồng bộ hóa dataset-index
        });

        const footer = document.createElement("div");
        footer.className = "pm-popup-footer";
        footer.style.cssText = "display: flex; gap: 8px; justify-content: flex-end; padding: 12px; border-top: 1px solid #cbd5e1;";

        const btnReset = document.createElement("button");
        btnReset.textContent = "Reset Default";
        btnReset.className = "pm-btn";
        btnReset.onclick = () => {
            const sources = this.lastMatrix?.valueSources || [];
            this.measureOrder = sources.map((_, i) => i);
            this.updateTreeAndRender();
            this.persistInternalState();
            this.renderReorderPopupContent();
        };
        footer.appendChild(btnReset);

        const btnClose = document.createElement("button");
        btnClose.textContent = "Close Panel";
        btnClose.className = "pm-btn";
        btnClose.onclick = () => this.closeAllPopups();
        footer.appendChild(btnClose);

        popup.appendChild(footer);
        this.makeDraggable(popup, header);
    }

    private toggleCheckFixPopup(): void {
        this.sortPopup.classList.add("pm-hidden");
        this.jsonWorkspacePopup.classList.add("pm-hidden");
        const isHidden = this.checkFixPopup.classList.toggle("pm-hidden");

        if (!isHidden) {
            this.backdrop.classList.remove("pm-hidden");
            this.renderCheckFixPopupContent();
            if (this.host && this.host.switchFocusModeState) {
                this.host.switchFocusModeState(true);
            }
        } else {
            this.closeAllPopups();
        }
    }

    private toggleJsonWorkspacePopup(): void {
        this.sortPopup.classList.add("pm-hidden");
        this.checkFixPopup.classList.add("pm-hidden");

        const isHidden = this.jsonWorkspacePopup.classList.toggle("pm-hidden");
        if (!isHidden) {
            this.backdrop.classList.remove("pm-hidden");
            this.renderJsonWorkspacePopupContent();
            if (this.host && this.host.switchFocusModeState) {
                this.host.switchFocusModeState(true);
            }
        } else {
            this.closeAllPopups();
        }
    }

    private renderJsonWorkspacePopupContent(): void {
        const popup = this.jsonWorkspacePopup;
        while (popup.firstChild) popup.removeChild(popup.firstChild);

        // Bộ hàm sao chép bộ nhớ đệm an toàn trong môi trường Sandbox của Power BI
        const secureCopy = (textToCopy: string) => {
            try {
                if (navigator.clipboard && navigator.clipboard.writeText) {
                    navigator.clipboard.writeText(textToCopy).catch(() => fallbackCopy(textToCopy));
                } else {
                    fallbackCopy(textToCopy);
                }
            } catch (e) {
                fallbackCopy(textToCopy);
            }
        };

        const fallbackCopy = (textToCopy: string) => {
            const dummy = document.createElement("textarea");
            dummy.value = textToCopy;
            dummy.style.position = "fixed";
            dummy.style.opacity = "0";
            document.body.appendChild(dummy);
            dummy.select();
            document.execCommand("copy");
            document.body.removeChild(dummy);
        };

        const activeMeasures: string[] = (this.lastMatrix?.valueSources || []).map(src => src ? src.displayName : "Measure");
        const activeDims: string[] = [...(this.metaRows || []), ...(this.metaCols || [])];
        const measuresStr: string = activeMeasures.join(", ");
        const dimsStr: string = activeDims.join(", ");

        // Bộ Engine định dạng Allman Style cao cấp cho văn bản JSON
        const allmanFormat = (obj: any, indentLevel: number = 0): string => {
            const spaces = "    ".repeat(indentLevel);
            const nextSpaces = "    ".repeat(indentLevel + 1);
            if (typeof obj !== "object" || obj === null) return JSON.stringify(obj);
            if (Array.isArray(obj)) {
                if (obj.length === 0) return "[]";
                const items = obj.map(item => allmanFormat(item, indentLevel + 1));
                return "[\n" + items.map(item => nextSpaces + item).join(",\n") + "\n" + spaces + "]";
            }
            const keys = Object.keys(obj);
            if (keys.length === 0) return "{}";
            const parts = keys.map(key => {
                const val = obj[key];
                if (typeof val === "object" && val !== null) {
                    // Ép dấu mở ngoặc { nhảy xuống dòng mới và tịnh tiến lề thẳng cột với Key
                    return `"${key}":\n${nextSpaces}${allmanFormat(val, indentLevel + 1)}`;
                }
                return `"${key}": ${JSON.stringify(val)}`;
            });
            return "{\n" + parts.map(p => nextSpaces + p).join(",\n") + "\n" + spaces + "}";
        };

        const defaultObj = {
            "measures": {
                "*": {
                    "alignment": "Center",
                    "textColor": "#1e293b",
                    "backgroundColor": "#ffffff",
                    "alternateTextColor": "#1e293b",
                    "alternateBackgroundColor": "#ffffff",
                    "fontFamily": "Segoe UI",
                    "fontSize": 10,
                    "bold": false,
                    "italic": false,
                    "underline": false,
                    "textWrap": true,
                    "switchValuesToRows": false,
                    "decimalPlaces": 2,
                    "displayUnits": "None"
                }
            }
        };
        const defaultJsonStr = allmanFormat(defaultObj, 0);

        let initialValue: string = this.formattingSettings.advancedFormatting?.jsonConfig?.value || "";

        try {
            let parsed = JSON.parse(initialValue);
            if (parsed["__HINT_HUONG_DAN__"]) {
                delete parsed["__HINT_HUONG_DAN__"];
            }
            initialValue = allmanFormat(parsed, 0);
        } catch (e) { }

        if (!initialValue || initialValue.trim() === "" || initialValue.includes("use strict")) {
            initialValue = defaultJsonStr;
        }

        const header = document.createElement("div");
        header.className = "pm-popup-header";
        header.style.cssText = "display: flex; align-items: center; justify-content: space-between; padding: 12px; border-bottom: 1px solid #cbd5e1; cursor: move;";

        const titleSpan = document.createElement("span");
        titleSpan.textContent = "🎨 Advanced Measure Styling & Formatting Workspace";
        header.appendChild(titleSpan);

        const workspaceToolbar = document.createElement("div");
        workspaceToolbar.style.cssText = "position: relative; margin-left: auto; margin-right: 12px; display: inline-block;";
        header.appendChild(workspaceToolbar);

        const btnColorPicker = document.createElement("button");
        btnColorPicker.className = "pm-btn";
        btnColorPicker.style.backgroundColor = "#ffffff";
        btnColorPicker.style.fontWeight = "600";
        btnColorPicker.innerHTML = "🎨 Fluent Color Palette <span style='font-size:7pt; color:#64748b;'>▼</span>";
        workspaceToolbar.appendChild(btnColorPicker);

        const fluentColorMenu = document.createElement("div");
        fluentColorMenu.className = "pm-fluent-color-dropdown pm-hidden";
        fluentColorMenu.style.cssText = "position: absolute; top: 32px; right: 0; width: 250px; background: #ffffff; border: 1px solid #cbd5e1; box-shadow: 0 10px 15px -3px rgba(0,0,0,0.1); border-radius: 4px; padding: 10px; z-index: 5000; font-family: 'Segoe UI', system-ui; text-align: left;";
        workspaceToolbar.appendChild(fluentColorMenu);

        btnColorPicker.onclick = (e) => {
            e.stopPropagation();
            fluentColorMenu.classList.toggle("pm-hidden");
        };

        // 🚀 ĐỊNH DẠNG KHUNG MENU: Nâng cấp kích thước và bật thanh cuộn dọc (Scrollbar) cho toàn bộ dropdown màu
        fluentColorMenu.style.cssText += "width: 320px; max-height: 430px; overflow-y: auto; padding: 12px; box-sizing: border-box; display: flex; flex-direction: column; gap: 12px;";

        const scrollbarStyle = document.createElement("style");
        scrollbarStyle.textContent = `
            .pm-fluent-color-dropdown::-webkit-scrollbar { width: 5px; }
            .pm-fluent-color-dropdown::-webkit-scrollbar-track { background: transparent; }
            .pm-fluent-color-dropdown::-webkit-scrollbar-thumb { background: #cbd5e1; border-radius: 4px; }
            .pm-fluent-color-dropdown::-webkit-scrollbar-thumb:hover { background: #94a3b8; }
        `;
        fluentColorMenu.appendChild(scrollbarStyle);

        // 🌟 ĐƯA LÊN ĐẦU: Tạo và ghim trực tiếp nút chọn màu nâng cao "More colors..." lên vị trí cao nhất của ô Menu
        const btnMoreColors = document.createElement("div");
        btnMoreColors.style.cssText = "font-size: 9pt; color: #2563eb; cursor: pointer; text-align: left; font-weight: 600; padding: 6px 10px; background: #eff6ff; border: 1px dashed #bfdbfe; border-radius: 4px; display: flex; align-items: center; gap: 6px; transition: background 0.1s; margin-bottom: 2px;";
        btnMoreColors.innerHTML = "🖌️ Advanced Color Picker (More colors...)";
        fluentColorMenu.appendChild(btnMoreColors);

        // Ghim khung Canvas đo màu nâng cao ngay dưới nút More colors để khi mở ra nó hiển thị ở vùng đỉnh đầu
        const advancedCanvasPanel = document.createElement("div");
        advancedCanvasPanel.style.cssText = "display: none; flex-direction: column; gap: 8px; border: 1px solid #cbd5e1; border-radius: 6px; padding: 10px; background: #fafafa;";
        fluentColorMenu.appendChild(advancedCanvasPanel);

        // Đường kẻ phân cách thẩm mỹ giữa khối công cụ đỉnh đầu và danh sách các dải màu bên dưới
        const menuDivider = document.createElement("div");
        menuDivider.style.cssText = "border-top: 1px solid #e2e8f0; margin: 2px 0;";
        fluentColorMenu.appendChild(menuDivider);

        // 🎯 ĐA DẠNG HÓA DẢI MÀU: Tích hợp đầy đủ 10 bộ chủ đề màu sắc từ mặc định, điểm nhấn cho đến xu hướng hiện đại
        const modernColorThemes = [
            {
                name: "🔷 Power BI Native Default (Mặc định gốc)",
                base: ["#ffffff", "#000000", "#118dff", "#12239e", "#e66c37", "#6b007b", "#e044a7", "#744ec2", "#d9b300", "#d64550"]
            },
            {
                name: "🚀 Cyberpunk Accent (Điểm nhấn Neon hiện đại)",
                base: ["#ffffff", "#0f172a", "#ff0055", "#00ffcc", "#9900ff", "#ffcc00", "#ff6600", "#0099ff", "#10b981", "#f43f5e"]
            },
            {
                name: "💼 Executive Premium (Lịch lãm doanh nghiệp)",
                base: ["#ffffff", "#1e293b", "#1e3a8a", "#2563eb", "#3b82f6", "#0284c7", "#0ea5e9", "#06b6d4", "#f59e0b", "#ef4444"]
            },
            {
                name: "👑 Luxury Emerald & Gold (Hoàng gia thượng lưu)",
                base: ["#ffffff", "#064e3b", "#047857", "#10b981", "#34d399", "#a7f3d0", "#b45309", "#d97706", "#f59e0b", "#fbbf24"]
            },
            {
                name: "🍂 Elegant Autumn (Cổ điển & Ấm áp)",
                base: ["#ffffff", "#271a11", "#8c6239", "#d9a05b", "#bf6733", "#a63f3f", "#78350f", "#b45309", "#f59e0b", "#7c2d12"]
            },
            {
                name: "🌊 Ocean Breeze (Xanh khơi mượt mà - Dịu mắt)",
                base: ["#ffffff", "#031b33", "#005ea2", "#0087cd", "#00a3e0", "#00b5e2", "#00cccb", "#007a87", "#00535c", "#003138"]
            },
            {
                name: "🔮 Neon Midnight (Tím điện tử huyền bí - Điểm nhấn cao)",
                base: ["#ffffff", "#090514", "#6d28d9", "#7c3aed", "#8b5cf6", "#a78bfa", "#c084fc", "#f43f5e", "#fb7185", "#fda4af"]
            },
            {
                name: "🍃 Fresh Mint & Sage (Bạc hà thảo mộc - Xu hướng sinh thái)",
                base: ["#ffffff", "#0f291b", "#059669", "#10b981", "#34d399", "#6ee7b7", "#a7f3d0", "#15803d", "#166534", "#14532d"]
            },
            {
                name: "🌸 Sakura Pastel (Hồng đào mơ mộng - Nhẹ nhàng)",
                base: ["#ffffff", "#311432", "#db2777", "#ec4899", "#f472b6", "#fbcfe8", "#ffe4e6", "#8b5cf6", "#a78bfa", "#c4b5fd"]
            },
            {
                name: "☕ Coffee & Cream (Nâu Latte tối giản - Sang trọng)",
                base: ["#ffffff", "#1c140e", "#6f4e37", "#8b5a2b", "#b5835a", "#d2b48c", "#e6ccb2", "#ede0d4", "#7c2d12", "#9a3412"]
            }
        ];

        // Hàm lõi hỗ trợ tính toán sắc độ tự động (Tint/Shade) cho ma trận lưới màu phẳng 6 dòng liên thông
        const blendHexColor = (hex: string, targetHex: string, percentage: number): string => {
            hex = hex.replace("#", ""); targetHex = targetHex.replace("#", "");
            const r1 = parseInt(hex.substring(0, 2), 16), g1 = parseInt(hex.substring(2, 4), 16), b1 = parseInt(hex.substring(4, 6), 16);
            const r2 = parseInt(targetHex.substring(0, 2), 16), g2 = parseInt(targetHex.substring(2, 4), 16), b2 = parseInt(targetHex.substring(4, 6), 16);
            const r = Math.round(r1 + (r2 - r1) * percentage), g = Math.round(g1 + (g2 - g1) * percentage), b = Math.round(b1 + (b2 - b1) * percentage);
            return "#" + ((1 << 24) + (r << 16) + (g << 8) + b).toString(16).slice(1);
        };

        // Thực hiện render đệ quy các khối lưới ma trận màu phân cấp
        modernColorThemes.forEach(theme => {
            const sectionContainer = document.createElement("div");
            sectionContainer.style.cssText = "display: flex; flex-direction: column; gap: 5px; width: 100%;";

            const themeTitle = document.createElement("div");
            themeTitle.style.cssText = "font-size: 8.5pt; font-weight: 700; color: #475569; text-align: left; border-left: 3px solid #64748b; padding-left: 6px; margin-bottom: 2px; user-select:none;";
            themeTitle.textContent = theme.name;
            sectionContainer.appendChild(themeTitle);

            const grid = document.createElement("div");
            grid.style.cssText = "display: grid; grid-template-columns: repeat(10, 1fr); gap: 4px; width: 100%;";

            // Tạo lập 6 dòng sắc độ chuẩn chỉ cấu trúc ma trận hệ thống của Power BI (Gốc ➔ Nhạt dần ➔ Đậm dần)
            const blendMatrix = [
                { target: "#ffffff", pct: 0.0 },
                { target: "#ffffff", pct: 0.8 },
                { target: "#ffffff", pct: 0.6 },
                { target: "#ffffff", pct: 0.4 },
                { target: "#000000", pct: 0.25 },
                { target: "#000000", pct: 0.50 }
            ];

            blendMatrix.forEach(matrixRow => {
                theme.base.forEach(baseColor => {
                    let finalColor = baseColor;
                    if (baseColor === "#ffffff" && matrixRow.target === "#ffffff") {
                        finalColor = blendHexColor("#ffffff", "#e2e8f0", matrixRow.pct);
                    } else if (baseColor === "#000000" && matrixRow.target === "#000000") {
                        finalColor = blendHexColor("#000000", "#94a3b8", matrixRow.pct);
                    } else {
                        finalColor = blendHexColor(baseColor, matrixRow.target, matrixRow.pct);
                    }

                    const cell = document.createElement("div");
                    cell.style.cssText = `background: ${finalColor}; height: 18px; border: 1px solid #cbd5e1; border-radius: 3px; cursor: pointer; transition: transform 0.08s;`;
                    cell.title = finalColor.toUpperCase();

                    cell.onmouseenter = () => cell.style.transform = "scale(1.15)";
                    cell.onmouseleave = () => cell.style.transform = "none";

                    cell.onclick = (ev) => {
                        ev.stopPropagation();
                        secureCopy(`"${finalColor}"`);
                        const oldHtml = btnColorPicker.innerHTML;
                        btnColorPicker.style.borderColor = "#16a34a";
                        btnColorPicker.innerHTML = `✓ Copied: ${finalColor.toUpperCase()}`;
                        setTimeout(() => {
                            btnColorPicker.style.borderColor = "#cbd5e1";
                            btnColorPicker.innerHTML = oldHtml;
                        }, 1200);
                        fluentColorMenu.classList.add("pm-hidden");
                    };
                    grid.appendChild(cell);
                });
            });

            sectionContainer.appendChild(grid);
            fluentColorMenu.appendChild(sectionContainer);
        });

        const btnBackToTheme = document.createElement("div");
        btnBackToTheme.style.cssText = "font-size: 8.5pt; color: #475569; cursor: pointer; text-align: left; margin-bottom: 4px; font-weight: 600;";
        btnBackToTheme.innerHTML = "‹ Back";
        btnBackToTheme.onclick = (ev) => {
            ev.stopPropagation();
            advancedCanvasPanel.style.display = "none";
        };
        advancedCanvasPanel.appendChild(btnBackToTheme);

        // 🚀 BỔ SUNG: Tiêm CSS Fluent UI để làm mượt thanh trượt cầu vồng giống hệt Hình 2
        // =========================================================================
        // 🎨 KHỐI MÃ SỬA LỖI HOÀN CHỈNH CHO COLOR PICKER (ĐÃ ĐỒNG BỘ THỨ TỰ BIẾN)
        // =========================================================================

        // Tiêm CSS Fluent UI để làm mượt thanh trượt cầu vồng giống hệt Hình 2
        const fluentSliderStyle = document.createElement("style");
        fluentSliderStyle.textContent = `
            .pm-fluent-hue-slider {
                -webkit-appearance: none;
                appearance: none;
                width: 100%;
                height: 12px;
                border-radius: 6px;
                background: linear-gradient(to right, #ff0000 0%, #ffff00 17%, #00ff00 33%, #00ffff 50%, #0000ff 67%, #ff00ff 83%, #ff0000 100%);
                outline: none;
                margin: 12px 0;
                cursor: pointer;
                border: 1px solid #cbd5e1;
            }
            .pm-fluent-hue-slider::-webkit-slider-thumb {
                -webkit-appearance: none;
                appearance: none;
                width: 18px;
                height: 18px;
                border-radius: 50%;
                background: #ffffff;
                border: 2px solid #475569;
                box-shadow: 0 2px 5px rgba(0,0,0,0.25);
                cursor: pointer;
            }
            .pm-fluent-hue-slider::-moz-range-thumb {
                width: 18px;
                height: 18px;
                border-radius: 50%;
                background: #ffffff;
                border: 2px solid #475569;
                box-shadow: 0 2px 5px rgba(0,0,0,0.25);
                cursor: pointer;
            }
        `;
        advancedCanvasPanel.appendChild(fluentSliderStyle);

        // =========================================================================
        // 🎨 BỘ CHỌN MÀU NÂNG CẤP CAO CẤP: KHẮC PHỤC TRIỆT ĐỂ LỖI KẸT THANH TRƯỢT HUE
        // =========================================================================
        const colorCanvas = document.createElement("canvas");
        colorCanvas.width = 230; colorCanvas.height = 120;
        colorCanvas.style.cssText = "cursor: crosshair; border-radius: 4px; border: 1px solid #cbd5e1;";
        advancedCanvasPanel.appendChild(colorCanvas);

        // 🚀 THAY THẾ: Tự dựng Bộ thanh trượt Hue bằng thẻ DIV để tránh bị Power BI nuốt sự kiện kéo chuột
        const hueSliderContainer = document.createElement("div");
        hueSliderContainer.style.cssText = "position: relative; width: 100%; height: 24px; display: flex; align-items: center; cursor: pointer; user-select: none; margin: 4px 0;";

        const hueTrack = document.createElement("div");
        hueTrack.style.cssText = "width: 100%; height: 12px; border-radius: 6px; background: linear-gradient(to right, #ff0000 0%, #ffff00 17%, #00ff00 33%, #00ffff 50%, #0000ff 67%, #ff00ff 83%, #ff0000 100%); border: 1px solid #cbd5e1;";
        hueSliderContainer.appendChild(hueTrack);

        const hueThumb = document.createElement("div");
        hueThumb.style.cssText = "position: absolute; top: 3px; left: 61%; width: 18px; height: 18px; border-radius: 50%; background: #ffffff; border: 2px solid #475569; box-shadow: 0 2px 5px rgba(0,0,0,0.25); transform: translateX(-50%); pointer-events: none;";
        hueSliderContainer.appendChild(hueThumb);
        advancedCanvasPanel.appendChild(hueSliderContainer);

        // Khởi tạo hàng hiển thị giá trị đầu ra màu sắc (Hex, Red, Green, Blue)
        const colorOutputRow = document.createElement("div");
        colorOutputRow.style.cssText = "display: grid; grid-template-columns: repeat(4, 1fr); gap: 4px; font-size: 8pt; font-family: system-ui, sans-serif; font-weight: 500; color: #475569; margin-top: 4px;";

        const wrapInput = (labelText: string, inputId: string) => {
            const div = document.createElement("div");
            div.style.cssText = "display: flex; flex-direction: column; gap: 2px;";
            const span = document.createElement("span"); span.textContent = labelText;
            const inp = document.createElement("input"); inp.type = "text"; inp.id = inputId;
            inp.style.cssText = "width: 100%; font-size: 8.5pt; padding: 2px; border: 1px solid #cbd5e1; border-radius: 2px; text-align: center; font-family: monospace;";
            div.appendChild(span); div.appendChild(inp);
            return { wrapper: div, input: inp };
        };

        const hexBlock = wrapInput("Hex", "cf_hex");
        const rBlock = wrapInput("Red", "cf_r");
        const gBlock = wrapInput("Green", "cf_g");
        const bBlock = wrapInput("Blue", "cf_b");

        colorOutputRow.appendChild(hexBlock.wrapper);
        colorOutputRow.appendChild(rBlock.wrapper);
        colorOutputRow.appendChild(gBlock.wrapper);
        colorOutputRow.appendChild(bBlock.wrapper);
        advancedCanvasPanel.appendChild(colorOutputRow);

        // Quản lý hệ thống State trạng thái tọa độ di động
        let markerX = 210;
        let markerY = 15;
        let currentHue = 220; // Quản lý chỉ số sắc độ (0 - 360) chạy ngầm ổn định
        let isDrawingOnCanvas = false;
        let isDraggingHue = false; // Flag cờ theo dõi trạng thái kéo dải cầu vồng

        const updateHueThumbPosition = (hue: number) => {
            const pct = (hue / 360) * 100;
            hueThumb.style.left = `${pct}%`;
        };

        const ctx = colorCanvas.getContext("2d")!;
        const drawCanvasSpectrum = (hueValue: number) => {
            ctx.clearRect(0, 0, 230, 120);

            let gradientColor = ctx.createLinearGradient(0, 0, 230, 0);
            gradientColor.addColorStop(0, "#ffffff");
            gradientColor.addColorStop(1, `hsl(${hueValue}, 100%, 50%)`);
            ctx.fillStyle = gradientColor; ctx.fillRect(0, 0, 230, 120);

            let gradientBlack = ctx.createLinearGradient(0, 0, 0, 120);
            gradientBlack.addColorStop(0, "rgba(0,0,0,0)");
            gradientBlack.addColorStop(1, "rgba(0,0,0,1)");
            ctx.fillStyle = gradientBlack; ctx.fillRect(0, 0, 230, 120);

            // Trích xuất mã màu tại pixel chỉ định
            const imgData = ctx.getImageData(markerX, markerY, 1, 1).data;
            const r = imgData[0], g = imgData[1], b = imgData[2];
            const hexStr = "#" + ((1 << 24) + (r << 16) + (g << 8) + b).toString(16).slice(1);

            hexBlock.input.value = hexStr.toUpperCase();
            rBlock.input.value = r.toString();
            gBlock.input.value = g.toString();
            bBlock.input.value = b.toString();

            // Vẽ vòng tròn tâm chọn màu Fluent UI viền nổi 3D sắc nét
            ctx.beginPath();
            ctx.arc(markerX, markerY, 7, 0, Math.PI * 2);
            ctx.strokeStyle = "#ffffff";
            ctx.lineWidth = 2.5;
            ctx.shadowColor = "rgba(0, 0, 0, 0.4)";
            ctx.shadowBlur = 3;
            ctx.stroke();
            ctx.shadowBlur = 0;
        };

        btnMoreColors.onclick = (ev) => {
            ev.stopPropagation();
            advancedCanvasPanel.style.display = "flex";
            updateHueThumbPosition(currentHue);
            drawCanvasSpectrum(currentHue);
        };

        const handleCanvasPick = (ev: MouseEvent) => {
            const rect = colorCanvas.getBoundingClientRect();
            markerX = Math.max(0, Math.min(229, ev.clientX - rect.left));
            markerY = Math.max(0, Math.min(119, ev.clientY - rect.top));
            drawCanvasSpectrum(currentHue);
        };

        // Hàm xử lý bắt tọa độ kéo thả chuột trên dải màu cầu vồng
        const handleHuePick = (ev: MouseEvent) => {
            const rect = hueTrack.getBoundingClientRect();
            const x = Math.max(0, Math.min(rect.width, ev.clientX - rect.left));
            currentHue = Math.round((x / rect.width) * 360);
            if (currentHue > 360) currentHue = 360;

            updateHueThumbPosition(currentHue);
            drawCanvasSpectrum(currentHue);
        };

        // Gán sự kiện click/down cho từng vùng khối cụ thể
        // 🚀 BẢO VỆ TUYỆT ĐỐI: Ngăn chặn mọi hành vi nhấn chuột từ bảng menu màu nổi bọt lên tiêu đề header làm dịch chuyển popup
        fluentColorMenu.onmousedown = (ev) => {
            ev.stopPropagation();
        };

        // Gán sự kiện click/down riêng biệt kết hợp chặn nổi bọt sự kiện cấp tốc
        colorCanvas.onmousedown = (ev) => {
            ev.stopPropagation(); // ← Vá lỗi chống dịch chuyển popup
            ev.preventDefault();
            isDrawingOnCanvas = true;
            handleCanvasPick(ev);
        };

        hueSliderContainer.onmousedown = (ev) => {
            ev.stopPropagation(); // Alb ← Vá lỗi chống dịch chuyển popup
            ev.preventDefault();
            isDraggingHue = true;
            handleHuePick(ev);
        };

        // 🚀 ĐỒNG BỘ WINDOW EVENT: Lắng nghe chuyển động chuột trên phạm vi toàn màn hình 
        // Giúp triệt tiêu hoàn toàn hiện tượng nghẽn hay mất dấu chuột khi di chuyển nhanh ngoài biên
        window.addEventListener("mousemove", (ev: MouseEvent) => {
            if (isDrawingOnCanvas) {
                handleCanvasPick(ev);
            } else if (isDraggingHue) {
                handleHuePick(ev);
            }
        });

        window.addEventListener("mouseup", () => {
            if (isDrawingOnCanvas || isDraggingHue) {
                isDrawingOnCanvas = false;
                isDraggingHue = false;

                const currentHex = hexBlock.input.value;
                secureCopy(`"${currentHex}"`);

                btnColorPicker.style.borderColor = "#16a34a";
                btnColorPicker.innerHTML = `✓ Copied: ${currentHex}`;
                setTimeout(() => {
                    btnColorPicker.style.borderColor = "#cbd5e1";
                    btnColorPicker.innerHTML = "🎨 Fluent Color Palette <span style='font-size:7pt; color:#64748b;'>▼</span>";
                }, 1500);
            }
        });

        popup.appendChild(header);

        const body = document.createElement("div");
        body.className = "pm-popup-body";
        body.style.cssText = "display: flex; flex: 1; overflow: hidden; padding: 12px; gap: 16px;";
        popup.appendChild(body);

        const guidePanel = document.createElement("div");
        guidePanel.style.cssText = "flex: 3.5; display: flex; flex-direction: column; background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 4px; padding: 12px; overflow-y: auto; font-family: 'Segoe UI', system-ui; font-size: 9pt; color: #334155; line-height: 1.5; text-align: left; user-select: text !important; -webkit-user-select: text !important;";

        guidePanel.innerHTML = `
   <div style="margin-bottom: 12px; padding: 2px 4px; font-family: 'Segoe UI', system-ui; font-size: 9pt; text-align: left; display: flex; flex-direction: column; gap: 4px;">
        <div><b>Measures hiện hành:</b> <span style="font-family: monospace; color:#059669; font-weight:700; background:#f0fdf4; padding:2px 4px; border-radius:3px;">${measuresStr || "[Trống]"}</span></div>
        <div><b>Dimensions hiện hành:</b> <span style="font-family: monospace; color:#2563eb; font-weight:700; background:#eff6ff; padding:2px 4px; border-radius:3px;">${dimsStr || "[Trống]"}</span></div>
    </div>

    <div style="margin-bottom: 12px; font-size: 8.5pt; color: #b45309; background: #fffbeb; padding: 8px 12px; border-radius: 4px; border: 1px solid #fef3c7; text-align: left; line-height: 1.4;">
        ⚠️ <b>Lưu ý quan trọng:</b> Toàn bộ nội dung cấu hình bắt buộc phải được bao bọc trong một cặp dấu <b>{ }</b> tổng ngoài cùng để đảm bảo tính hợp lệ của cấu trúc file JSON.
    </div>

    <div class="pm-accordion-header" style="font-weight: 700; font-size: 10pt; color: #0f172a; margin-top: 4px; margin-bottom: 6px; border-bottom: 1px solid #e2e8f0; padding: 6px 8px; cursor: pointer; display: flex; justify-content: space-between; align-items: center; border-left: 4px solid #16a34a; background: #f1f5f9; border-radius: 0 4px 4px 0; user-select: none;">                <span>📖 Hướng dẫn cấu hình Measure</span>
                <span class="pm-arrow" style="font-size: 8pt; color: #64748b;">►</span>
            </div>
            <div class="pm-accordion-content" style="display: none; margin-bottom: 10px; padding: 0 4px;">
                <div style="margin-bottom: 8px; margin-top: 6px; color: #64748b; font-size: 8.5pt;">*Dùng dấu <code style="font-family:monospace; background:#e2e8f0; padding:1px 3px; border-radius:3px;">"*"</code> để gán nhanh cho toàn bộ cột.</div>
                
                <ul style="margin: 0; padding-left: 16px; display: flex; flex-direction: column; gap: 4px; text-align: left;">
                    <li><b>alignment:</b> Căn lề chữ (<code style="color:#2563eb;">"Left"</code>, <code style="color:#2563eb;">"Center"</code>, <code style="color:#2563eb;">"Right"</code>)</li>
                    <li><b>textColor:</b> Màu chữ dòng chẵn (Ví dụ: <code style="color:#be185d;">"#1E293B"</code>)</li>
                    <li><b>backgroundColor:</b> Màu nền dòng chẵn (Ví dụ: <code style="color:#be185d;">"#FFFFFF"</code>)</li>
                    <li><b>alternateTextColor:</b> Màu chữ dòng lẻ xen kẽ (Ví dụ: <code style="color:#be185d;">"#1E293B"</code>)</li>
                    <li><b>alternateBackgroundColor:</b> Màu nền dòng lẻ xen kẽ (Ví dụ: <code style="color:#be185d;">"#F8FAFC"</code>)</li>
                    <li><b>fontFamily:</b> Phông chữ (Ví dụ: <code style="color:#b45309;">"Segoe UI"</code>, <code style="color:#b45309;">"Arial"</code>)</li>
                    <li><b>fontSize:</b> Cỡ chữ dạng số pt (Ví dụ: <code style="color:#059669;">11</code>, <code style="color:#059669;">12</code>)</li>
                    <li><b>bold / italic / underline:</b> Định dạng chữ (<code style="color:#059669;">true</code> / <code style="color:#059669;">false</code>)</li>
                    <li><b>textWrap:</b> Tự động xuống dòng (<code style="color:#059669;">true</code> / <code style="color:#059669;">false</code>)</li>
                    <li><b>switchValuesToRows:</b> Hiển thị Measure thành hàng dọc (<code style="color:#059669;">true</code> / <code style="color:#059669;">false</code>)</li>
                    <li><b>decimalPlaces:</b> Số chữ số thập phân (Ví dụ: <code style="color:#059669;">2</code>)</li>
                    <li><b>displayUnits:</b> Đơn vị rút gọn (<code style="color:#2563eb;">"None"</code>, <code style="color:#2563eb;">"Thousands"</code>, <code style="color:#2563eb;">"Millions"</code>, <code style="color:#2563eb;">"Billions"</code>, <code style="color:#2563eb;">"Trillions"</code>, <code style="color:#2563eb;">"K"</code>, <code style="color:#2563eb;">"M"</code>, <code style="color:#2563eb;">"B"</code>, <code style="color:#2563eb;">"T"</code>)</li>
                </ul>

                <div style="font-weight: 700; font-size: 9.5pt; color: #0f172a; margin-top: 14px; margin-bottom: 6px; border-bottom: 1px solid #e2e8f0; padding-bottom: 4px; text-align: left;">🎯 Mẫu luật Định dạng & Conditional Formatting</div>
                
      <div style="font-weight: 600; color: #475569; margin-bottom: 2px; font-size: 8.5pt; text-align: left;">Mẫu 1: Định dạng thuộc tính cơ bản (Font & Alignment)</div>
<div style="position: relative; margin-bottom: 12px; text-align: left;">
    <pre style="background: #e2e8f0; padding: 6px 32px 6px 6px; border-radius: 4px; font-size: 8pt; margin: 0; font-family: monospace; white-space: pre-wrap;">"measures":
{
    "*" :
    {
        "alignment": "Right",
        "textColor": "#1e293b",
        "backgroundColor": "#ffffff",
        "alternateTextColor": "#1e293b",
        "alternateBackgroundColor": "#ffffff",
        "fontFamily": "Segoe UI",
        "fontSize": 10,
        "bold": true,
        "italic": false,
        "underline": false,
        "textWrap": true,
        "switchValuesToRows": false,
        "decimalPlaces": 2,
        "displayUnits": "None"
    }
}</pre>
    <button class="pm-workspace-copy-btn" style="position: absolute; top: 4px; right: 4px; background: #ffffff; border: 1px solid #cbd5e1; border-radius: 3px; cursor: pointer; padding: 2px 4px; font-size: 8.5pt; display: flex; align-items: center; justify-content: center; box-shadow: 0 1px 2px rgba(0,0,0,0.05); z-index:10;" title="Copy cấu hình cơ bản">📋</button>
</div>

<div style="font-weight: 600; color: #2563eb; margin-bottom: 2px; font-size: 8.5pt; text-align: left;">Mẫu 2: Dải màu tự động (Gradient)</div>
<div style="position: relative; margin-bottom: 12px; text-align: left;">
    <pre style="background: #e2e8f0; padding: 6px 32px 6px 6px; border-radius: 4px; font-size: 8pt; margin: 0; font-family: monospace; white-space: pre-wrap;">"measures":
{
    "col1":
    {
        "conditionalFormatting":
        {
            "type": "gradient",
            "minColor": "#ffffff",
            "maxColor": "#bfdbfe"
        }
    }
}</pre>
    <button class="pm-workspace-copy-btn" style="position: absolute; top: 4px; right: 4px; background: #ffffff; border: 1px solid #cbd5e1; border-radius: 3px; cursor: pointer; padding: 2px 4px; font-size: 8.5pt; display: flex; align-items: center; justify-content: center; box-shadow: 0 1px 2px rgba(0,0,0,0.05); z-index:10;" title="Copy cấu hình Gradient">📋</button>
</div>

<div style="font-weight: 600; color: #059669; margin-bottom: 2px; font-size: 8.5pt; text-align: left;">Mẫu 3: Bộ quy định logic (Rules)</div>
<div style="position: relative; margin-bottom: 4px; text-align: left;">
    <pre style="background: #e2e8f0; padding: 6px 32px 6px 6px; border-radius: 4px; font-size: 8pt; margin: 0; font-family: monospace; white-space: pre-wrap;">"measures":
{
    "col2":
    {
        "conditionalFormatting":
        {
            "type": "rules",
            "rules":
            [
                {
                    "operator": "&lt;",
                    "value": 10,
                    "backgroundColor": "#fff1f2",
                    "textColor": "#dc2626"
                },
                {
                    "operator": "&gt;=",
                    "value": 10,
                    "backgroundColor": "#f0fdf4",
                    "textColor": "#15803d"
                }
            ]
        }
    }
}</pre>
    <button class="pm-workspace-copy-btn" style="position: absolute; top: 4px; right: 4px; background: #ffffff; border: 1px solid #cbd5e1; border-radius: 3px; cursor: pointer; padding: 2px 4px; font-size: 8.5pt; display: flex; align-items: center; justify-content: center; box-shadow: 0 1px 2px rgba(0,0,0,0.05); z-index:10;" title="Copy cấu hình Rules">📋</button>
</div>
            </div>

            <div class="pm-accordion-header" style="font-weight: 700; font-size: 10pt; color: #0f172a; margin-top: 10px; margin-bottom: 6px; border-bottom: 1px solid #e2e8f0; padding: 6px 8px; cursor: pointer; display: flex; justify-content: space-between; align-items: center; border-left: 4px solid #7c3aed; background: #f1f5f9; border-radius: 0 4px 4px 0; user-select: none;">
                <span>📊 Hướng dẫn cấu hình Total/Subtotal (3 Tầng Thừa Kế)</span>
                <span class="pm-arrow" style="font-size: 8pt; color: #64748b;">►</span>
            </div>
            <div class="pm-accordion-content" style="display: none; margin-bottom: 4px; padding: 0 4px;">
                <div style="margin-top: 6px; margin-bottom: 8px; font-size: 8.5pt; color: #475569; line-height: 1.4; text-align: left;">
                    Hệ thống Subtotals vận hành theo cơ chế thừa kế dòng chảy 3 tầng độc lập, giúp cấu hình ngắn gọn và tái sử dụng tối đa:
                </div>
                <ul style="margin: 0 0 10px 0; padding-left: 16px; display: flex; flex-direction: column; gap: 6px; text-align: left;">
                    <li><b>Tầng 1: Tổng quát chung (<code style="color:#7c3aed;">"*"</code>)</b> — Định nghĩa bộ khung định dạng cơ sở (Font, Cỡ chữ, Màu nền gốc) áp dụng bắc cầu cho cả trục hàng và trục cột.</li>
                    <li><b>Tầng 2: Cấu hình theo Trục riêng biệt (<code style="color:#2563eb;">"rowSubtotals"</code> / <code style="color:#be185d;">"columnSubtotals"</code>)</b> — Cho phép ghi đè các thuộc tính điều hướng của riêng trục đó (ví dụ: vị trí <code style="color:#monospace;">position</code>, nhãn tổng <code style="color:#monospace;">subtotalLabel</code>, cờ hiện <code style="color:#monospace;">showSubtotal</code>, hoặc cờ nhuộm nhãn chữ <code style="color:#monospace;">applyToLabels</code>).</li>
                    <li><b>Tầng 3: Chi tiết từng Cấp phân cấp của hàng (<code style="color:#059669;">"levels"</code>)</b> — Nằm bên trong khối hàng, chỉ cần khai báo một vài thuộc tính đặc thù muốn thay đổi tại cấp đó (các thuộc tính còn lại tự động thừa hưởng từ Tầng 2 và Tầng 1 đổ xuống).</li>
                </ul>

                <div class="pm-accordion-header" style="font-weight: 600; color: #2563eb; font-size: 8.5pt; margin-top: 4px; margin-bottom: 8px; cursor: pointer; display: inline-flex; align-items: center; gap: 4px; background: #eff6ff; padding: 2px 6px; border-radius: 4px; border: 1px dashed #bfdbfe; user-select: none;">
                    <span>✏️ Xem chi tiết các từ khóa định dạng ô tổng</span>
                    <span class="pm-arrow" style="font-size: 7pt; color: #2563eb;">►</span>
                </div>
                <div class="pm-accordion-content" style="display: none; margin-bottom: 12px; padding-left: 14px; border-left: 2px dashed #bfdbfe; text-align: left;">
                    <ul style="margin: 0; padding-left: 16px; display: flex; flex-direction: column; gap: 4px; font-size: 9pt;">
                        <li><b>labelStyle:</b> Khối chứa các thuộc tính định dạng riêng biệt cho ô <b>Nhãn chữ</b> (textColor, backgroundColor, bold, alignment,...)</li>
                        <li><b>valueStyle:</b> Khối chứa các thuộc tính định dạng riêng biệt cho các ô <b>Giá trị số</b> (textColor, backgroundColor, bold, decimalPlaces, displayUnits,...)</li>
                        <li><b>alignment:</b> Căn lề chữ (<code style="color:#2563eb;">"Left"</code>, <code style="color:#2563eb;">"Center"</code>, <code style="color:#2563eb;">"Right"</code>)</li>
                        <li><b>textColor / backgroundColor:</b> Mã màu chữ / màu nền ô tổng (Ví dụ: <code style="color:#be185d;">"#e2e8f0"</code>)</li>
                        <li><b>fontFamily / fontSize:</b> Tên phông chữ và cỡ chữ số pt (Ví dụ: <code style="color:#b45309;">"Segoe UI"</code>, <code style="color:#059669;">12</code>)</li>
                        <li><b>bold / italic / underline:</b> Định dạng kiểu chữ (<code style="color:#059669;">true</code> / <code style="color:#059669;">false</code>)</li>
                        <li><b>textWrap:</b> Tự động xuống dòng khi cột hẹp (<code style="color:#059669;">true</code> / <code style="color:#059669;">false</code>)</li>
                        <li><b>decimalPlaces / displayUnits:</b> Định dạng số thập phân và rút gọn đơn vị hiển thị.</li>
                    </ul>
                </div>

                <div style="font-weight: 600; color: #7c3aed; margin-bottom: 2px; font-size: 8.5pt; margin-top: 6px; text-align: left;">Mẫu 4: Cấu hình mẫu Tổng quát 3 Tầng trực quan (Tách biệt Chữ/Số)</div>
                <div style="position: relative; margin-bottom: 12px; text-align: left;">
                    <pre style="background: #e2e8f0; padding: 6px 32px 6px 6px; border-radius: 4px; font-size: 8pt; margin: 0; font-family: monospace; white-space: pre-wrap;">"subtotals":
{
    "*":
    {
        "showSubtotal": true,
        "subtotalLabel": "Total Chung 1",
        "position": "Top",
        "labelStyle":
        {
            "alignment": "Center",
            "textColor": "#2b6cb0",
            "backgroundColor": "#e2e8f0",
            "fontFamily": "Segoe UI",
            "fontSize": 12,
            "bold": true,
            "italic": false,
            "underline": true,
            "textWrap": true
        },
        "valueStyle":
        {
            "alignment": "Center",
            "textColor": "#2b6cb0",
            "backgroundColor": "#e2e8f0",
            "fontFamily": "Segoe UI",
            "fontSize": 12,
            "bold": true,
            "italic": false,
            "underline": true,
            "textWrap": true,
            "decimalPlaces": 2,
            "displayUnits": "None"
        }
    },
    "rowSubtotals":
    {
        "perRowLevel": true,
        "levels":
        {
            "sm_sales_channel":
            {
                "subtotalLabel": "Tổng Kênh Bán xx",
                "labelStyle": { "textColor": "#dc2626", "fontSize": 14, "italic": true },
                "valueStyle": { "textColor": "#dc2626", "fontSize": 16, "underline": true }
            }
        }
    },
    "columnSubtotals":
    {
        "position": "Right",
        "labelStyle": { "backgroundColor": "#cbd5e1" },
        "valueStyle": { "backgroundColor": "#cbd5e1" }
    }
}</pre>
                    <button class="pm-workspace-copy-btn" style="position: absolute; top: 4px; right: 4px; background: #ffffff; border: 1px solid #cbd5e1; border-radius: 3px; cursor: pointer; padding: 2px 4px; font-size: 8.5pt; display: flex; align-items: center; justify-content: center; box-shadow: 0 1px 2px rgba(0,0,0,0.05); z-index:10;" title="Copy cấu hình Subtotals">📋</button>
                </div>
                <div style="font-weight: 600; color: #be185d; margin-bottom: 2px; font-size: 8.5pt; text-align: left;">Mẫu 5: Cấu hình Tổng lớn (Grand Totals) phân tầng nâng cao (Tách biệt Chữ/Số)</div>
                <div style="position: relative; margin-bottom: 4px; text-align: left;">
                    <pre style="background: #e2e8f0; padding: 6px 32px 6px 6px; border-radius: 4px; font-size: 8pt; margin: 0; font-family: monospace; white-space: pre-wrap;">"grandTotals":
{
    "*":
    {
        "showGrandTotal": true,
        "position": "Top",
        "labelStyle":
        {
            "alignment": "Left",
            "textColor": "#1f4e78",
            "backgroundColor": "#cbd5e1",
            "fontFamily": "Segoe UI",
            "fontSize": 14,
            "bold": true,
            "italic": true
        },
        "valueStyle":
        {
            "alignment": "Center",
            "textColor": "#1f4e78",
            "backgroundColor": "#cbd5e1",
            "fontFamily": "Segoe UI",
            "fontSize": 14,
            "bold": true,
            "italic": true,
            "decimalPlaces": 2,
            "displayUnits": "None"
        }
    },
    "rowGrandTotal":
    {
        "subtotalLabel": "Grand Total"
    },
    "columnGrandTotal":
    {
        "position": "Right"
    }
}</pre>
                    <button class="pm-workspace-copy-btn" style="position: absolute; top: 4px; right: 4px; background: #ffffff; border: 1px solid #cbd5e1; border-radius: 3px; cursor: pointer; padding: 2px 4px; font-size: 8.5pt; display: flex; align-items: center; justify-content: center; box-shadow: 0 1px 2px rgba(0,0,0,0.05); z-index:10;" title="Copy cấu hình Grand Totals">📋</button>
                </div>
            </div>

            <div class="pm-accordion-header" style="font-weight: 700; font-size: 10pt; color: #0f172a; margin-top: 10px; margin-bottom: 6px; border-bottom: 1px solid #e2e8f0; padding: 6px 8px; cursor: pointer; display: flex; justify-content: space-between; align-items: center; border-left: 4px solid #2563eb; background: #f1f5f9; border-radius: 0 4px 4px 0; user-select: none;">
                <span>🔲 Hướng dẫn cấu hình Row/Col Headers (Phần 3)</span>
                <span class="pm-arrow" style="font-size: 8pt; color: #64748b;">►</span>
            </div>
    <div class="pm-accordion-content" style="display: none; margin-bottom: 4px; padding: 0 4px;">
    <ul style="margin: 0 0 6px 0; padding-left: 16px; display: flex; flex-direction: column; gap: 4px; margin-top: 6px; text-align: left;">
        <li><b>headers:</b> Cấu trúc bọc ngoài cùng dành cho Tiêu đề ma trận.</li>
        <li><b>rowHeaders / columnHeaders:</b> Nhánh chứa thuộc tính riêng cho toàn bộ Tiêu đề hàng / cột.</li>
        <li><b>measureHeaders:</b> Khối cấu hình chuyên dụng dành cho <b>Tiêu đề của các ô Measure</b> (Hỗ trợ cấu hình riêng biệt theo tên Measure).</li>
        <li><b>rowCorners:</b> Khối cấu hình chuyên dụng dành cho các <b>Ô góc phân cấp dòng</b> (Tên các trường dữ liệu dòng nằm trên thanh trần Header).</li>
        <li><b>"*" :</b> Phím cấu hình chung cho cả hàng và cột, khai báo ở lớp ngoài cùng của headers.</li>
        <li><b>levels:</b> Khối chứa thuộc tính riêng chi tiết cho từng cấp phân cấp (Tên trường Power BI).</li>
    </ul>

                <div class="pm-accordion-header" style="font-weight: 600; color: #2563eb; font-size: 8.5pt; margin-top: 4px; margin-bottom: 8px; cursor: pointer; display: inline-flex; align-items: center; gap: 4px; background: #eff6ff; padding: 2px 6px; border-radius: 4px; border: 1px dashed #bfdbfe; user-select: none;">
                    <span>✏️ Xem chi tiết 8 thuộc tính cấu hình Header được hỗ trợ</span>
                    <span class="pm-arrow" style="font-size: 7pt; color: #2563eb;">►</span>
                </div>
                <div class="pm-accordion-content" style="display: none; margin-bottom: 12px; padding-left: 14px; border-left: 2px dashed #bfdbfe; text-align: left;">
                    <ul style="margin: 0; padding-left: 16px; display: flex; flex-direction: column; gap: 4px; font-size: 9pt;">
                        <li><b>alignment:</b> Hướng căn lề tiêu đề (<code style="color:#2563eb;">"Left"</code>, <code style="color:#2563eb;">"Center"</code>, <code style="color:#2563eb;">"Right"</code>)</li>
                        <li><b>textColor:</b> Màu chữ tiêu đề (Ví dụ: <code style="color:#be185d;">"#000000"</code>)</li>
                        <li><b>backgroundColor:</b> Màu nền tiêu đề (Ví dụ: <code style="color:#be185d;">"#DBE5F1"</code>)</li>
                        <li><b>fontFamily:</b> Phông chữ tiêu đề (Ví dụ: <code style="color:#b45309;">"Segoe UI"</code>, <code style="color:#b45309;">"Arial"</code>)</li>
                        <li><b>fontSize:</b> Cỡ chữ tiêu đề dạng số pt (Ví dụ: <code style="color:#059669;">11</code>)</li>
                        <li><b>bold / italic / underline:</b> Định dạng kiểu chữ (<code style="color:#059669;">true</code> / <code style="color:#059669;">false</code>)</li>
                        <li><b>textWrap:</b> Xuống dòng tự động khi cột hẹp (<code style="color:#059669;">true</code> / <code style="color:#059669;">false</code>)</li>
                    </ul>
                </div>

                <div style="font-weight: 600; color: #2563eb; margin-bottom: 2px; font-size: 8.5pt; text-align: left; margin-top: 6px;">Mẫu 6: Cấu hình Tiêu đề ma trận (Headers) full option</div>
                <div style="position: relative; margin-bottom: 4px; text-align: left;">
          <pre style="background: #e2e8f0; padding: 6px 32px 6px 6px; border-radius: 4px; font-size: 8pt; margin: 0; font-family: monospace; white-space: pre-wrap;">"headers":
{
    "*":
    {
        "textColor": "#000000",
        "backgroundColor": "#dbe5f1",
        "alignment": "Center",
        "fontFamily": "Segoe UI",
        "fontSize": 11,
        "bold": false,
        "italic": false,
        "underline": false,
        "textWrap": true
    },
    "rowHeaders":
    {
        "backgroundColor": "#ffffff",
        "alignment": "Left",
        "levels":
        {
            "column 1":
            {
                "textColor": "#000000",
                "bold": true,
                "alignment": "Left",
                "fontSize": 11
            },
            "column 2":
            {
                "bold": false,
                "italic": true
            }
        }
    },
    "columnHeaders":
    {
        "alignment": "Center",
        "bold": true,
        "textWrap": true,
        "levels":
        {
            "column 1":
            {
                "textColor": "#1e3a8a",
                "backgroundColor": "#eff6ff"
            },
            "column 2":
            {
                "italic": true
            }
        }
    },
    "measureHeaders":
    {
        "*":
        {
            "bold": true,
            "backgroundColor": "#f1f5f9"
        },
        "GT đổi VC":
        {
            "textColor": "#dc2626",
            "alignment": "Right"
        }
    },
    "rowCorners":
    {
        "alignment": "Left",
        "italic": true,
        "levels":
        {
            "sm_sales_channel":
            {
                "fontSize": 14,
                "alignment": "Right",
                "textColor": "#e53e3e"
            }
        }
    }
}</pre>
                    <button class="pm-workspace-copy-btn" style="position: absolute; top: 4px; right: 4px; background: #ffffff; border: 1px solid #cbd5e1; border-radius: 3px; cursor: pointer; padding: 2px 4px; font-size: 8.5pt; display: flex; align-items: center; justify-content: center; box-shadow: 0 1px 2px rgba(0,0,0,0.05); z-index:10;" title="Copy mẫu cấu hình Headers">📋</button>
                </div>
            </div>
        `;
        body.appendChild(guidePanel);

        // =========================================================================
        // 🚀 LOGIC ĐÓNG MỞ CÁC ACCORDION DROPDOWN (HỖ TRỢ ĐỆ QUY ĐA TẦNG CHO CẢ DROPDOWN CON)
        // =========================================================================
        guidePanel.querySelectorAll(".pm-accordion-header").forEach((el: Element) => {
            const header = el as HTMLElement;
            header.onclick = (e: MouseEvent) => {
                e.stopPropagation(); // Ngăn chặn sự kiện nổi bọt làm kích hoạt nhầm lẫn sang dropdown cha
                const content = header.nextElementSibling as HTMLElement;
                const arrow = header.querySelector(".pm-arrow") as HTMLElement;

                if (content && content.classList.contains("pm-accordion-content")) {
                    const isHidden = content.style.display === "none";
                    content.style.display = isHidden ? "block" : "none";
                    if (arrow) {
                        arrow.textContent = isHidden ? "▼" : "►";
                    }
                }
            };
        });

        // =========================================================================
        // 🎯 TÍNH NĂNG CŨ: BẢO LƯU NGUYÊN VẸN 100% LOGIC COPY BUTTON CỦA BẠN
        // =========================================================================
        guidePanel.querySelectorAll(".pm-workspace-copy-btn").forEach((btn: any) => {
            btn.onclick = (e: MouseEvent) => {
                e.stopPropagation();
                const container = btn.parentElement;
                const preElement = container ? container.querySelector("pre") : null;
                if (preElement) {
                    const codeText = preElement.textContent || "";

                    const triggerSuccessState = () => {
                        btn.textContent = "✓";
                        btn.style.borderColor = "#16a34a";
                        btn.style.color = "#16a34a";
                        btn.style.backgroundColor = "#f0fdf4";
                        setTimeout(() => {
                            btn.textContent = "📋";
                            btn.style.borderColor = "#cbd5e1";
                            btn.style.color = "";
                            btn.style.backgroundColor = "#ffffff";
                        }, 1200);
                    };

                    try {
                        const tempTextArea = document.createElement("textarea");
                        tempTextArea.value = codeText;
                        tempTextArea.style.position = "fixed";
                        tempTextArea.style.top = "0";
                        tempTextArea.style.left = "0";
                        tempTextArea.style.opacity = "0";
                        document.body.appendChild(tempTextArea);

                        tempTextArea.focus();
                        tempTextArea.select();
                        const isSuccessful = document.execCommand("copy");
                        document.body.removeChild(tempTextArea);

                        if (isSuccessful) {
                            triggerSuccessState();
                            return;
                        }
                    } catch (err) {
                        console.warn("Fallback sao chép bằng thẻ tạm bị chặn, chuyển hướng API...", err);
                    }

                    if (navigator.clipboard && navigator.clipboard.writeText) {
                        navigator.clipboard.writeText(codeText).then(() => {
                            triggerSuccessState();
                        }).catch(err => {
                            console.error("Cả 2 cơ chế sao chép đều bị hệ thống Power BI chặn: ", err);
                        });
                    }
                }
            };
        });

        const editorSection = document.createElement("div");
        editorSection.className = "pm-reorder-section";
        editorSection.style.flex = "6.5";
        editorSection.style.display = "flex";
        editorSection.style.flexDirection = "column";

        const editorTitle = document.createElement("div");
        editorTitle.className = "pm-section-title";
        editorTitle.textContent = "💻 JSON Code Editor";
        editorSection.appendChild(editorTitle);

        // =========================================================================
        // 🌟 KHỞI TẠO BỘ KHUNG EDITOR WRAPPER ĐỒNG BỘ CAO CẤP
        // =========================================================================
        // 🔥 BỘ KHUNG TÌM KIẾM ĐA NĂNG (PHẦN 2): Khởi tạo thanh công cụ Search tích hợp nút điều hướng tịnh tiến vị trí
        // 🔥 BỘ KHUNG TÌM KIẾM ĐA NĂNG (PHẦN 2): Khởi tạo thanh công cụ Search tích hợp nút điều hướng tịnh tiến vị trí
        const searchContainer = document.createElement("div");
        searchContainer.style.cssText = "display: flex; gap: 6px; margin-bottom: 8px; align-items: center; width: 100%; position: relative;"; // Thêm vị trí relative để neo giữ hint box

        const searchInput = document.createElement("input");
        searchInput.type = "text";
        searchInput.placeholder = "🔍 Find configs, measures, dimensions or values...";
        searchInput.style.cssText = "flex: 1; padding: 5px 10px; font-size: 9.5pt; border: 1px solid #cbd5e1; border-radius: 4px; outline: none; box-sizing: border-box; font-family: system-ui, sans-serif;";

        const btnPrevSearch = document.createElement("button");
        btnPrevSearch.className = "pm-btn"; btnPrevSearch.textContent = "‹ Prev"; btnPrevSearch.style.cssText = "padding: 3px 10px; font-size: 9pt; margin: 0;";

        const btnNextSearch = document.createElement("button");
        btnNextSearch.className = "pm-btn"; btnNextSearch.textContent = "Next ›"; btnNextSearch.style.cssText = "padding: 3px 10px; font-size: 9pt; margin: 0;";

        const searchStatusText = document.createElement("span");
        searchStatusText.style.cssText = "font-size: 8.5pt; color: #64748b; margin-left: 4px; font-family: monospace; min-width: 45px; text-align: center;";
        searchStatusText.textContent = "0/0";

        // 🌟 KHỞI TẠO SEARCH HINT BOX: Hộp gợi ý tự động hiển thị danh mục từ khóa ngay dưới ô tìm kiếm
        const searchHintBox = document.createElement("div");
        searchHintBox.style.cssText = "position: absolute; display: none; width: calc(100% - 160px); max-height: 140px; background: #ffffff; border: 1px solid #cbd5e1; box-shadow: 0 4px 12px rgba(0,0,0,0.15); border-radius: 4px; overflow-y: auto; z-index: 9999; font-family: Consolas, monospace; font-size: 9pt; top: 32px; left: 0;";

        searchContainer.appendChild(searchInput);
        searchContainer.appendChild(btnPrevSearch);
        searchContainer.appendChild(btnNextSearch);
        searchContainer.appendChild(searchStatusText);
        searchContainer.appendChild(searchHintBox); // Đẩy hộp gợi ý vào khung bọc
        editorSection.appendChild(searchContainer); // Chèn thanh tìm kiếm lên đầu vùng nhập liệu

        // =========================================================================
        // 🌟 KHỞI TẠO BỘ KHUNG EDITOR WRAPPER ĐỒNG BỘ CAO CẤP
        // =========================================================================
        const editorWrapper = document.createElement("div");
        editorWrapper.style.cssText = "flex: 1; display: flex; border: 1px solid #cbd5e1; border-radius: 4px; background: #ffffff; overflow: hidden; position: relative;";

        // Gutter hiển thị số dòng bên trái
        const lineNumbersGutter = document.createElement("div");
        lineNumbersGutter.style.cssText = "width: 48px; background: #f1f5f9; color: #94a3b8; text-align: right; user-select: none; overflow: hidden; border-right: 1px solid #cbd5e1; padding: 12px 0; box-sizing: border-box; font-family: Consolas, Monaco, monospace; font-size: 10pt; line-height: 20px; z-index: 3;";

        // Khu vực nhập văn bản chính
        const textarea = document.createElement("textarea");
        textarea.style.cssText = "flex: 1; border: none; outline: none; padding: 12px; resize: none; background: #ffffff; color: #0f172a; white-space: pre; overflow-x: auto; font-family: Consolas, Monaco, monospace; font-size: 10pt; line-height: 20px; margin: 0; position: relative; z-index: 2;";
        textarea.value = initialValue;

        // 🔥 LƯỚI ĐỊNH DẠNG DỌC (INDENTATION GUIDES): Sử dụng ch unit gradient để vẽ vạch dọc mảnh nhạt cứ mỗi 4 ký tự thụt đầu dòng (Khớp chuẩn 12px padding biên)
        textarea.style.setProperty("background-image", "linear-gradient(to right, rgba(148, 163, 184, 0.12) 1px, transparent 1px)", "important");
        textarea.style.setProperty("background-size", "4ch 100%", "important");
        textarea.style.setProperty("background-position", "12px 0", "important");
        textarea.style.setProperty("background-repeat", "repeat-x", "important");

        editorWrapper.appendChild(lineNumbersGutter);
        editorWrapper.appendChild(textarea);
        editorSection.appendChild(editorWrapper);

        // Khóa đồng bộ cuộn dọc 2 chiều siêu mượt độc lập giữa văn bản và Pane số dòng
        textarea.onscroll = () => {
            lineNumbersGutter.scrollTop = textarea.scrollTop;
        };

        // 🔥 BỘ ENGINE ĐƯỢC NÂNG CẤP: Nhận thêm tham số searchQuery để quét và nhuộm sáng toàn bộ dòng khớp từ khóa
        const updateEditorMetrics = (highlightErrorLine?: number, activeBraceLine?: number, matchingBraceLine?: number, searchQuery?: string) => {
            const lines = textarea.value.split("\n");
            lineNumbersGutter.innerHTML = ""; // Làm sạch Gutter trước khi vẽ lại

            const accentColors = ["#1d4ed8", "#be185d", "#15803d", "#b45309", "#7c3aed"];
            const bodyBackgrounds = ["#eff6ff", "#fdf2f8", "#f0fdf4", "#fffbeb", "#f5f3ff"];

            let currentBlockIndex = -1;
            let currentDepth = 0;

            const lineMeta = lines.map((lineText) => {
                const trimmed = lineText.trim();
                // 🚀 CẢI TIẾN THẦN TỐC: Nhận diện chính xác Header khối bọc kể cả khi dấu { nằm độc lập ở dòng tiếp theo
                const isBlockHeader = ((currentDepth === 1) || (currentDepth === 2)) &&
                    (/^"([^"\\]|\\.)*"\s*:\s*\{/.test(trimmed) || /^"([^"\\]|\\.)*"\s*:\s*$/.test(trimmed));

                if (isBlockHeader) {
                    currentBlockIndex++;
                }

                const meta = {
                    isHeader: isBlockHeader,
                    blockId: isBlockHeader ? currentBlockIndex : (currentDepth > 1 ? currentBlockIndex : -1)
                };

                // Đo đạc độ sâu của ngoặc để gom toàn bộ cấu hình con lồng nhau (như rules, conditionalFormatting) vào chung một khối màu
                for (let i = 0; i < lineText.length; i++) {
                    const char = lineText[i];
                    if (char === '{' || char === '[') currentDepth++;
                    if (char === '}' || char === ']') currentDepth--;
                }

                if (currentDepth <= 1 && !isBlockHeader) {
                    meta.blockId = -1;
                }
                return meta;
            });

            lines.forEach((lineText, idx) => {
                const lineNum = idx + 1;
                const meta = lineMeta[idx];

                // Khởi tạo từng ô số dòng trong Pane Gutter track
                const rowGutter = document.createElement("div");
                rowGutter.style.cssText = "height: 20px; line-height: 20px; padding-right: 10px; box-sizing: border-box; font-size: 9.5pt; width: 100%; display: block; text-align: right; transition: all 0.1s ease; border-left: 4px solid transparent;";
                rowGutter.textContent = lineNum.toString();

                if (meta.isHeader) {
                    // Dòng chứa Keyword tên cột: Giữ nền trong suốt, chữ in đậm Slate sẫm phân chia phân đoạn
                    rowGutter.style.backgroundColor = "transparent";
                    rowGutter.style.fontWeight = "700";
                    rowGutter.style.color = "#0f172a";
                    rowGutter.style.borderLeft = "4px solid transparent";
                } else if (meta.blockId >= 0) {
                    // Toàn bộ dòng thuộc tính bên trong: Nhuộm màu nền sáng dịu và cắm cờ biên trái chỉ thị sắc nét lên Pane số dòng
                    rowGutter.style.backgroundColor = bodyBackgrounds[meta.blockId % bodyBackgrounds.length];
                    rowGutter.style.borderLeft = `4px solid ${accentColors[meta.blockId % accentColors.length]}`;
                    rowGutter.style.color = accentColors[meta.blockId % accentColors.length];
                    rowGutter.style.fontWeight = "600";
                } else {
                    // Các vùng đóng ngoặc hoặc vùng trống nằm ngoài khối
                    rowGutter.style.backgroundColor = "transparent";
                    rowGutter.style.color = "#94a3b8";
                    rowGutter.style.fontWeight = "normal";
                }

                // Thiết lập cảnh báo đỏ trực tiếp đè lên Pane số nếu dòng phát hiện lỗi cú pháp nghiêm trọng
                if (highlightErrorLine && lineNum === highlightErrorLine) {
                    rowGutter.style.setProperty("background-color", "#fee2e2", "important");
                    rowGutter.style.setProperty("color", "#dc2626", "important");
                    rowGutter.style.setProperty("font-weight", "700", "important");
                    rowGutter.style.setProperty("border-left", "4px solid #dc2626", "important");
                }
                // 🔥 ĐÈN NGOẶC SÁNG: Nhuộm màu hổ phách ấm áp làm nổi bật cặp số dòng chứa ngoặc mở/đóng khớp nhau
                else if (lineNum === activeBraceLine || lineNum === matchingBraceLine) {
                    rowGutter.style.setProperty("background-color", "#fef3c7", "important");
                    rowGutter.style.setProperty("color", "#d97706", "important");
                    rowGutter.style.setProperty("font-weight", "700", "important");
                    rowGutter.style.setProperty("border-left", "4px solid #d97706", "important");
                }
                // 🔥 HIGHTLIGHT TÌM KIẾM TỨC THÌ: Nếu dòng chứa từ khóa tìm kiếm, nhuộm nền vàng Neon rực rỡ toàn bộ mốc dòng đó
                else if (searchQuery && searchQuery.trim().length > 0 && lineText.toLowerCase().includes(searchQuery.toLowerCase())) {
                    rowGutter.style.setProperty("background-color", "#fef08a", "important");
                    rowGutter.style.setProperty("color", "#854d0e", "important");
                    rowGutter.style.setProperty("font-weight", "700", "important");
                    rowGutter.style.setProperty("border-left", "4px solid #eab308", "important");
                }

                lineNumbersGutter.appendChild(rowGutter);
            });
        };

        // 🔥 BỘ KHUNG TÌM KIẾM VÀ GỢI Ý THÔNG MINH (PHẦN 2): Quản lý trạng thái con chạy của Search Engine nâng cao
        // 🔥 BỘ KHUNG TÌM KIẾM VÀ GỢI Ý THÔNG MINH (PHẦN 2): Quản lý trạng thái con chạy của Search Engine nâng cao
        let searchPositions: number[] = [];
        let currentSearchMatchIdx = -1;

        const executeTextSearch = (keepIndex: boolean = false, shouldFocus: boolean = true) => {
            const query = searchInput.value.toLowerCase();
            const content = textarea.value.toLowerCase();
            searchPositions = [];

            if (!query) {
                currentSearchMatchIdx = -1;
                searchStatusText.textContent = "0/0";
                return;
            }

            let pos = content.indexOf(query);
            while (pos !== -1) {
                searchPositions.push(pos);
                pos = content.indexOf(query, pos + query.length);
            }

            if (searchPositions.length > 0) {
                if (!keepIndex) currentSearchMatchIdx = 0;
                searchStatusText.textContent = `${currentSearchMatchIdx + 1}/${searchPositions.length}`;

                const targetPos = searchPositions[currentSearchMatchIdx];

                // 🔥 FIX CHÍ MẠNG: Chỉ focus vào biệt khu textarea khi bấm Next/Prev hoặc Enter, tránh cướp tiêu điểm khi đang gõ query
                if (shouldFocus) {
                    textarea.focus();
                }
                textarea.setSelectionRange(targetPos, targetPos + query.length);

                // Tính toán dòng để tự động cuộn màn hình mượt mà
                const linesBefore = textarea.value.substring(0, targetPos).split("\n");
                const targetScrollTop = Math.max(0, (linesBefore.length - 4) * 20);
                textarea.scrollTop = targetScrollTop;
                lineNumbersGutter.scrollTop = targetScrollTop;
            } else {
                currentSearchMatchIdx = -1;
                searchStatusText.textContent = "0/0";
            }
        };

        // 🔥 BIẾN THEO DÕI TRẠNG THÁI CON CHẠY CHO DROPDOWN CỦA Ô SEARCH (BIỆT LẬP HOÀN TOÀN)
        let activeSearchHintIndex = 0;
        let currentSearchMatches: string[] = [];

        const insertSelectedSearchHint = (term: string) => {
            searchInput.value = term;
            searchHintBox.style.display = "none";
            currentSearchMatches = [];
            executeTextSearch(false, true);
            updateEditorMetrics(undefined, undefined, undefined, term);
        };

        // Khi đang gõ chữ: Kích hoạt đồng thời highlight Gutter vàng Neon và gọi bảng gợi ý gợi nhớ từ khóa (Real-time)
        searchInput.oninput = () => {
            const query = searchInput.value.trim();
            executeTextSearch(false, false);

            // Đồng bộ truyền tín hiệu từ khóa xuống Gutter quét màu lập tức
            updateEditorMetrics(undefined, undefined, undefined, query);

            // --- LUỒNG XỬ LÝ SEARCH HINT DROPDOWN ---
            if (query.length > 0) {
                searchHintBox.innerHTML = "";
                const allSearchTerms = [...keyDictionary, ...activeMeasures, ...activeDims];
                currentSearchMatches = allSearchTerms.filter(term => term.toLowerCase().includes(query.toLowerCase()) && term.toLowerCase() !== query.toLowerCase());
                activeSearchHintIndex = 0; // Reset tiêu điểm về ô đầu tiên mỗi khi gõ từ mới

                if (currentSearchMatches.length > 0) {
                    currentSearchMatches.forEach((term, idx) => {
                        const row = document.createElement("div");
                        row.style.cssText = "padding: 5px 10px; cursor: pointer; color: #334155; border-bottom: 1px dashed #f1f5f9; text-align: left; transition: background 0.05s;";
                        if (idx === 0) row.style.cssText += "background: #eff6ff; font-weight: 600;";

                        const isMetric = activeMeasures.includes(term);
                        const isDim = activeDims.includes(term);
                        const prefix = isMetric ? '<span style="color:#2563eb;font-weight:700;margin-right:6px;">[M]</span>' : (isDim ? '<span style="color:#be185d;font-weight:700;margin-right:6px;">[D]</span>' : '<span style="color:#7c3aed;font-weight:700;margin-right:6px;">[K]</span>');

                        row.innerHTML = prefix + term;
                        row.onclick = (e) => {
                            e.stopPropagation();
                            insertSelectedSearchHint(term);
                        };
                        searchHintBox.appendChild(row);
                    });
                    searchHintBox.style.display = "block";
                } else {
                    searchHintBox.style.display = "none";
                    currentSearchMatches = [];
                }
            } else {
                searchHintBox.style.display = "none";
                currentSearchMatches = [];
            }
        };

        // Ẩn hộp gợi ý tìm kiếm khi click ra ngoài vùng Search
        document.addEventListener("click", () => {
            searchHintBox.style.display = "none";
            currentSearchMatches = [];
        });
        searchInput.onclick = (e) => e.stopPropagation();

        // ⚡ NÂNG CẤP CHÍ MẠNG: Lắng nghe phím mũi tên lên/xuống, Tab và Enter để điều khiển ô chọn gợi ý Search Hint Box
        searchInput.onkeydown = (e: KeyboardEvent) => {
            if (searchHintBox.style.display === "block" && currentSearchMatches.length > 0) {
                const rows = searchHintBox.children;

                if (e.key === "ArrowDown") {
                    e.preventDefault();
                    (rows[activeSearchHintIndex] as HTMLElement).style.cssText = "padding: 5px 10px; cursor: pointer; color: #334155; border-bottom: 1px dashed #f1f5f9; text-align: left;";
                    activeSearchHintIndex = (activeSearchHintIndex + 1) % currentSearchMatches.length;
                    (rows[activeSearchHintIndex] as HTMLElement).style.cssText = "padding: 5px 10px; cursor: pointer; color: #334155; border-bottom: 1px dashed #f1f5f9; text-align: left; background: #eff6ff; font-weight: 600;";
                    rows[activeSearchHintIndex].scrollIntoView({ block: "nearest" });
                    return;
                }
                else if (e.key === "ArrowUp") {
                    e.preventDefault();
                    (rows[activeSearchHintIndex] as HTMLElement).style.cssText = "padding: 5px 10px; cursor: pointer; color: #334155; border-bottom: 1px dashed #f1f5f9; text-align: left;";
                    activeSearchHintIndex = (activeSearchHintIndex - 1 + currentSearchMatches.length) % currentSearchMatches.length;
                    (rows[activeSearchHintIndex] as HTMLElement).style.cssText = "padding: 5px 10px; cursor: pointer; color: #334155; border-bottom: 1px dashed #f1f5f9; text-align: left; background: #eff6ff; font-weight: 600;";
                    rows[activeSearchHintIndex].scrollIntoView({ block: "nearest" });
                    return;
                }
                else if (e.key === "Enter" || e.key === "Tab") {
                    e.preventDefault();
                    const chosenTerm = currentSearchMatches[activeSearchHintIndex];
                    insertSelectedSearchHint(chosenTerm);
                    return;
                }
                else if (e.key === "Escape") {
                    searchHintBox.style.display = "none";
                    currentSearchMatches = [];
                    return;
                }
            }

            // Fallback điều hướng tịnh tiến Next/Prev nguyên bản khi hộp gợi ý Hint Box đang đóng
            if (e.key === "Enter" && searchPositions.length > 0) {
                e.preventDefault();
                executeTextSearch(true, true);
            }
        };

        btnNextSearch.onclick = (e) => {
            e.stopPropagation();
            if (searchPositions.length > 0) {
                currentSearchMatchIdx = (currentSearchMatchIdx + 1) % searchPositions.length;
                executeTextSearch(true, true);
            }
        };
        btnPrevSearch.onclick = (e) => {
            e.stopPropagation();
            if (searchPositions.length > 0) {
                currentSearchMatchIdx = (currentSearchMatchIdx - 1 + searchPositions.length) % searchPositions.length;
                executeTextSearch(true, true);
            }
        };

        // 🔥 ĐỒNG BỘ TRẠNG THÁI CHUỘT/PHÍM: Quét tìm dấu ngoặc tương ứng khi click chuột hoặc di chuyển phím để kích hoạt Gutter Glow
        const checkAndHighlightBrackets = () => {
            const text = textarea.value;
            const cursor = textarea.selectionStart;

            let charToCheck = text[cursor];
            let charPos = cursor;

            if (charToCheck !== '{' && charToCheck !== '}' && charToCheck !== '[' && charToCheck !== ']') {
                charToCheck = text[cursor - 1];
                charPos = cursor - 1;
            }

            if (charToCheck === '{' || charToCheck === '}' || charToCheck === '[' || charToCheck === ']') {
                const activeLine = text.substring(0, charPos).split("\n").length;
                let matchPos = -1;

                if (charToCheck === '{' || charToCheck === '[') {
                    const openChar = charToCheck;
                    const closeChar = openChar === '{' ? '}' : ']';
                    let count = 1;
                    for (let i = charPos + 1; i < text.length; i++) {
                        if (text[i] === openChar) count++;
                        if (text[i] === closeChar) count--;
                        if (count === 0) { matchPos = i; break; }
                    }
                } else {
                    const closeChar = charToCheck;
                    const openChar = closeChar === '}' ? '{' : '[';
                    let count = 1;
                    for (let i = charPos - 1; i >= 0; i--) {
                        if (text[i] === closeChar) count++;
                        if (text[i] === openChar) count--;
                        if (count === 0) { matchPos = i; break; }
                    }
                }

                if (matchPos >= 0) {
                    const matchingLine = text.substring(0, matchPos).split("\n").length;
                    updateEditorMetrics(undefined, activeLine, matchingLine);
                    return;
                }
            }
            updateEditorMetrics(); // Trả về giao diện Gutter thường nếu không đứng cạnh ngoặc
        };

        textarea.oninput = () => {
            checkAndHighlightBrackets();
        };
        textarea.onkeyup = () => { checkAndHighlightBrackets(); };
        textarea.onclick = () => { checkAndHighlightBrackets(); };

        setTimeout(() => { updateEditorMetrics(); }, 50);

        const autofixLogPanel = document.createElement("div");
        autofixLogPanel.style.cssText = "margin-top: 8px; padding: 8px 12px; background: #fffbeb; border: 1px solid #fef3c7; border-radius: 6px; color: #b45309; font-size: 8.5pt; max-height: 90px; overflow-y: auto; display: none; text-align: left; font-family: system-ui, sans-serif; line-height: 1.4;";
        editorSection.appendChild(autofixLogPanel);

        body.appendChild(editorSection);

        const hintBox = document.createElement("div");
        hintBox.style.cssText = "position: absolute; display: none; width: 250px; max-height: 160px; background: #ffffff; border: 1px solid #94a3b8; box-shadow: 0 4px 12px rgba(0,0,0,0.15); border-radius: 4px; overflow-y: auto; z-index: 9999; font-family: Consolas, monospace; font-size: 9.5pt;";
        body.appendChild(hintBox);

        const keyDictionary = [
            "alignment", "textColor", "backgroundColor", "fontFamily", "fontSize",
            "bold", "italic", "underline", "textWrap", "decimalPlaces", "displayUnits",
            "conditionalFormatting", "type", "gradient", "rules", "minColor", "maxColor",
            "operator", "value", "switchValuesToRows", "alternateTextColor", "alternateBackgroundColor",
            "subtotals", "grandTotals", "rowSubtotals", "columnSubtotals", "rowGrandTotal",
            "columnGrandTotal", "showSubtotal", "showGrandTotal", "subtotalLabel", "position", "applyToLabels",
            "perRowLevel", "levels", "headers", "rowHeaders", "columnHeaders", "measureHeaders", "rowCorners", "measures", "virtualMeasures", "labelStyle", "valueStyle"
        ];
        const valueContextMap: { [key: string]: string[] } = {
            "displayUnits": ["None", "Thousands", "Millions", "Billions", "Trillions", "K", "M", "B", "T"],
            "alignment": ["Left", "Center", "Right"],
            "bold": ["true", "false"],
            "italic": ["true", "false"],
            "underline": ["true", "false"],
            "textWrap": ["true", "false"],
            "switchValuesToRows": ["true", "false"],
            "applyToLabels": ["true", "false"],
            "perRowLevel": ["true", "false"],
            "showSubtotal": ["true", "false"],
            "showGrandTotal": ["true", "false"],
            "type": ["gradient", "rules"],
            "operator": ["<", ">", "<=", ">=", "=="],
            "position": ["Top", "Bottom", "Left", "Right"],
            "fontFamily": ["Segoe UI", "Segoe UI Semibold", "Segoe UI Light", "Arial", "Calibri", "Cambria", "Georgia", "Helvetica", "Impact", "Lucida Sans", "Tahoma", "Times New Roman", "Trebuchet MS", "Verdana"]
        };

        let activeHintIndex = 0;
        let currentMatches: string[] = [];
        const hideHintBox = () => { hintBox.style.display = "none"; currentMatches = []; };

        textarea.oninput = () => {
            updateEditorMetrics(); // Gọi cập nhật layout vẽ Card block

            const cursor = textarea.selectionStart;
            const text = textarea.value;

            let startIdx = cursor - 1;
            while (startIdx >= 0 && /[a-zA-Z0-9_*"\u00A0-\uFFFF]/.test(text[startIdx])) startIdx--;
            startIdx++;
            const currentWord = text.substring(startIdx, cursor).replace(/"/g, "").trim();

            if (currentWord.length > 0) {
                let scopeKey = "";
                let scanIdx = startIdx - 1;
                let colonFound = false;
                while (scanIdx >= 0 && !colonFound) {
                    if (text[scanIdx] === ":") colonFound = true;
                    if (text[scanIdx] === "}" || text[scanIdx] === ",") break;
                    scanIdx--;
                }
                if (colonFound) {
                    while (scanIdx >= 0 && !/[a-zA-Z0-9_]/.test(text[scanIdx])) scanIdx--;
                    let endKeyIdx = scanIdx + 1;
                    while (scanIdx >= 0 && /[a-zA-Z0-9_]/.test(text[scanIdx])) scanIdx--;
                    scopeKey = text.substring(scanIdx + 1, endKeyIdx).trim();
                }

                if (scopeKey && valueContextMap[scopeKey]) {
                    currentMatches = valueContextMap[scopeKey].filter((w: string) => w.toLowerCase().startsWith(currentWord.toLowerCase()) && w !== currentWord);
                } else {
                    currentMatches = keyDictionary.filter((w: string) => w.toLowerCase().startsWith(currentWord.toLowerCase()) && w !== currentWord);
                    activeMeasures.forEach((m: string) => {
                        if (m.toLowerCase().startsWith(currentWord.toLowerCase()) && m !== currentWord) {
                            currentMatches.push(m);
                        }
                    });
                    activeDims.forEach((d: string) => {
                        if (d.toLowerCase().startsWith(currentWord.toLowerCase()) && d !== currentWord && !currentMatches.includes(d)) {
                            currentMatches.push(d);
                        }
                    });
                }

                if (currentMatches.length > 0) {
                    hintBox.innerHTML = ""; activeHintIndex = 0;
                    currentMatches.forEach((match: string, idx: number) => {
                        const row = document.createElement("div");
                        row.style.cssText = "padding: 4px 10px; cursor: pointer; color: #1e293b;";
                        if (idx === 0) row.style.cssText += "background: #eff6ff; font-weight:600;";

                        const isValueType = scopeKey && valueContextMap[scopeKey];
                        row.innerHTML = `<span style="color:${isValueType ? '#be185d' : '#2563eb'}; font-weight:700; margin-right:6px;">${isValueType ? '[V]' : '[K]'}</span>${match}`;
                        row.onclick = () => insertSelectedHint(match, currentWord);
                        hintBox.appendChild(row);
                    });
                    hintBox.style.display = "block";
                    hintBox.style.left = "380px"; hintBox.style.bottom = "40px";
                } else hideHintBox();
            } else hideHintBox();
        };

        const insertSelectedHint = (completedText: string, typedWord: string) => {
            const cursor = textarea.selectionStart;
            const text = textarea.value;
            let start = cursor - typedWord.length;
            if (text[start - 1] === '"') start--;

            const isValueLiteral = completedText === "true" || completedText === "false" || !isNaN(Number(completedText));
            const insertedString = isValueLiteral ? completedText : `"${completedText}"`;

            textarea.value = text.substring(0, start) + insertedString + text.substring(cursor);
            textarea.focus();
            const newPos = start + insertedString.length;
            textarea.setSelectionRange(newPos, newPos);
            hideHintBox();
            updateEditorMetrics();
        };

        textarea.onkeydown = (e: KeyboardEvent) => {
            if (hintBox.style.display === "block") {
                const rows = hintBox.children;
                if (e.key === "ArrowDown") {
                    e.preventDefault(); (rows[activeHintIndex] as HTMLElement).style.background = "";
                    activeHintIndex = (activeHintIndex + 1) % currentMatches.length;
                    (rows[activeHintIndex] as HTMLElement).style.background = "#eff6ff"; rows[activeHintIndex].scrollIntoView({ block: "nearest" });
                } else if (e.key === "ArrowUp") {
                    e.preventDefault(); (rows[activeHintIndex] as HTMLElement).style.background = "";
                    activeHintIndex = (activeHintIndex - 1 + currentMatches.length) % currentMatches.length;
                    (rows[activeHintIndex] as HTMLElement).style.background = "#eff6ff"; rows[activeHintIndex].scrollIntoView({ block: "nearest" });
                } else if (e.key === "Enter" || e.key === "Tab") {
                    e.preventDefault(); const currentWord = currentMatches[activeHintIndex];
                    const cursor = textarea.selectionStart; let start = cursor - 1;
                    while (start >= 0 && /[a-zA-Z0-9_*"\u00A0-\uFFFF]/.test(textarea.value[start])) start--;
                    start++; const typed = textarea.value.substring(start, cursor).replace(/"/g, "");
                    insertSelectedHint(currentWord, typed);
                } else if (e.key === "Escape") hideHintBox();
            }
        };

        const footer = document.createElement("div");
        footer.className = "pm-popup-footer";

        const btnSave = document.createElement("button");
        btnSave.className = "pm-btn";
        btnSave.style.backgroundColor = "#2563eb";
        btnSave.style.color = "#ffffff";
        btnSave.style.borderColor = "#2563eb";
        btnSave.style.fontWeight = "600";
        btnSave.textContent = "Save & Apply 💾";
        btnSave.onclick = () => {
            const updatedJsonText = textarea.value;

            autofixLogPanel.style.display = "none";
            autofixLogPanel.innerHTML = "";
            const autofixWarnings: string[] = [];

            let rawText = updatedJsonText.trim();

            const originalQuotesText = rawText;
            rawText = rawText.replace(/""(?=[a-zA-Z0-9_*#])/g, '"');
            rawText = rawText.replace(/(?<=[a-zA-Z0-9_*#])""/g, '"');
            if (rawText !== originalQuotesText) {
                autofixWarnings.push(`🧱 Phát hiện dính 2 dấu nháy kép liên tục (<code style="background:#fee2e2; color:#dc2626; padding:2px 4px; border-radius:3px;">""</code>): Hệ thống đã tự động thu gọn thành 1 dấu nháy kép chuẩn.`);
            }

            // 🔍 HÀM QUÉT ĐỘNG: Tìm chính xác số dòng của thuộc tính và giá trị lỗi trong văn bản JSON gốc
            const findLineOfProperty = (key: string, valueStr?: string): number => {
                const lines = updatedJsonText.split("\n");
                if (valueStr) {
                    for (let i = 0; i < lines.length; i++) {
                        if ((lines[i].includes(`"${key}"`) || lines[i].includes(key)) && lines[i].includes(valueStr)) {
                            return i + 1;
                        }
                    }
                }
                for (let i = 0; i < lines.length; i++) {
                    if (lines[i].includes(`"${key}"`) || lines[i].includes(key)) {
                        return i + 1;
                    }
                }
                return 0;
            };

            // 🚀 ĐỆT KHUNG BẢO VỆ TUYỆT ĐỐI: Chuẩn hóa ép kiểu primitive true/false cho 5 cấu hình Boolean (Đã vá lỗi kẹt TRUE)
            rawText = rawText.replace(/(?:"?(bold|italic|underline|textWrap|switchValuesToRows|applyToLabels|perRowLevel|showSubtotal|showGrandTotal)"?)\s*:\s*([^,}\n\r]*)/g, (match, key, val) => {
                const cleanVal = val.trim();
                const lowerVal = cleanVal.toLowerCase().replace(/["']/g, "");

                // 1. Kiểm tra chuẩn từ khóa nguyên thủy — Phá bẫy sập toán tử NaN bằng cách chặn lowerVal !== "false"
                if (lowerVal === "true" || lowerVal === "false" || (!isNaN(Number(lowerVal)) && lowerVal !== "")) {
                    const parsedBool = lowerVal === "true" || (lowerVal !== "false" && Number(lowerVal) !== 0);
                    return `"${key}": ${parsedBool}`;
                }

                // 2. Nếu để trống hoặc chứa ký tự lạ, tự động tìm số dòng, in giá trị sai và đưa về mặc định an toàn
                if (lowerVal === "" || /[^a-zA-Z0-9_]/.test(lowerVal)) {
                    const defaultBool = (key === "textWrap") ? "true" : "false";
                    const lineNum = findLineOfProperty(key, cleanVal);
                    autofixWarnings.push(`❌ Lỗi Ký tự tại <b>Dòng ${lineNum || "?"}</b> (Trường <b>"${key}"</b>) | Giá trị lỗi: <code style="background:#fee2e2; color:#dc2626; padding:2px 4px; border-radius:3px;">${cleanVal || "[Trống]"}</code> &rarr; Ép về mặc định: <b>${defaultBool}</b>`);
                    return `"${key}": ${defaultBool}`;
                }

                // 3. Chuỗi tự do gõ lỗi chính tả, bọc nháy tạm để đi tiếp vào lớp xử lý sâu Levenshtein
                return `"${key}": "${lowerVal}"`;
            });

            // --- Tiếp tục chạy các bộ lọc Regex cũ phía dưới như bình thường ---
            rawText = rawText.replace(/:\s*(#[0-9a-fA-F]{3,8})\s*([,}\n\r]|$)/g, (match, p1, p2) => {
                autofixWarnings.push(`🎨 Giá trị màu thiếu dấu nháy kép: Đã tự động sửa <b>${p1}</b> &rarr; <b>"${p1}"</b>`);
                return ': "' + p1 + '"' + p2;
            });
            rawText = rawText.replace(/(^|[{,]\s*)([a-zA-Z0-9_*]+)\s*:/g, (match, p1, p2) => {
                if (/^\d+$/.test(p2) || p2.startsWith('"')) return match;
                autofixWarnings.push(`🧱 Sửa lỗi phím thiếu nháy kép: <b>${p2}</b> &rarr; <b>"${p2}"</b>`);
                return p1 + '"' + p2 + '":';
            });

            // Tự động chèn dấu mở ngoặc nhọn { bị khuyết sau tên Measure hoặc dấu "*"
            // =========================================================================
            // 🌟 CẢI TIẾN THẦN TỐC: TỰ ĐỘNG KHÔI PHỤC NGOẶC { CHO MỌI TIÊU CHÍ BỊ KHUYẾT
            // =========================================================================
            // Thuật toán phát hiện cấu trúc lỗi "key1": "key2": để tự động tiêm dấu { vào giữa
            const doubleKeyColonRegex = /("([^"\\]|\\.)*")\s*:\s*(?!\{)([\s\r\n]*"([^"\\]|\\.)*"\s*:)/g;

            // Chạy vòng lặp quét đè để đảm bảo vá sạch kể cả khi khuyết ngoặc nhiều tầng liên tiếp
            while (doubleKeyColonRegex.test(rawText)) {
                rawText = rawText.replace(doubleKeyColonRegex, (match, p1, p2, p3) => {
                    autofixWarnings.push(`🧱 Phát hiện khuyết cấu trúc: Tự động chèn dấu mở ngoặc nhọn <b>{</b> phân cấp tiêu chí.`);
                    return p1 + ": {" + p3;
                });
            }

            // 🚀 BỔ SUNG MỚI: Tự động phát hiện và chèn dấu mở ngoặc vuông [ bị khuyết cho mảng "rules" khi đi liền với {
            rawText = rawText.replace(/"rules"\s*:\s*(?!\[)([\s\r\n]*\{)/g, (match, p1) => {
                autofixWarnings.push(`🧱 Phát hiện khuyết mảng: Tự động bổ sung dấu mở ngoặc vuông <b>[</b> cấu trúc định lý "rules".`);
                return '"rules": [' + p1;
            });

            // Tự động sửa phím thiếu dấu nháy kép (Ví dụ: value: 1000) nếu có
            rawText = rawText.replace(/(^|[{,]\s*)([a-zA-Z0-9_*]+)\s*:/g, (match, p1, p2) => {
                if (/^\d+$/.test(p2) || p2.startsWith('"')) return match;
                autofixWarnings.push(`🧱 Sửa lỗi phím thiếu nháy kép: <b>${p2}</b> &rarr; <b>"${p2}"</b>`);
                return p1 + '"' + p2 + '":';
            });

            rawText = rawText.replace(/:\s*([tT]\s*[rR]\s*[uU]\s*[eE])\s*(?=[,}\n\r]|$)/g, ": true");
            rawText = rawText.replace(/:\s*([fF]\s*[aA]\s*[lL]\s*[sS]\s*[eE])\s*(?=[,}\n\r]|$)/g, ": false");
            rawText = rawText.replace(/:\s*([0-9]\s*[0-9. ]*)\s*(?=[,}\n\r]|$)/g, (match, p1) => ": " + p1.replace(/\s+/g, ""));

            let sanitizedText = "";
            let containerStack: string[] = [];
            let isInsideString = false;
            let charIndex = 0;

            while (charIndex < rawText.length) {
                let char = rawText[charIndex];
                if (char === '"' && rawText[charIndex - 1] !== '\\') {
                    isInsideString = !isInsideString;
                    sanitizedText += char;
                    charIndex++;
                    continue;
                }
                if (isInsideString) {
                    sanitizedText += char;
                    charIndex++;
                    continue;
                }

                if (char === '{') {
                    containerStack.push('{');
                    sanitizedText += char;
                } else if (char === '[') {
                    containerStack.push('[');
                    sanitizedText += char;
                } else if (char === '}') {
                    if (containerStack.length > 0) {
                        let topElement = containerStack[containerStack.length - 1];
                        if (topElement === '{') {
                            containerStack.pop();
                            sanitizedText += char;
                        } else if (topElement === '[') {
                            sanitizedText += ']';
                            containerStack.pop();
                            charIndex--;
                            autofixWarnings.push(`🧱 Khuyết khối mảng: Tự động bổ sung dấu đóng ngoặc vuông <b>]</b>`);
                        }
                    } else {
                        autofixWarnings.push(`Sweep: Lọc bỏ dấu đóng nhọn <b>}</b> thừa sai vị trí`);
                    }
                } else if (char === ']') {
                    if (containerStack.length > 0) {
                        let topElement = containerStack[containerStack.length - 1];
                        if (topElement === '[') {
                            containerStack.pop();
                            sanitizedText += char;
                        } else if (topElement === '{') {
                            sanitizedText += '}';
                            containerStack.pop();
                            charIndex--;
                            autofixWarnings.push(`🧱 Khuyết khối đối tượng: Tự động bổ sung dấu đóng ngoặc nhọn <b>}</b>`);
                        }
                    } else {
                        autofixWarnings.push(`Sweep: Lọc bỏ dấu đóng vuông <b>]</b> thừa`);
                    }
                } else {
                    sanitizedText += char;
                }
                charIndex++;
            }

            while (containerStack.length > 0) {
                let remaining = containerStack.pop();
                if (remaining === '{') { sanitizedText += "\n}"; autofixWarnings.push(`🧱 Cân bằng cấu trúc: Bổ sung dấu đóng <b>}</b> khuyết ở cuối file`); }
                else if (remaining === '[') { sanitizedText += "\n]"; autofixWarnings.push(`🧱 Cân bằng cấu trúc: Bổ sung dấu đóng <b>]</b> khuyết ở cuối file`); }
            }

            sanitizedText = sanitizedText.replace(/([}\]"'\d]|true|false|null)\s*[\r\n]+\s*"/g, "$1,\n\"");
            sanitizedText = sanitizedText.replace(/,\s*([}\]])/g, "$1");

            const getClosestMatch = (input: string, validList: string[], maxDistance?: number): string | null => {
                const cleanInput = input.replace(/\s+/g, "").toLowerCase();
                let bestMatch: string | null = null;
                let minDistance = Infinity;
                for (const valid of validList) {
                    const cleanValid = valid.replace(/\s+/g, "").toLowerCase();
                    if (cleanInput === cleanValid) return valid;
                    const a = cleanInput, b = cleanValid;
                    const matrix = Array.from({ length: a.length + 1 }, (_, i) => [i]);
                    for (let j = 0; j <= b.length; j++) matrix[0][j] = j;
                    for (let i = 1; i <= a.length; i++) {
                        for (let j = 1; j <= b.length; j++) {
                            matrix[i][j] = b[j - 1] === a[i - 1] ? matrix[i - 1][j - 1] : Math.min(matrix[i - 1][j - 1] + 1, matrix[i][j - 1] + 1, matrix[i - 1][j] + 1);
                        }
                    }
                    const dist = matrix[a.length][b.length];
                    if (dist < minDistance) { minDistance = dist; bestMatch = valid; }
                }
                if (maxDistance !== undefined) return minDistance <= maxDistance ? bestMatch : null;
                return bestMatch;
            };

            const fixConfigObject = (obj: any, isRoot: boolean = true, parentKey: string = ""): any => {
                if (typeof obj !== "object" || obj === null) return obj;
                if (Array.isArray(obj)) return obj.map(item => fixConfigObject(item, false, parentKey));

                const fixedObj: any = {};
                for (const key in obj) {
                    let targetKey = key;
                    if (isRoot) {
                        const isSystemKey = key === "*" || key === "__HINT_HUONG_DAN__" || key === "subtotals" || key === "grandTotals" || key === "headers" || key === "measures" || key === "virtualMeasures";
                        if (!isSystemKey && key !== "*") {
                            const matchKey = getClosestMatch(key, [...keyDictionary, "measures", "subtotals", "grandTotals", "headers", "virtualMeasures"], 3);
                            if (matchKey && matchKey !== key) {
                                targetKey = matchKey;
                                autofixWarnings.push(`⚙️ Sửa thuộc tính hệ thống ngoài root: <b>"${key}"</b> &rarr; <b>"${targetKey}"</b>`);
                            }
                        }
                    } else {
                        if (parentKey === "measures") {
                            if (key !== "*") {
                                const matchMeasure = getClosestMatch(key, activeMeasures, 3);
                                if (matchMeasure) {
                                    targetKey = matchMeasure;
                                    autofixWarnings.push(`⚙️ Đạt chuẩn tên Measure trong khối measures: <b>"${key}"</b> &rarr; <b>"${targetKey}"</b>`);
                                }
                            }
                        } else {
                            if (key !== "*") {
                                const matchKey = getClosestMatch(key, keyDictionary, 3);
                                if (matchKey && matchKey !== key) {
                                    targetKey = matchKey;
                                    autofixWarnings.push(`⚙️ Sửa thuộc tính gõ sai chính tả: <b>"${key}"</b> &rarr; <b>"${targetKey}"</b>`);
                                }
                            }
                        }
                    }

                    let val = obj[key];
                    const cleanVal = val !== null && val !== undefined ? String(val).trim() : "";

                    if (targetKey === "conditionalFormatting" && val && typeof val === "object") {
                        if (!val.type) {
                            if (val.rules || val.operator || val.value !== undefined) {
                                val.type = "rules";
                                autofixWarnings.push(`🎯 Bù thuộc tính thiếu dựa theo mẫu Rules: Gán thêm <b>"type": "rules"</b>`);
                            } else {
                                val.type = "gradient";
                                autofixWarnings.push(`🎯 Bù thuộc tính thiếu dựa theo mẫu Gradient: Gán thêm <b>"type": "gradient"</b>`);
                            }
                        }

                        if (val.type === "gradient") {
                            if (!val.minColor) { val.minColor = "#ffffff"; autofixWarnings.push(`✨ Đối khớp mẫu Gradient: Tự động thêm <b>"minColor": "#ffffff"</b>`); }
                            if (!val.maxColor) { val.maxColor = "#2563eb"; autofixWarnings.push(`✨ Đối khớp mẫu Gradient: Tự động thêm <b>"maxColor": "#2563eb"</b>`); }
                            if (val.rules) { delete val.rules; autofixWarnings.push(`🧹 Dọn dẹp mẫu: Loại bỏ mảng <b>"rules"</b> thừa khỏi cấu hình Gradient`); }
                        } else if (val.type === "rules") {
                            if (!val.rules || !Array.isArray(val.rules)) {
                                val.rules = [];
                                autofixWarnings.push(`✨ Đối khớp mẫu Rules: Khởi tạo lại mảng <b>rules: []</b> bị thiếu`);
                            } else {
                                val.rules = val.rules.map((rule: any, rIdx: number) => {
                                    if (typeof rule !== "object" || rule === null) rule = {};
                                    if (!rule.operator) { rule.operator = "=="; autofixWarnings.push(`⚠️ Luật số #${rIdx + 1} thiếu toán tử: Bổ sung <b>"operator": "=="</b>`); }
                                    if (rule.value === undefined || rule.value === null) { rule.value = 0; autofixWarnings.push(`⚠️ Luật số #${rIdx + 1} thiếu giá trị mốc: Bổ sung <b>"value": 0</b>`); }
                                    if (!rule.backgroundColor && !rule.textColor) { rule.backgroundColor = "#fff1f2"; autofixWarnings.push(`⚠️ Luật số #${rIdx + 1} thiếu chỉ định màu: Đặt nền mặc định`); }
                                    return rule;
                                });
                            }
                            if (val.minColor) delete val.minColor;
                            if (val.maxColor) delete val.maxColor;
                        }
                    }

                    if (["bold", "italic", "underline", "textWrap", "switchValuesToRows", "applyToLabels", "perRowLevel", "showSubtotal", "showGrandTotal"].includes(targetKey)) {
                        let finalBool = false;
                        if (typeof val === "boolean") {
                            finalBool = val;
                        } else if (typeof val === "number") {
                            finalBool = val !== 0;
                        } else {
                            const lowerVal = cleanVal.toLowerCase().replace(/["']/g, "").trim();
                            if (["true", "1", "yes", "on", "y"].includes(lowerVal)) {
                                finalBool = true;
                            } else if (["false", "0", "no", "off", "n"].includes(lowerVal)) {
                                finalBool = false;
                            } else {
                                const truthyWords = ["true", "yes", "on"];
                                const falsyWords = ["false", "no", "off"];
                                const closestWord = getClosestMatch(lowerVal, [...truthyWords, ...falsyWords]);
                                // Tự động bảo vệ ép về giá trị true làm mặc định cho showSubtotal và showGrandTotal nếu người dùng gõ sai kí tự
                                finalBool = truthyWords.includes(closestWord || (["showSubtotal", "showGrandTotal"].includes(targetKey) ? "true" : "false"));
                            }
                        }
                        if (val !== finalBool) {
                            val = finalBool;
                            autofixWarnings.push(`⚖️ Chuẩn hóa kiểu dữ liệu trường <b>${targetKey}</b> sang Boolean: <b>${finalBool}</b>`);
                        }
                    }
                    else if (["textColor", "backgroundColor", "alternateTextColor", "alternateBackgroundColor", "minColor", "maxColor"].includes(targetKey)) {
                        let rawColor = cleanVal.replace(/\s+/g, "");
                        const hasHash = rawColor.startsWith("#");
                        let cleanHex = (hasHash ? rawColor.substring(1) : rawColor).replace(/[^0-9a-fA-F]/g, "");
                        if (cleanHex.length === 0) cleanHex = "ffffff";
                        if (cleanHex.length < 3) cleanHex = cleanHex.padEnd(3, '0');
                        else if (cleanHex.length > 3 && cleanHex.length < 6) cleanHex = cleanHex.padEnd(6, '0');
                        const fixedColor = "#" + cleanHex.substring(0, 6);
                        if (val !== fixedColor) {
                            val = fixedColor;
                            autofixWarnings.push(`🎨 Đồng bộ mã màu trường <b>${targetKey}</b> &rarr; <b>"${fixedColor}"</b>`);
                        }
                    }
                    // 🚀 BẬC THẦY SỬA LỖI CONTEXT POSITION ĐÃ ĐƯỢC THÊM VÀO ĐÂY:
                    else if (targetKey === "position") {
                        if (parentKey === "rowSubtotals" || parentKey === "rowGrandTotal") {
                            const match = getClosestMatch(cleanVal, ["Top", "Bottom"]);
                            if (match && match !== val) {
                                val = match;
                                autofixWarnings.push(`⚙️ Sửa vị trí hàng tổng (<b>${parentKey}</b>): Đổi thành <b>"${match}"</b>`);
                            }
                        } else if (parentKey === "columnSubtotals" || parentKey === "columnGrandTotal") {
                            const match = getClosestMatch(cleanVal, ["Left", "Right"]);
                            if (match && match !== val) {
                                val = match;
                                autofixWarnings.push(`⚙️ Sửa vị trí cột tổng (<b>${parentKey}</b>): Đổi thành <b>"${match}"</b>`);
                            }
                        } else {
                            const match = getClosestMatch(cleanVal, ["Top", "Bottom", "Left", "Right"]);
                            if (match && match !== val) {
                                val = match;
                                autofixWarnings.push(`⚙️ Sửa vị trí tổng: Đổi thành <b>"${match}"</b>`);
                            }
                        }
                    }
                    else if (typeof val === "string" && valueContextMap[targetKey]) {
                        const allowedValues = valueContextMap[targetKey];
                        const matchVal = getClosestMatch(cleanVal, allowedValues);
                        if (matchVal && matchVal !== val) { val = matchVal; autofixWarnings.push(`🎯 Ép giá trị chuẩn mẫu ở <b>${targetKey}</b>: Đổi thành <b>"${matchVal}"</b>`); }
                    }
                    else if (["fontSize", "decimalPlaces"].includes(targetKey)) {
                        let parsedNum = Number(cleanVal);
                        if (isNaN(parsedNum)) { val = targetKey === "fontSize" ? 10 : 2; }
                        else { val = Math.max(targetKey === "fontSize" ? 6 : 0, Math.min(targetKey === "fontSize" ? 72 : 4, parsedNum)); }
                    }
                    else {
                        // Truyền targetKey xuống làm parentKey cho tầng đệ quy tiếp theo
                        if (typeof val === "object" && val !== null) val = fixConfigObject(val, false, targetKey);
                    }
                    fixedObj[targetKey] = val;
                }
                return fixedObj;
            };

            try {
                // 🚀 ĐÃ XOÁ BỎ: Dòng check JSON.parse(updatedJsonText) cứng nhắc ở đây để không chặn đường bộ vá lỗi Regex!

                // 1. Tạo danh sách mảng độc lập để lưu trữ bảo toàn thứ tự phân tách các mẫu khối
                let blocksList: { key: string, obj: any }[] = [];
                let trimmedSanitized = sanitizedText.trim();

                if (trimmedSanitized.startsWith("{") && trimmedSanitized.endsWith("}")) {
                    let innerText = trimmedSanitized.substring(1, trimmedSanitized.length - 1).trim();
                    let idx = 0;

                    while (idx < innerText.length) {
                        let openQuote = innerText.indexOf('"', idx);
                        if (openQuote === -1) break;
                        let closeQuote = innerText.indexOf('"', openQuote + 1);
                        while (closeQuote !== -1 && innerText[closeQuote - 1] === '\\') {
                            closeQuote = innerText.indexOf('"', closeQuote + 1);
                        }
                        if (closeQuote === -1) break;

                        let keyName = innerText.substring(openQuote + 1, closeQuote);
                        let colonIdx = innerText.indexOf(':', closeQuote + 1);
                        if (colonIdx === -1) break;

                        let openBrace = innerText.indexOf('{', colonIdx + 1);
                        if (openBrace === -1) break;

                        let braceCount = 1;
                        let scanIdx = openBrace + 1;
                        let inString = false;

                        while (scanIdx < innerText.length && braceCount > 0) {
                            let c = innerText[scanIdx];
                            if (c === '"' && innerText[scanIdx - 1] !== '\\') inString = !inString;
                            if (!inString) {
                                if (c === '{') braceCount++;
                                if (c === '}') braceCount--;
                            }
                            scanIdx++;
                        }

                        let objectText = innerText.substring(openBrace, scanIdx);
                        try {
                            let parsedSubObj = JSON.parse(objectText);
                            // Sửa lỗi chính tả riêng biệt cho từng khối mẫu mà KHÔNG tự ý gộp chung chúng lại
                            let fixedSubObj = fixConfigObject(parsedSubObj, false, keyName);
                            blocksList.push({ key: keyName, obj: fixedSubObj });
                        } catch (e) {
                            // Nếu lỗi ở đây, tức là ngay cả sau khi Regex vá rồi mà khối con vẫn gãy (ví dụ: lỗi cú pháp nội bộ sâu)
                            throw new Error(`Khối nội dung "${keyName}" chứa lỗi cú pháp nghiêm trọng không thể tự sửa.`);
                        }
                        idx = scanIdx;
                    }
                }

                // Kiểm tra nếu không bóc tách được khối mẫu nào nhưng văn bản đầu vào không hề rỗng
                if (blocksList.length === 0 && trimmedSanitized !== "{}" && trimmedSanitized !== "") {
                    throw new Error("Không thể phân tích cấu trúc các khối mẫu. Vui lòng kiểm tra lại dấu đóng mở ngoặc tổng.");
                }

                // 2. Tái dựng chuỗi văn bản JSON theo cấu trúc phẳng Allman Style (Thẳng hàng trục dọc tuyệt đối)
                const unifiedObj: any = {};
                blocksList.forEach(b => {
                    unifiedObj[b.key] = b.obj;
                });
                const beautifiedJson = allmanFormat(unifiedObj, 0);
                textarea.value = beautifiedJson;

                // 🚀 GIẢI PHÁP AN TOÀN: Khai báo mảng độc lập trước để vượt qua vòng strictNullChecks của TypeScript
                const mergeInstances: powerbi.VisualObjectInstance[] = [{
                    objectName: "advancedFormatting",
                    properties: { jsonConfig: beautifiedJson },
                    selector: null as any
                }];

                // Trích xuất từ khối con "*" nằm ẩn bên trong khối hệ thống "measures" mới
                const measuresBlock = blocksList.find(b => b.key === "measures");
                const globalStyle = (measuresBlock && measuresBlock.obj ? measuresBlock.obj["*"] : {}) || {};
                const valuesProperties: any = {};

                if (globalStyle.fontFamily !== undefined) valuesProperties.fontFamily = globalStyle.fontFamily;
                if (globalStyle.fontSize !== undefined) valuesProperties.fontSize = globalStyle.fontSize;
                if (globalStyle.bold !== undefined) valuesProperties.bold = globalStyle.bold;
                if (globalStyle.italic !== undefined) valuesProperties.italic = globalStyle.italic;
                if (globalStyle.underline !== undefined) valuesProperties.underline = globalStyle.underline;
                if (globalStyle.textWrap !== undefined) valuesProperties.textWrap = globalStyle.textWrap;
                if (globalStyle.switchValuesToRows !== undefined) valuesProperties.switchValuesToRows = globalStyle.switchValuesToRows; // 🚀 THÊM MỚI

                if (globalStyle.textColor !== undefined) {
                    valuesProperties.fontColor = { solid: { color: globalStyle.textColor } };
                }
                if (globalStyle.backgroundColor !== undefined) {
                    valuesProperties.backgroundColor = { solid: { color: globalStyle.backgroundColor } };
                }
                // 🚀 THÊM MỚI: Đồng bộ ngược 2 màu cấu hình Alternate lên Pane vật lý
                if (globalStyle.alternateTextColor !== undefined) {
                    valuesProperties.alternateFontColor = { solid: { color: globalStyle.alternateTextColor } };
                }
                if (globalStyle.alternateBackgroundColor !== undefined) {
                    valuesProperties.alternateBackgroundColor = { solid: { color: globalStyle.alternateBackgroundColor } };
                }

                // Nếu phát hiện có thuộc tính cơ bản thay đổi, đẩy thêm object cấu hình "values" vào mảng
                if (Object.keys(valuesProperties).length > 0) {
                    mergeInstances.push({
                        objectName: "values",
                        properties: valuesProperties,
                        selector: null as any
                    });
                }

                // Kích hoạt cờ hiệu và đóng gói đẩy song song dữ liệu lên Power BI Host
                // Kích hoạt cờ hiệu và đóng gói đẩy song song dữ liệu lên Power BI Host
                this.isSyncingFromJson = true;

                // Thêm thuộc tính styleTemplate để tự động đưa Dropdown về "Custom" khi lưu từ JSON Workspace Popup
                if (mergeInstances[0] && mergeInstances[0].objectName === "advancedFormatting") {
                    mergeInstances[0].properties = {
                        ...mergeInstances[0].properties,
                        styleTemplate: "Custom"
                    };
                }

                const changes: powerbi.VisualObjectInstancesToPersist = {
                    merge: mergeInstances // Gán mảng hoàn chỉnh, không lo lỗi undefined
                };

                this.host.persistProperties(changes);

                if (autofixWarnings.length > 0) {
                    autofixLogPanel.style.display = "block";
                    autofixLogPanel.style.background = "#fffbeb";
                    autofixLogPanel.style.border = "1px solid #fef3c7";
                    autofixLogPanel.style.color = "#b45309";
                    autofixLogPanel.innerHTML = `<b style="color:#9a3412; font-size:9pt; display:block; margin-bottom:4px;">⚡ Hệ thống tự động sửa đổi cấu trúc và ép kiểu theo mẫu thành công:</b>` +
                        autofixWarnings.map(w => `<div style="margin-left:4px; margin-bottom:2px;">• ${w}</div>`).join("");

                    btnSave.textContent = "Applied with Structural Fixes! ⚡";
                    btnSave.style.backgroundColor = "#d97706";
                    btnSave.style.borderColor = "#d97706";
                } else {
                    btnSave.textContent = "Applied & Beautified! ✓";
                    btnSave.style.backgroundColor = "#16a34a";
                    btnSave.style.borderColor = "#16a34a";
                }

                setTimeout(() => {
                    btnSave.textContent = "Save & Apply 💾";
                    btnSave.style.backgroundColor = "#2563eb";
                    btnSave.style.borderColor = "#2563eb";
                }, 2000);

                updateEditorMetrics(); // Đồng bộ lại Card blocks sau khi Format lại JSON

            } catch (err) {
                console.error("Lỗi cú pháp cấu trúc JSON nghiêm trọng: ", err);
                btnSave.textContent = "❌ Invalid JSON Structure!";
                btnSave.style.backgroundColor = "#dc2626";
                btnSave.style.borderColor = "#dc2626";

                let detailedLineError = "";
                let specificHint = "Kiểm tra các dấu đóng/mở block hoặc dấu phẩy phân cách.";
                let errorLineNum = 0;

                if (err instanceof Error) {
                    const msg = err.message;
                    const posMatch = msg.match(/position\s+(\d+)/i);
                    if (posMatch) {
                        const pos = parseInt(posMatch[1]);
                        const textBeforeBug = updatedJsonText.substring(0, pos);
                        const linesArray = textBeforeBug.split("\n");
                        errorLineNum = linesArray.length;
                        const errCol = linesArray[linesArray.length - 1].length + 1;

                        const localSegment = updatedJsonText.substring(Math.max(0, pos - 15), Math.min(updatedJsonText.length, pos + 15));
                        if (localSegment.includes("#") && !localSegment.includes('"#')) {
                            specificHint = "Phát hiện mã màu Hex đang bị <b>thiếu dấu nháy kép ở giữa</b> (Ví dụ: #ffffff thay vì \"#ffffff\").";
                        } else if (msg.toLowerCase().includes("expected comma") || msg.toLowerCase().includes("expected string")) {
                            specificHint = "Có thể một chuỗi cấu hình hoặc toán tử logic ở giữa đang bị <b>thiếu dấu nháy kép</b> hoặc thiếu dấu mở ngoặc nhọn <b>{</b>.";
                        }

                        detailedLineError = `<br><span style="background:#dc2626; color:#fff; padding:2px 6px; border-radius:4px; font-weight:700; font-family:monospace; display:inline-block; margin:6px 0;">Phát hiện lỗi tại: DÒNG ${errorLineNum}, CỘT ${errCol}</span>`;
                    } else {
                        detailedLineError = `<br><i style="color:#64748b;">Chi tiết từ khóa: ${msg}</i>`;
                    }
                }

                autofixLogPanel.style.display = "block";
                autofixLogPanel.style.background = "#fef2f2";
                autofixLogPanel.style.border = "1px solid #fca5a5";
                autofixLogPanel.style.color = "#991b1b";
                autofixLogPanel.innerHTML = `<b>Lỗi cấu trúc khối JSON:</b> Gãy liên kết ngữ cảnh do lỗi viết sai quy cách hoặc khuyết ngoặc nghiêm trọng.${detailedLineError}<br><span style="display:block; margin-top:5px; font-size:9pt; color:#334155;">💡 <b>Gợi ý nguyên nhân:</b> ${specificHint}</span>`;

                // Gọi update để hiển thị dòng màu đỏ báo lỗi trên Editor nền Card block
                updateEditorMetrics(errorLineNum);

                setTimeout(() => {
                    btnSave.textContent = "Save & Apply 💾";
                    btnSave.style.backgroundColor = "#2563eb";
                    btnSave.style.borderColor = "#2563eb";
                }, 4000);
            }
        };
        footer.appendChild(btnSave);

        const btnClose = document.createElement("button");
        btnClose.className = "pm-btn";
        btnClose.textContent = "Close Workspace";
        btnClose.onclick = () => this.closeAllPopups();
        footer.appendChild(btnClose);
        popup.appendChild(footer);

        // =========================================================================
        // 🚀 THÊM MỚI: BỘ KÉO GIÃN POPUP Ở GÓC ĐÁY TRÁI (BOTTOM-LEFT RESIZER)
        // =========================================================================
        const resizerBL = document.createElement("div");
        resizerBL.className = "pm-resizer-bl";
        resizerBL.style.cssText = "position: absolute; width: 14px; height: 14px; left: 2px; bottom: 2px; cursor: sw-resize; z-index: 9999; background: linear-gradient(135deg, transparent 50%, #cbd5e1 50%); transform: scaleX(-1); border-radius: 0 0 0 3px;";
        popup.appendChild(resizerBL);

        resizerBL.onmousedown = (e: MouseEvent) => {
            e.preventDefault();
            e.stopPropagation();

            const startWidth = popup.offsetWidth;
            const startHeight = popup.offsetHeight;
            const startX = e.clientX;
            const startY = e.clientY;
            const startLeft = popup.offsetLeft;

            const doDragBL = (ev: MouseEvent) => {
                ev.preventDefault();
                const deltaX = ev.clientX - startX;
                const deltaY = ev.clientY - startY;

                // Tính toán tỷ lệ nghịch cho trục X (kéo sang trái thì tăng chiều rộng)
                const newWidth = startWidth - deltaX;
                const newHeight = startHeight + deltaY;

                if (newWidth > 450) {
                    popup.style.width = newWidth + "px";
                    popup.style.left = (startLeft + deltaX) + "px";
                    popup.style.right = "auto";
                }
                if (newHeight > 350) {
                    popup.style.height = newHeight + "px";
                }
            };

            const stopDragBL = () => {
                document.removeEventListener("mousemove", doDragBL);
                document.removeEventListener("mouseup", stopDragBL);
            };

            document.addEventListener("mousemove", doDragBL);
            document.addEventListener("mouseup", stopDragBL);
        };

        this.makeDraggable(popup, header);
    }

    private createSortGroupSection(parent: HTMLElement, title: string, type: "row-dim" | "col-dim" | "measure-total" | "measure-detail", labels: string[]): void {
        const sec = document.createElement("div");
        sec.className = "pm-reorder-section";
        sec.style.flex = "1";
        sec.style.minWidth = "190px";

        const t = document.createElement("div");
        t.className = "pm-section-title"; t.textContent = title;
        sec.appendChild(t);

        const list = document.createElement("div");
        list.className = "pm-reorder-list";

        labels.forEach((label, idx) => {
            const item = document.createElement("div");
            item.className = "pm-reorder-item";
            item.style.cursor = "pointer";
            item.style.display = "flex";
            item.style.justifyContent = "between";
            item.style.alignItems = "center";

            const qIdx = this.sortQueue.findIndex(k => k.type === type && k.index === idx);

            const nameSpan = document.createElement("span");
            nameSpan.textContent = label;
            nameSpan.style.flex = "1";
            item.appendChild(nameSpan);

            if (qIdx > -1) {
                const rule = this.sortQueue[qIdx];
                const badge = document.createElement("span");
                badge.className = "pm-btn";
                badge.style.fontSize = "8pt";
                badge.style.padding = "1px 5px";
                badge.style.marginLeft = "4px";
                badge.style.background = "#2563eb";
                badge.style.color = "#ffffff";
                badge.style.border = "none";
                badge.textContent = `${rule.direction === "asc" ? "▲" : "▼"} #${qIdx + 1}`;
                item.appendChild(badge);
                item.style.background = "#eff6ff";
                item.style.borderColor = "#bfdbfe";
            }

            item.onclick = () => this.handleSort(type, idx);
            list.appendChild(item);
        });

        sec.appendChild(list);
        parent.appendChild(sec);
    }


    private createReorderSection(parent: HTMLElement, title: string, order: number[], labels: string[], onUpdate: (newOrder: number[]) => void): void {
        const sec = document.createElement("div");
        sec.className = "pm-reorder-section";
        const t = document.createElement("div");
        t.className = "pm-section-title"; t.textContent = title;
        sec.appendChild(t);

        const list = document.createElement("div");
        list.className = "pm-reorder-list";

        order.forEach((originalIdx, currentPos) => {
            const item = document.createElement("div");
            item.className = "pm-reorder-item";
            item.draggable = true;
            item.textContent = labels[originalIdx] || `Field ${originalIdx}`;
            item.dataset.index = currentPos.toString();

            item.addEventListener("dragstart", (e) => {
                e.dataTransfer?.setData("text/plain", currentPos.toString());
                item.classList.add("dragging");
            });
            item.addEventListener("dragend", () => item.classList.remove("dragging"));
            item.addEventListener("dragover", (e) => {
                e.preventDefault();
                const draggingItem = list.querySelector(".dragging") as HTMLElement;
                if (!draggingItem || draggingItem === item) return;
                const bounding = item.getBoundingClientRect();
                const offset = e.clientY - bounding.top - bounding.height / 2;
                if (offset > 0) item.after(draggingItem); else item.before(draggingItem);
            });
            // Giữ nguyên sự kiện drop trên item để tương thích trình duyệt
            item.addEventListener("drop", (e) => {
                e.preventDefault();
            });
            list.appendChild(item);
        });

        // ⇄ THÊM MỚI: Ghim sự kiện drop lên toàn bộ khung hộp chứa container để bảo toàn hành vi nhả chuột nhạy bén
        list.addEventListener("dragover", (e) => {
            e.preventDefault();
        });
        list.addEventListener("drop", (e) => {
            e.preventDefault();
            const newOrder: number[] = [];
            list.querySelectorAll(".pm-reorder-item").forEach((el: any) => {
                const pos = parseInt(el.dataset.index ?? "0");
                newOrder.push(order[pos]);
            });
            onUpdate(newOrder);
        });

        sec.appendChild(list);
        parent.appendChild(sec);
    }

    private makeDraggable(el: HTMLElement, handle: HTMLElement) {
        let pos1 = 0, pos2 = 0, pos3 = 0, pos4 = 0;
        handle.onmousedown = (e: MouseEvent) => {
            e.preventDefault();
            pos3 = e.clientX;
            pos4 = e.clientY;
            document.onmouseup = () => {
                document.onmouseup = null;
                document.onmousemove = null;
            };
            document.onmousemove = (ev: MouseEvent) => {
                ev.preventDefault();
                pos1 = pos3 - ev.clientX;
                pos2 = pos4 - ev.clientY;
                pos3 = ev.clientX;
                pos4 = ev.clientY;
                el.style.top = (el.offsetTop - pos2) + "px";
                el.style.left = (el.offsetLeft - pos1) + "px";
                el.style.right = "auto";
            };
        };
    }

    // NEW CODE - Biến nút Check Fix Issue thành DOM Inspector đo đạc pixel thực tế kèm quyền sao chép 1-click
    private renderCheckFixPopupContent(): void {
        const popup = this.checkFixPopup;
        while (popup.firstChild) popup.removeChild(popup.firstChild);

        const header = document.createElement("div");
        header.className = "pm-popup-header";
        header.textContent = "🔧 live DOM Telemetry & Geometry Profiler";
        popup.appendChild(header);

        const body = document.createElement("div");
        body.className = "pm-popup-body";
        body.style.cssText = "display: flex; flex-direction: column; padding: 16px; gap: 12px; overflow-y: auto; font-size: 9.5pt; color: #334155; max-height: 420px; text-align: left;";
        popup.appendChild(body);

        // --- BẮT ĐẦU ĐO ĐẠC TRẠNG THÁI VẬT LÝ THỰC TẾ CỦA BẢNG TẠI THỜI ĐIỂM BẤM NÚT ---
        const viewportEl = this.renderer.target.querySelector(".pm-viewport") as HTMLElement;
        const containerScrollLeft = viewportEl ? viewportEl.scrollLeft : 0;

        let currentLiveRowHeadersWidth = 0;
        const corners = this.renderer.theadEl.querySelectorAll("tr:first-child .pm-row-corner");
        corners.forEach((c: any) => currentLiveRowHeadersWidth += c.offsetWidth);

        let profilingDumpText = `=== MATRIX SCROLL & GEOMETRY DIAGNOSTIC ===\n`;
        profilingDumpText += `Container ScrollLeft: ${containerScrollLeft}px\n`;
        profilingDumpText += `Computed RowHeadersWidth: ${currentLiveRowHeadersWidth}px\n\n`;

        let htmlTelemetryList = "";
        const ths = this.renderer.theadEl.querySelectorAll(".pm-col-dim-value");

        ths.forEach((th: any, idx) => {
            const rect = th.getBoundingClientRect();
            const parentRow = th.parentElement;
            const rowsInThead = this.renderer.theadEl.querySelectorAll("tr");
            const rowIndex = parentRow ? Array.from(rowsInThead).indexOf(parentRow) : -1;
            const labelText = th.textContent.trim();

            const wrapNode = th.querySelector("div");
            const textNode = th.querySelector(".pm-sticky-col-text");
            const textRect = textNode ? textNode.getBoundingClientRect() : null;

            const thStyle = window.getComputedStyle(th);
            const textStyle = textNode ? window.getComputedStyle(textNode) : null;

            const lineLog = `[Row_Idx: ${rowIndex}] Cell_${idx} ("${labelText.substring(0, 20)}"):
  -> th position: "${thStyle.position}", left: "${thStyle.left}", computed_width: ${rect.width.toFixed(1)}px
  -> th rect: left=${rect.left.toFixed(1)}, right=${rect.right.toFixed(1)}
  -> wrap display: "${wrapNode ? window.getComputedStyle(wrapNode).display : 'N/A'}"
  -> text position: "${textStyle ? textStyle.position : 'N/A'}", left: "${textStyle ? textStyle.left : 'N/A'}"
  -> text rect: left=${textRect ? textRect.left.toFixed(1) : 'N/A'}, width=${textRect ? textRect.width.toFixed(1) : 'N/A'}\n\n`;

            profilingDumpText += lineLog;

            // Tạo giao diện trực quan hiển thị lên Popup
            const badgeBg = rowIndex === 0 ? "#eff6ff" : "#fdf2f8";
            const badgeColor = rowIndex === 0 ? "#1d4ed8" : "#be185d";

            htmlTelemetryList += `
            <div style="background: ${badgeBg}; border: 1px solid ${rowIndex === 0 ? '#bfdbfe' : '#fbcfe8'}; padding: 8px; border-radius: 4px; font-family: monospace; font-size: 8.5pt; line-height: 1.4;">
                <b style="color: ${badgeColor}; font-size: 9.5pt;">Level ${rowIndex + 1} Cột [${idx}]: "${labelText}"</b><br/>
                <span style="color:#475569;">th-tag:</span> position: <span style="font-weight:700;">${thStyle.position}</span> | left: <b>${thStyle.left}</b> | width: <b>${rect.width.toFixed(0)}px</b><br/>
                <span style="color:#475569;">th-box:</span> left = ${rect.left.toFixed(0)} | right = ${rect.right.toFixed(0)}<br/>
                <span style="color:#475569;">text-tag:</span> position: <b>${textStyle ? textStyle.position : 'N/A'}</b> | left: <b>${textStyle ? textStyle.left : 'N/A'}</b> | width: <b>${textRect ? textRect.width.toFixed(0) : '0'}px</b><br/>
                <span style="color:#475569;">text-box:</span> left = ${textRect ? textRect.left.toFixed(0) : 'N/A'}
            </div>
        `;
        });

        // Thu thập bản đồ tọa độ phẳng của toàn bộ Column Leaves (Cả Measure gốc lẫn Measure ảo)
        let htmlLeafMapList = "";
        profilingDumpText += `\n=== COLUMN LEAF COORDINATE MAPPING (NEW VS OLD INDEX) ===\n`;

        if (this.dataParser && this.dataParser.columnLeafNodes) {
            this.dataParser.columnLeafNodes.forEach((leaf: any) => {
                const pathStr = (leaf.path || leaf.labels || []).join(" ➔ ");
                const isVirtual = leaf.labels && leaf.labels[leaf.labels.length - 1].includes("Tỷ lệ"); // Nhận diện nhanh measure ảo

                profilingDumpText += `Calculated_Index [${leaf.index}]: Path="${pathStr}" | ValueSourceIdx=${leaf.valueSourceIndex}\n`;

                const leafBg = isVirtual ? "#fff7ed" : "#f0fdf4";
                const leafBorder = isVirtual ? "#ffedd5" : "#dcfce7";
                const leafColor = isVirtual ? "#ea580c" : "#15803d";

                htmlLeafMapList += `
                    <div style="background: ${leafBg}; border: 1px solid ${leafBorder}; padding: 6px 10px; border-radius: 4px; font-family: monospace; font-size: 8.5pt; display: flex; justify-content: space-between; align-items: center;">
                        <div>
                            <b style="color: ${leafColor}; font-size: 9pt;">[Tọa độ Ô: ${leaf.index}]</b> 
                            <span style="color: #475569; margin-left: 6px;">${pathStr}</span>
                        </div>
                        <div style="color: #64748b; font-size: 8pt; background: #ffffff; padding: 2px 6px; border-radius: 3px; border: 1px solid #e2e8f0;">
                            Source_Idx: ${leaf.valueSourceIndex}
                        </div>
                    </div>
                `;
            });
        }

        body.innerHTML = `
        <div style="display: flex; justify-content: space-between; align-items: center; background: #f8fafc; border: 1px solid #cbd5e1; padding: 10px; border-radius: 6px;">
            <div>
                <div style="font-weight:700; color:#0f172a; margin-bottom:4px;">📊 Live Scroll Context:</div>
                • Vị trí cuộn ngang hiện tại: <b style="color:#2563eb;">${containerScrollLeft}px</b><br/>
                • Độ rộng bức vách hàng (Cố định): <b style="color:#059669;">${currentLiveRowHeadersWidth}px</b>
            </div>
            <button id="pm-btn-copy-telemetry" style="background: #ffffff; border: 1px solid #cbd5e1; color: #475569; padding: 6px 12px; border-radius: 4px; font-weight: 600; font-size: 8.5pt; cursor: pointer; display: inline-flex; align-items: center; gap: 4px; transition: all 0.2s; white-space: nowrap;">
                📋 Copy Full Content
            </button>
        </div>
        <div style="display: flex; flex-direction: column; gap: 8px; margin-top: 4px;">
            <div style="font-weight:700; color:#0f172a;">🧮 Bản đồ tọa độ Measure mới so với cũ (Column Leaf Nodes):</div>
            <div style="display: flex; flex-direction: column; gap: 4px; max-height: 160px; overflow-y: auto; border: 1px solid #e2e8f0; padding: 6px; border-radius: 6px; background: #fafafa;">
                ${htmlLeafMapList || "<div style='color:#94a3b8; text-align:center;'>Không tìm thấy dữ liệu cấu trúc cột</div>"}
            </div>
        </div>
        <div style="display: flex; flex-direction: column; gap: 8px; margin-top: 8px;">
            <div style="font-weight:700; color:#0f172a;">📐 Tọa độ biên vật lý (DOM elements):</div>
            ${htmlTelemetryList}
        </div>
    `;

        // Đính kèm sự kiện copy nội dung text trắc địa phẳng ra clipboard
        const copyBtn = body.querySelector("#pm-btn-copy-telemetry") as HTMLButtonElement;
        if (copyBtn) {
            copyBtn.addEventListener("click", () => {
                navigator.clipboard.writeText(profilingDumpText).then(() => {
                    const originalHTML = copyBtn.innerHTML;
                    copyBtn.innerHTML = "✅ Copied!";
                    copyBtn.style.borderColor = "#10b981";
                    copyBtn.style.color = "#10b981";
                    copyBtn.style.background = "#f0fdf4";

                    setTimeout(() => {
                        copyBtn.innerHTML = originalHTML;
                        copyBtn.style.borderColor = "#cbd5e1";
                        copyBtn.style.color = "#475569";
                        copyBtn.style.background = "#ffffff";
                    }, 2000);
                }).catch(err => {
                    console.error("Không thể truy cập hệ thống Clipboard: ", err);
                });
            });
        }
        const footer = document.createElement("div");
        footer.className = "pm-popup-footer";
        footer.style.cssText = "display: flex; gap: 8px; justify-content: flex-end; padding: 12px; border-top: 1px solid #cbd5e1;";

        // 🔥 THÊM NÚT COPY ĐỘC QUYỀN: Gom toàn bộ nhật ký trắc địa thành chuỗi văn bản và cho phép copy 1-click
        const btnCopyMetrics = document.createElement("button");
        btnCopyMetrics.className = "pm-btn";
        btnCopyMetrics.style.cssText = "background-color: #16a34a; color: #ffffff; border-color: #16a34a; font-weight: 600;";
        btnCopyMetrics.textContent = "📋 Copy Diagnostic Data";

        btnCopyMetrics.onclick = (e) => {
            e.stopPropagation();
            try {
                const dummy = document.createElement("textarea");
                dummy.value = profilingDumpText;
                dummy.style.position = "fixed"; dummy.style.opacity = "0";
                document.body.appendChild(dummy);
                dummy.select();
                document.execCommand("copy");
                document.body.removeChild(dummy);

                btnCopyMetrics.textContent = "✓ Copied Successfully!";
                btnCopyMetrics.style.backgroundColor = "#15803d";
                setTimeout(() => {
                    btnCopyMetrics.textContent = "📋 Copy Diagnostic Data";
                    btnCopyMetrics.style.backgroundColor = "#16a34a";
                }, 1500);
            } catch (err) {
                // Cơ chế dự phòng bằng Clipboard API nếu trình duyệt chặn execCommand
                if (navigator.clipboard && navigator.clipboard.writeText) {
                    navigator.clipboard.writeText(profilingDumpText).then(() => {
                        btnCopyMetrics.textContent = "✓ Copied Successfully!";
                        setTimeout(() => { btnCopyMetrics.textContent = "📋 Copy Diagnostic Data"; }, 1500);
                    });
                }
            }
        };
        footer.appendChild(btnCopyMetrics);

        const btnCloseReal = document.createElement("button");
        btnCloseReal.textContent = "Close Explorer";
        btnCloseReal.className = "pm-btn";
        btnCloseReal.onclick = () => this.closeAllPopups();
        // NEW CODE - Đã sửa lỗi biên dịch TS, quy về biến 'header' chuẩn của popup
        footer.appendChild(btnCloseReal);

        popup.appendChild(footer);
        this.makeDraggable(popup, header);
    }

    private toggleColumnNode(key: string): void {
        if (this.collapsedColKeys.has(key)) {
            this.collapsedColKeys.delete(key);
        } else {
            this.collapsedColKeys.add(key);
        }
        this.updateTreeAndRender();
        this.persistInternalState();
    }

    private renderSortPopupContent(): void {
        const popup = this.sortPopup;
        while (popup.firstChild) popup.removeChild(popup.firstChild);

        const header = document.createElement("div");
        header.className = "pm-popup-header";
        header.textContent = "Multi-Level Advanced Sorting Model";
        popup.appendChild(header);

        // Khung chứa nội dung chính của popup
        const innerContentBody = document.createElement("div");
        innerContentBody.style.cssText = "display: flex; flex-direction: column; gap: 12px; padding: 16px; box-sizing: border-box;";
        popup.appendChild(innerContentBody);

        // Trích xuất danh sách nhãn chữ từ metadata phục vụ việc dịch tên hiển thị cho bảng thống kê
        const rowLabels: string[] = (this.lastMatrix?.rows?.levels || []).map(l => l.sources[0].displayName);
        const trueColLevels = (this.lastMatrix?.columns?.levels || []).filter(l =>
            !l.sources.some(s => s.isMeasure || (s.roles && s.roles["Values"]))
        );
        const colLabels: string[] = trueColLevels.map(l => l.sources[0].displayName);
        const metricLabels: string[] = (this.lastMatrix?.valueSources || []).map(src => src ? src.displayName : "Measure");

        // =========================================================================
        // 📊 PHẦN THỐNG KÊ NHỎ: CHUỖI THỨ TỰ CÁC CỘT ĐANG SORT TRÊN HỆ THỐNG (TOP PANEL)
        // =========================================================================
        const summaryBox = document.createElement("div");
        summaryBox.style.cssText = "background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 6px; padding: 10px 14px; text-align: left; font-family: system-ui, -apple-system, sans-serif; font-size: 9pt; box-sizing: border-box; width: 100%; min-height: 42px; display: flex; flex-direction: column; justify-content: center;";

        if (!this.sortQueue || this.sortQueue.length === 0) {
            summaryBox.innerHTML = `<span style="color: #64748b; font-style: italic;">ℹ️ No active sorting rules. Click on any field below or columns outside to build your multi-level sort sequence.</span>`;
        } else {
            let summaryHtml = `<b style="color: #0f172a; display: block; margin-bottom: 6px; font-size: 9.5pt;">⚡ Active Sort Sequence (Priority Order):</b>`;
            summaryHtml += `<div style="display: flex; flex-wrap: wrap; gap: 6px; align-items: center;">`;

            this.sortQueue.forEach((rule, idx) => {
                let name = "";
                let badgeColor = "#2563eb";
                let badgeText = "";

                if (rule.type === "row-dim") {
                    name = rowLabels[rule.index] || `Row Dim ${rule.index + 1}`;
                    badgeText = "Row";
                    badgeColor = "#2563eb";
                } else if (rule.type === "col-dim") {
                    name = colLabels[rule.index] || `Col Dim ${rule.index + 1}`;
                    badgeText = "Column";
                    badgeColor = "#be185d";
                } else if (rule.type === "measure-total") {
                    name = metricLabels[rule.index] || `Measure ${rule.index + 1}`;
                    badgeText = "Measure Total";
                    badgeColor = "#7c3aed";
                } else if (rule.type === "measure-detail") {
                    // Dịch thông minh chuỗi giao điểm cột phẳng nếu người dùng click từ bên ngoài ma trận
                    const leaf = (this.dataParser.columnLeafNodes || []).find(l => l.index === rule.index);
                    if (leaf) {
                        const pathStr = (leaf.labels || []).filter(Boolean).join(" ➔ ");
                        const mName = this.lastMatrix?.valueSources?.[leaf.valueSourceIndex]?.displayName || "Measure";
                        name = pathStr ? `${pathStr} (${mName})` : mName;
                    } else {
                        name = `Column Cell #${rule.index}`;
                    }
                    badgeText = "Specific Cell";
                    badgeColor = "#0d9488";
                }

                const arrowSign = rule.direction === "asc" ? "▲" : "▼";

                summaryHtml += `
                    <div style="display: inline-flex; align-items: center; background: #ffffff; border: 1px solid #cbd5e1; border-radius: 4px; padding: 4px 8px; font-size: 8.5pt; box-shadow: 0 1px 2px rgba(0,0,0,0.05); max-width: 280px; box-sizing: border-box;">
                        <span style="background: ${badgeColor}; color: #ffffff; font-size: 7.5pt; font-weight: bold; padding: 1px 4px; border-radius: 3px; margin-right: 6px; white-space: nowrap;">#${idx + 1} ${badgeText}</span>
                        <span style="font-weight: 500; color: #334155; margin-right: 4px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;" title="${name}">${name}</span>
                        <span style="color: ${rule.direction === "asc" ? "#16a34a" : "#dc2626"}; font-weight: bold; margin-left: 2px;">${arrowSign}</span>
                    </div>
                `;

                if (idx < this.sortQueue.length - 1) {
                    summaryHtml += `<span style="color: #94a3b8; font-weight: bold; user-select: none;">➔</span>`;
                }
            });

            summaryHtml += `</div>`;
            summaryBox.innerHTML = summaryHtml;
        }
        innerContentBody.appendChild(summaryBox);

        // =========================================================================
        // 🧱 KHUNG THÂN DƯỚI: PHẲNG 3 CỘT TIÊU CHUẨN ĐỒNG BỘ NATIVE
        // =========================================================================
        const flatListColumnsWrapper = document.createElement("div");
        flatListColumnsWrapper.style.cssText = "display: flex; gap: 10px; padding: 0; box-sizing: border-box; width: 100%;";
        innerContentBody.appendChild(flatListColumnsWrapper);

        // Cột 1: Rows (Dimensions)
        this.createSortGroupSection(flatListColumnsWrapper, "Rows (Dimensions)", "row-dim", rowLabels);

        // Cột 2: Columns (Dimensions)
        this.createSortGroupSection(flatListColumnsWrapper, "Columns (Dimensions)", "col-dim", colLabels);

        // Cột 3: Metrics (Values) - Truyền chính xác "measure-total" để đồng bộ tuyệt đối với Type mới
        this.createSortGroupSection(flatListColumnsWrapper, "Metrics (Values)", "measure-total", metricLabels);

        // --- POPUP FOOTER CONTROLS ---
        const footer = document.createElement("div");
        footer.className = "pm-popup-footer";
        footer.style.cssText = "display: flex; gap: 8px; justify-content: flex-end; padding: 12px 16px; border-top: 1px solid #e2e8f0; margin-top: 4px;";

        const btnClear = document.createElement("button");
        btnClear.textContent = "Clear All"; btnClear.className = "pm-btn";
        btnClear.onclick = () => {
            this.sortQueue = [];
            this.renderSortPopupContent();
            this.updateTreeAndRender();
            this.persistInternalState();
        };
        footer.appendChild(btnClear);

        const btnClose = document.createElement("button");
        btnClose.textContent = "Close"; btnClose.className = "pm-btn";
        btnClose.onclick = () => this.closeAllPopups();
        footer.appendChild(btnClose);
        popup.appendChild(footer);

        this.makeDraggable(popup, header);
    }

    // Cắm cờ quản lý trạng thái kích hoạt nhanh bộ lọc nâng cao (Khai báo ở cấp lớp Class)
    private isAdvancedFilterActive: boolean = true;

    private compileAdvancedFilter(script: string): (context: { [key: string]: string }) => boolean {
        // 1. Nếu bộ lọc nâng cao bị tắt bằng nút Switch (OFF) hoặc script trống, bỏ qua điều kiện lọc ngay lập tức
        if (!this.isAdvancedFilterActive || !script || script.trim() === "") {
            return () => true;
        }

        try {
            // 2. Phân tách và loại bỏ triệt để toàn bộ dòng/đoạn văn bản được khóa bởi dấu comment //
            const cleanLines = script.split("\n").map((line: string) => {
                const trimmed = line.trim();
                if (trimmed.startsWith("//")) return ""; // Dòng comment thuần túy
                return line.replace(/\/\/.*$/, "");      // Comment ở cuối dòng lệnh dữ liệu
            });
            const cleanScript = cleanLines.join("\n").trim();

            // Nếu sau khi xóa hết comment mà script trống rỗng thì trả về true mặc định
            if (cleanScript === "") {
                return () => true;
            }

            // GIẢI PHÁP TẬN GỐC: Chuẩn hóa chữ thường cho toàn bộ toán tử và chuỗi điều kiện nhưng GIỮ NGUYÊN chữ hoa/thường của tên trường trong [...]
            let processed = "";
            let lastIndex = 0;
            const keyRegex = /\[([^\]]+)\]/g;
            let match;
            while ((match = keyRegex.exec(cleanScript)) !== null) {
                processed += cleanScript.substring(lastIndex, match.index).toLowerCase();
                processed += match[0];
                lastIndex = keyRegex.lastIndex;
            }
            processed += cleanScript.substring(lastIndex).toLowerCase();
            processed = processed.trim();

            // Xử lý toán tử IN: [Trường] IN ("A", "B") -> mảng đối sánh chuỗi
            processed = processed.replace(/\[([^\]]+)\]\s+IN\s*\(([^)]+)\)/gi, (match, field, list) => {
                const cleanListString = "," + list.toLowerCase().split(",").map((s: string) => s.replace(/["']/g, "").trim()).join(",") + ",";
                return ` "${cleanListString}".includes("," + [${field}] + ",") `;
            });

            // Xử lý toán tử LIKE: [Trường] LIKE "HO%CA" -> RegExp tương thích
            processed = processed.replace(/\[([^\]]+)\]\s+LIKE\s+["']([^"']+)["']/gi, (match, field, pattern) => {
                let regexPattern = pattern.toLowerCase().replace(/%/g, ".*").replace(/_/g, ".");
                if (!regexPattern.startsWith(".*")) regexPattern = "^" + regexPattern;
                if (!regexPattern.endsWith(".*")) regexPattern = regexPattern + "$";
                return ` new RegExp("${regexPattern}", "i").test([${field}]) `;
            });

            // Xử lý các hàm chuỗi CONTAINS, STARTSWITH, ENDSWITH
            processed = processed.replace(/\[([^\]]+)\]\s+CONTAINS\s+["']([^"']+)["']/gi, ' [$1].includes("$2".toLowerCase()) ');
            processed = processed.replace(/\[([^\]]+)\]\s+STARTSWITH\s+["']([^"']+)["']/gi, ' [$1].startsWith("$2".toLowerCase()) ');
            processed = processed.replace(/\[([^\]]+)\]\s+ENDSWITH\s+["']([^"']+)["']/gi, ' [$1].endsWith("$2".toLowerCase()) ');

            // Đồng bộ toán tử so sánh bằng/khác tiêu chuẩn
            processed = processed.replace(/([^=\!<>])=([^=])/g, '$1===$2');
            processed = processed.replace(/<>/g, '!==');

            // Chuyển từ khóa logic sang cú pháp JavaScript
            processed = processed.replace(/\bAND\b/gi, " && ");
            processed = processed.replace(/\bOR\b/gi, " || ");
            processed = processed.replace(/\bNOT\b/gi, " ! ");

            // Ánh xạ khóa trường [Field] đọc trực tiếp từ Context giao điểm
            const finalJsExpression = processed.replace(/\[([^\]]+)\]/g, ' (ctx["$1"] || "").toLowerCase().trim() ');

            return (ctx: { [key: string]: string }) => {
                try {
                    const executeResult = new Function('ctx', `return !!(${finalJsExpression});`);
                    return executeResult(ctx);
                } catch (e) {
                    return false;
                }
            };
        } catch (err) {
            return () => false;
        }
    }

    private toggleAdvancedFilterPopup(): void {
        this.sortPopup.classList.add("pm-hidden");
        this.checkFixPopup.classList.add("pm-hidden");
        this.jsonWorkspacePopup.classList.add("pm-hidden");
        const isHidden = this.advancedFilterPopup.classList.toggle("pm-hidden");

        if (!isHidden) {
            this.backdrop.classList.remove("pm-hidden");
            this.renderAdvancedFilterPopupContent();
            if (this.host && this.host.switchFocusModeState) this.host.switchFocusModeState(true);
        } else {
            this.closeAllPopups();
        }
    }

    private renderAdvancedFilterPopupContent(): void {
        const popup = this.advancedFilterPopup;
        while (popup.firstChild) popup.removeChild(popup.firstChild);

        const activeDims = [...(this.metaRows || []), ...(this.metaCols || [])];
        const activeMeasures = (this.lastMatrix?.valueSources || []).map((src: any) => src ? src.displayName : "Measure");

        // KHỞI TẠO BỘ QUÉT DỮ LIỆU THỰC TẾ ĐỂ PHỤC VỤ HINT CONTEXT VALUE
        const dimValuesMap = new Map<string, Set<string>>();
        activeDims.forEach((d: string) => dimValuesMap.set(d, new Set<string>()));

        if (this.dataParser && this.dataParser.allNodeMap) {
            this.dataParser.allNodeMap.forEach((node: any) => {
                const rowSources = this.lastMatrix?.rows?.levels || [];
                const dimName = rowSources[node.level]?.sources?.[0]?.displayName;
                if (dimName && node.label && node.label !== "Total" && node.label !== "Grand Total") {
                    dimValuesMap.get(dimName)?.add(node.label);
                }
            });
        }
        if (this.dataParser && this.dataParser.columnLeafNodes) {
            const colSources = this.lastMatrix?.columns?.levels || [];
            this.dataParser.columnLeafNodes.forEach((leaf: any) => {
                const path = leaf.path || [];
                path.forEach((lbl: string, lvlIdx: number) => {
                    const dimName = colSources[lvlIdx]?.sources?.[0]?.displayName;
                    if (dimName && lbl && lbl !== "Total" && lbl !== "Grand Total") {
                        dimValuesMap.get(dimName)?.add(lbl);
                    }
                });
            });
        }

        let dimMappingHtml = "";
        if (this.lastMatrix) {
            const rowSources = this.lastMatrix.rows?.levels || [];
            const colSources = (this.lastMatrix.columns?.levels || []).filter((l: any) =>
                !l.sources.some((s: any) => s.isMeasure || (s.roles && s.roles["Values"]))
            );

            rowSources.forEach((src: any, idx: number) => {
                const name = src?.sources?.[0]?.displayName || `Row Dim ${idx + 1}`;
                dimMappingHtml += `<div style="margin-bottom: 4px;">• <b style="color:#2563eb;">[${name}]</b> <span style="color:#64748b; font-size:8pt;">(Trục hàng)</span></div>`;
            });

            colSources.forEach((src: any, cIdx: number) => {
                const name = src?.sources?.[0]?.displayName || `Col Dim ${cIdx + 1}`;
                dimMappingHtml += `<div style="margin-bottom: 4px;">• <b style="color:#be185d;">[${name}]</b> <span style="color:#64748b; font-size:8pt;">(Trục cột)</span></div>`;
            });
        }

        const header = document.createElement("div");
        header.className = "pm-popup-header";
        header.style.cssText = "display: flex; align-items: center; justify-content: space-between; padding: 12px; border-bottom: 1px solid #cbd5e1; cursor: move;";

        const headerTitleWrapper = document.createElement("div");
        headerTitleWrapper.style.cssText = "display: flex; align-items: center; gap: 12px; font-weight: 600; color: #0f172a;";
        headerTitleWrapper.innerHTML = `<span>💻 Advanced Expression Filter Workspace</span>`;

        const toggleWrapper = document.createElement("label");
        toggleWrapper.style.cssText = "display: inline-flex; align-items: center; gap: 6px; cursor: pointer; user-select: none; font-size: 9pt; font-weight: 600; color: #334155;";
        toggleWrapper.innerHTML = `
            <span id="pm-toggle-status-text" style="color: ${this.isAdvancedFilterActive ? '#0d9488' : '#64748b'}">${this.isAdvancedFilterActive ? 'FILTER ON' : 'FILTER OFF'}</span>
            <div style="position: relative; width: 34px; height: 18px; background: ${this.isAdvancedFilterActive ? '#0d9488' : '#cbd5e1'}; border-radius: 9px; transition: background 0.2s; box-shadow: inset 0 1px 3px rgba(0,0,0,0.1);">
                <div style="position: absolute; top: 2px; left: ${this.isAdvancedFilterActive ? '18px' : '2px'}; width: 14px; height: 14px; background: #ffffff; border-radius: 50%; transition: left 0.2s; box-shadow: 0 1px 3px rgba(0,0,0,0.2);"></div>
            </div>
        `;

        toggleWrapper.onclick = (e: MouseEvent) => {
            e.preventDefault();
            this.isAdvancedFilterActive = !this.isAdvancedFilterActive;
            this.updateAdvancedFilterButtonUI(); // Đồng bộ ngay lập tức ra nút Toolbar ngoài
            this.renderer.advancedFilterScript = this.advancedFilterScript;
            this.renderer.evaluateAdvancedFilter = this.compileAdvancedFilter(this.advancedFilterScript);
            this.updateTreeAndRender();
            this.renderAdvancedFilterPopupContent(); // Làm mới lại Popup
        };

        header.appendChild(headerTitleWrapper);
        header.appendChild(toggleWrapper);
        popup.appendChild(header);

        const body = document.createElement("div");
        body.style.cssText = "display: flex; flex: 1; overflow: hidden; padding: 12px; gap: 16px; position: relative;";
        popup.appendChild(body);

        const guidePanel = document.createElement("div");
        guidePanel.style.cssText = "flex: 4; display: flex; flex-direction: column; background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 4px; padding: 12px; overflow-y: auto; font-family: 'Segoe UI', system-ui; font-size: 9pt; color: #334155; line-height: 1.5; text-align: left;";

        // CHỈNH SỬA VÍ DỤ MẪU: Định dạng cấu trúc thụt lề Allman vuông vắn, rõ nét phân cấp
        guidePanel.innerHTML = `
            <div style="margin-bottom: 10px; font-size: 8.5pt;">
                <b style="font-size:9.5pt; color:#0f172a;">📋 Danh sách Dimensions hệ thống:</b><br/>
                <div style="background:#ffffff; border:1px solid #e2e8f0; padding:6px; border-radius:4px; margin-top:4px; font-family:monospace; max-height: 100px; overflow-y: auto;">
                    ${dimMappingHtml || "[Không có dimension]"}
                </div>
            </div>
            
            <div class="pm-filter-acc-header" style="font-weight: 700; font-size: 9.5pt; color: #0f172a; border-bottom: 1px solid #e2e8f0; padding: 6px 8px; cursor: pointer; display: flex; justify-content: space-between; align-items: center; border-left: 4px solid #0d9488; background: #f1f5f9; border-radius: 0 4px 4px 0; user-select:none;">
                <span>📖 Danh sách Hàm & Toán tử hỗ trợ</span>
                <span class="pm-arrow">▼</span>
            </div>
            <div class="pm-filter-acc-content" style="padding: 6px 4px; font-size: 8.5pt; display:flex; flex-direction:column; gap:6px;">
                <div>• <b>CONTAINS:</b> Kiểm tra chứa chuỗi<br/><code style="color:#0f766e;">[sm_sales_channel] CONTAINS "HORECA"</code></div>
                <div>• <b>STARTSWITH / ENDSWITH:</b> Kiểm tra bắt đầu/kết thúc<br/><code style="color:#0f766e;">[sm_sales_channel] STARTSWITH "Market"</code></div>
                <div>• <b>LIKE:</b> Tìm kiếm theo mẫu (% là chuỗi, _ là 1 ký tự)<br/><code style="color:#0f766e;">[sm_sales_channel] LIKE "HO%CA"</code></div>
                <div>• <b>IN:</b> Đối sánh danh sách tập hợp<br/><code style="color:#0f766e;">[order_final_status] IN ("Success", "3PL pending")</code></div>
                <div>• <b>Toán tử logic:</b> <code style="font-weight:700;color:#b45309;">AND</code>, <code style="font-weight:700;color:#b45309;">OR</code>, <code style="font-weight:700;color:#b45309;">NOT</code>, <code style="font-weight:700;color:#b45309;">=</code>, <code style="font-weight:700;color:#b45309;">&lt;&gt;</code></div>
            </div>

            <div style="font-weight: 600; color: #2563eb; margin-top: 10px;">💡 Ví dụ mẫu câu lệnh chuẩn Allman:</div>
            <pre style="background: #ffffff; border-left: 4px solid #2563eb; padding: 8px; border-radius: 4px; font-size: 8.5pt; font-family: Consolas, monospace; white-space: pre; color: #1e293b; margin-top: 4px; box-shadow: 0 1px 2px rgba(0,0,0,0.05); line-height: 1.45;">(\n    [sm_sales_channel] = "Retail"\n    AND [order_final_status] = "Success"\n)\nOR [APPLIED_STATUS] = "ARCHIVED"</pre>
        `;
        body.appendChild(guidePanel);

        guidePanel.querySelectorAll(".pm-filter-acc-header").forEach((el: any) => {
            el.onclick = () => {
                const content = el.nextElementSibling as HTMLElement;
                const arrow = el.querySelector(".pm-arrow") as HTMLElement;
                if (content) {
                    const isHidden = content.style.display === "none";
                    content.style.display = isHidden ? "flex" : "none";
                    if (arrow) arrow.textContent = isHidden ? "▼" : "►";
                }
            };
        });

        const editorSection = document.createElement("div");
        editorSection.style.cssText = "flex: 6; display: flex; flex-direction: column; gap: 8px; position: relative;";

        const searchContainer = document.createElement("div");
        searchContainer.style.cssText = "display: flex; gap: 6px; align-items: center; width: 100%; position: relative;";

        const searchInp = document.createElement("input");
        searchInp.type = "text"; searchInp.placeholder = "🔍 Find text, columns, keywords or values...";
        searchInp.style.cssText = "flex: 1; padding: 5px 10px; font-size: 9.5pt; border: 1px solid #cbd5e1; border-radius: 4px; outline: none; box-sizing: border-box;";
        searchContainer.appendChild(searchInp);

        const searchHintBox = document.createElement("div");
        searchHintBox.style.cssText = "position: absolute; display: none; width: 100%; max-height: 140px; background: #ffffff; border: 1px solid #cbd5e1; box-shadow: 0 4px 12px rgba(0,0,0,0.15); border-radius: 4px; overflow-y: auto; z-index: 10000; font-family: Consolas, monospace; font-size: 9pt; top: 32px; left: 0;";
        searchContainer.appendChild(searchHintBox);
        editorSection.appendChild(searchContainer);

        const editorWrapper = document.createElement("div");
        editorWrapper.style.cssText = "flex: 1; display: flex; border: 1px solid #cbd5e1; border-radius: 4px; overflow: hidden; position: relative; background: #ffffff;";

        const gutter = document.createElement("div");
        gutter.style.cssText = "width: 45px; background: #f1f5f9; color: #94a3b8; text-align: right; padding: 12px 8px; font-family: Consolas, Monaco, monospace; font-size: 10pt; line-height: 20px; user-select: none; border-right: 1px solid #cbd5e1; overflow: hidden; box-sizing: border-box;";

        const textarea = document.createElement("textarea");
        textarea.style.cssText = "flex: 1; border: none; outline: none; padding: 12px; resize: none; font-family: Consolas, Monaco, monospace; font-size: 10pt; line-height: 20px; white-space: pre; overflow-x: auto; background: #ffffff; color: #0f172a; margin: 0; position: relative; z-index: 2;";
        textarea.value = this.advancedFilterScript;

        textarea.style.setProperty("background-image", "linear-gradient(to right, rgba(148, 163, 184, 0.12) 1px, transparent 1px)", "important");
        textarea.style.setProperty("background-size", "4ch 100%", "important");
        textarea.style.setProperty("background-position", "12px 0", "important");
        textarea.style.setProperty("background-repeat", "repeat-x", "important");

        editorWrapper.appendChild(gutter);
        editorWrapper.appendChild(textarea);
        editorSection.appendChild(editorWrapper);

        const logPanel = document.createElement("div");
        logPanel.style.cssText = "padding: 8px 12px; background: #fffbeb; border: 1px solid #fef3c7; border-radius: 6px; color: #b45309; font-size: 8.5pt; text-align: left; max-height: 80px; overflow-y: auto; display: none; line-height: 1.4; font-family: system-ui, sans-serif;";
        editorSection.appendChild(logPanel);
        body.appendChild(editorSection);

        const filterHintBox = document.createElement("div");
        filterHintBox.style.cssText = "position: absolute; display: none; width: 320px; max-height: 180px; background: #ffffff; border: 1px solid #94a3b8; box-shadow: 0 4px 12px rgba(0,0,0,0.15); border-radius: 4px; overflow-y: auto; z-index: 9999; font-family: Consolas, Monaco, monospace; font-size: 9.5pt;";
        body.appendChild(filterHintBox);

        const filterKeywords = ["AND", "OR", "NOT", "LIKE", "IN", "CONTAINS", "STARTSWITH", "ENDSWITH"];
        let activeFilterHintIdx = 0;
        let currentFilterMatches: { type: "keyword" | "dimension" | "value"; text: string; display: string; cleanWord: string }[] = [];

        // 🌟 VÁ LỖI SCOPE BIẾN: Đưa lên đầu hàm để phá bỏ hoàn toàn lỗi trượt phạm vi truy cập hạ nguồn
        let activeSearchHintIdx = 0;
        let currentSearchMatches: string[] = [];

        const hideFilterHintBox = () => { filterHintBox.style.display = "none"; currentFilterMatches = []; };
        textarea.onscroll = () => gutter.scrollTop = textarea.scrollTop;

        // 🌟 LÀM MỜ CHỮ: Cập nhật nhuộm mờ màu xám nhạt (opacity 0.45) lên Gutter chỉ số dòng nếu phát hiện dòng bắt đầu bằng //
        const updateFilterEditorMetrics = (activeLine?: number, matchingLine?: number, searchQuery?: string) => {
            const lines = textarea.value.split("\n");
            gutter.innerHTML = "";
            lines.forEach((lineText, idx) => {
                const lineNum = idx + 1;
                const rowGutter = document.createElement("div");
                rowGutter.style.cssText = "height: 20px; line-height: 20px; width: 100%; display: block; text-align: right; font-size: 9.5pt; box-sizing: border-box; padding-right: 2px; border-left: 4px solid transparent; transition: all 0.05s;";
                rowGutter.textContent = lineNum.toString();

                if (lineText.trim().startsWith("//")) {
                    rowGutter.style.setProperty("color", "#cbd5e1", "important");
                    rowGutter.style.setProperty("background-color", "#f8fafc", "important");
                    rowGutter.style.setProperty("opacity", "0.45", "important");
                    rowGutter.style.setProperty("font-style", "italic", "important");
                } else if (lineNum === activeLine || lineNum === matchingLine) {
                    rowGutter.style.setProperty("background-color", "#fef3c7", "important");
                    rowGutter.style.setProperty("color", "#d97706", "important");
                    rowGutter.style.setProperty("font-weight", "700", "important");
                    rowGutter.style.setProperty("border-left", "4px solid #d97706", "important");
                } else if (searchQuery && searchQuery.trim().length > 0 && lineText.toLowerCase().includes(searchQuery.toLowerCase())) {
                    rowGutter.style.setProperty("background-color", "#fef08a", "important");
                    rowGutter.style.setProperty("color", "#854d0e", "important");
                    rowGutter.style.setProperty("font-weight", "700", "important");
                    rowGutter.style.setProperty("border-left", "4px solid #eab308", "important");
                } else {
                    rowGutter.style.color = "#94a3b8";
                }
                gutter.appendChild(rowGutter);
            });
        };

        const checkFilterBracketsHighlight = () => {
            const text = textarea.value;
            const cursor = textarea.selectionStart;
            let charToCheck = text[cursor];
            let charPos = cursor;

            if (charToCheck !== '(' && charToCheck !== ')') {
                charToCheck = text[cursor - 1];
                charPos = cursor - 1;
            }

            if (charToCheck === '(' || charToCheck === ')') {
                const activeLine = text.substring(0, charPos).split("\n").length;
                let matchPos = -1;

                if (charToCheck === '(') {
                    let count = 1;
                    for (let i = charPos + 1; i < text.length; i++) {
                        if (text[i] === '(') count++;
                        if (text[i] === ')') count--;
                        if (count === 0) { matchPos = i; break; }
                    }
                } else {
                    let count = 1;
                    for (let i = charPos - 1; i >= 0; i--) {
                        if (text[i] === ')') count++;
                        if (text[i] === '(') count--;
                        if (count === 0) { matchPos = i; break; }
                    }
                }

                if (matchPos >= 0) {
                    const matchingLine = text.substring(0, matchPos).split("\n").length;
                    updateFilterEditorMetrics(activeLine, matchingLine, searchInp.value);
                    return;
                }
            }
            updateFilterEditorMetrics(undefined, undefined, searchInp.value);
        };

        textarea.oninput = () => {
            checkFilterBracketsHighlight();

            const cursor = textarea.selectionStart;
            const text = textarea.value;
            const textBeforeCursor = text.substring(0, cursor);

            const clauses = textBeforeCursor.split(/\b(?:and|or)\b/i);
            const lastClause = clauses[clauses.length - 1];

            const lastOpMatch = lastClause.match(/\[([^\]]+)\]\s*(?:=|in|like|contains|startswith|endswith)\s*\(?\s*([^()]*)$/i);

            let startIdx = cursor - 1;
            while (startIdx >= 0 && /[a-zA-Z0-9_\u00A0-\uFFFF]/.test(text[startIdx])) startIdx--;
            startIdx++;
            const currentWord = text.substring(startIdx, cursor).trim();

            currentFilterMatches = [];

            if (lastOpMatch) {
                const targetDimName = lastOpMatch[1];
                const cleanTypedWord = lastOpMatch[2].replace(/["']/g, "").trim().toLowerCase();

                const valuesSet = dimValuesMap.get(targetDimName);
                if (valuesSet) {
                    valuesSet.forEach((val: string) => {
                        if (val.toLowerCase().includes(cleanTypedWord) && val.toLowerCase() !== cleanTypedWord) {
                            currentFilterMatches.push({
                                type: "value",
                                text: val,
                                display: `${val} <span style="color:#64748b; font-size:7.5pt;">[Value của ${targetDimName}]</span>`,
                                cleanWord: lastOpMatch[2]
                            });
                        }
                    });
                }
            } else {
                if (currentWord.length > 0) {
                    activeDims.forEach((dim: string) => {
                        if (dim.toLowerCase().includes(currentWord.toLowerCase())) {
                            currentFilterMatches.push({ type: "dimension", text: dim, display: dim, cleanWord: currentWord });
                        }
                    });

                    filterKeywords.forEach((kw: string) => {
                        if (kw.toLowerCase().startsWith(currentWord.toLowerCase())) {
                            currentFilterMatches.push({ type: "keyword", text: kw, display: kw, cleanWord: currentWord });
                        }
                    });
                }
            }

            currentFilterMatches = currentFilterMatches.slice(0, 40);

            if (currentFilterMatches.length > 0) {
                filterHintBox.innerHTML = ""; activeFilterHintIdx = 0;
                currentFilterMatches.forEach((match, idx) => {
                    const row = document.createElement("div");
                    row.style.cssText = "padding: 5px 10px; cursor: pointer; color: #1e293b; text-align: left; border-bottom: 1px dashed #f1f5f9;";
                    if (idx === 0) row.style.cssText += "background: #eff6ff; font-weight:600;";

                    let typePrefix = "";
                    if (match.type === "keyword") typePrefix = '<span style="color:#7c3aed; font-weight:700; margin-right:6px;">[Hàm]</span>';
                    else if (match.type === "dimension") typePrefix = '<span style="color:#2563eb; font-weight:700; margin-right:6px;">[Cột]</span>';
                    else if (match.type === "value") typePrefix = '<span style="color:#0d9488; font-weight:700; margin-right:6px;">[Giá trị]</span>';

                    row.innerHTML = typePrefix + match.display;
                    row.onclick = (e) => {
                        e.stopPropagation();
                        insertSmartFilterHint(match);
                    };
                    filterHintBox.appendChild(row);
                });

                filterHintBox.style.display = "block";
                filterHintBox.style.left = "380px";
                filterHintBox.style.bottom = "60px";
            } else {
                hideFilterHintBox();
            }
        };

        const insertSmartFilterHint = (item: { type: "keyword" | "dimension" | "value"; text: string; cleanWord: string }) => {
            const cursor = textarea.selectionStart;
            const text = textarea.value;
            let start = cursor - item.cleanWord.length;

            let insertedString = "";
            if (item.type === "keyword") {
                insertedString = item.text + " ";
            } else if (item.type === "dimension") {
                insertedString = `[${item.text}]`;
            } else if (item.type === "value") {
                const isNumber = !isNaN(Number(item.text)) && item.text.trim() !== "";
                insertedString = isNumber ? item.text : `"${item.text}"`;
            }

            textarea.value = text.substring(0, start) + insertedString + text.substring(cursor);
            textarea.focus();
            const newPos = start + insertedString.length;
            textarea.setSelectionRange(newPos, newPos);
            hideFilterHintBox();
            checkFilterBracketsHighlight();
        };

        textarea.onkeydown = (e: KeyboardEvent) => {
            // PHÍM TẮT CTRL + / : Thêm nhanh hoặc gỡ bỏ dấu comment // lên dòng đang bôi đen
            if (e.ctrlKey && (e.key === "/" || e.key === "?")) {
                e.preventDefault();
                const start = textarea.selectionStart;
                const end = textarea.selectionEnd;
                const text = textarea.value;

                const startLineIdx = text.substring(0, start).lastIndexOf("\n") + 1;
                let endLineIdx = text.indexOf("\n", end);
                if (endLineIdx === -1) endLineIdx = text.length;

                const selectedText = text.substring(startLineIdx, endLineIdx);
                const lines = selectedText.split("\n");

                const allCommented = lines.every((l: string) => l.trim().startsWith("//"));
                const updatedLines = lines.map((l: string) => {
                    if (allCommented) {
                        return l.replace(/^(\s*)\/\/ ?/, "$1");
                    } else {
                        return l.trim().startsWith("//") ? l : "// " + l;
                    }
                });

                const newSelectedText = updatedLines.join("\n");
                textarea.value = text.substring(0, startLineIdx) + newSelectedText + text.substring(endLineIdx);

                textarea.setSelectionRange(startLineIdx, startLineIdx + newSelectedText.length);
                if (textarea.oninput) {
                    textarea.oninput(null as any);
                }
                return;
            }

            if (filterHintBox.style.display === "block" && currentFilterMatches.length > 0) {
                const rows = filterHintBox.children;
                if (e.key === "ArrowDown") {
                    e.preventDefault(); (rows[activeFilterHintIdx] as HTMLElement).style.background = "";
                    activeFilterHintIdx = (activeFilterHintIdx + 1) % currentFilterMatches.length;
                    (rows[activeFilterHintIdx] as HTMLElement).style.background = "#eff6ff"; rows[activeFilterHintIdx].scrollIntoView({ block: "nearest" });
                } else if (e.key === "ArrowUp") {
                    e.preventDefault(); (rows[activeFilterHintIdx] as HTMLElement).style.background = "";
                    activeFilterHintIdx = (activeFilterHintIdx - 1 + currentFilterMatches.length) % currentFilterMatches.length;
                    (rows[activeFilterHintIdx] as HTMLElement).style.background = "#eff6ff"; rows[activeFilterHintIdx].scrollIntoView({ block: "nearest" });
                } else if (e.key === "Enter" || e.key === "Tab") {
                    e.preventDefault();
                    insertSmartFilterHint(currentFilterMatches[activeFilterHintIdx]);
                } else if (e.key === "Escape") {
                    hideFilterHintBox();
                }
            }
        };

        textarea.onkeyup = () => checkFilterBracketsHighlight();
        textarea.onclick = () => checkFilterBracketsHighlight();

        // =========================================================================
        // 🔍 ENGINE LOGIC CHO THANH SEARCH: AUTOCOMPLETE HINT & REAL-TIME GLOW
        // =========================================================================
        searchInp.oninput = () => {
            const query = searchInp.value.trim();
            updateFilterEditorMetrics(undefined, undefined, query);

            if (query.length > 0) {
                searchHintBox.innerHTML = "";
                const allTerms = [...filterKeywords, ...activeDims, ...activeMeasures];
                currentSearchMatches = allTerms.filter((t: string) => t.toLowerCase().includes(query.toLowerCase()) && t.toLowerCase() !== query.toLowerCase());
                activeSearchHintIdx = 0;

                if (currentSearchMatches.length > 0) {
                    // 🌟 VÁ LỖI TS7006: Định kiểu dữ liệu (term: string, idx: number) rõ ràng để vượt qua Strict Mode của tsconfig
                    currentSearchMatches.forEach((term: string, idx: number) => {
                        const row = document.createElement("div");
                        row.style.cssText = "padding: 5px 10px; cursor: pointer; color: #334155; border-bottom: 1px dashed #f1f5f9; text-align: left;";
                        if (idx === 0) row.style.cssText += "background: #eff6ff; font-weight: 600;";

                        const isMetric = activeMeasures.includes(term);
                        const isDim = activeDims.includes(term);
                        const prefix = isMetric ? '<span style="color:#2563eb;font-weight:700;margin-right:6px;">[M]</span>' : (isDim ? '<span style="color:#be185d;font-weight:700;margin-right:6px;">[D]</span>' : '<span style="color:#7c3aed;font-weight:700;margin-right:6px;">[K]</span>');

                        row.innerHTML = prefix + term;
                        row.onclick = (e) => {
                            e.stopPropagation();
                            searchInp.value = term;
                            searchHintBox.style.display = "none";
                            updateFilterEditorMetrics(undefined, undefined, term);
                        };
                        searchHintBox.appendChild(row);
                    });
                    searchHintBox.style.display = "block";
                } else {
                    searchHintBox.style.display = "none";
                }
            } else {
                searchHintBox.style.display = "none";
            }
        };

        searchInp.onkeydown = (e: KeyboardEvent) => {
            if (searchHintBox.style.display === "block" && currentSearchMatches.length > 0) {
                const rows = searchHintBox.children;
                if (e.key === "ArrowDown") {
                    e.preventDefault(); (rows[activeSearchHintIdx] as HTMLElement).style.background = "";
                    activeSearchHintIdx = (activeFilterHintIdx + 1) % currentSearchMatches.length;
                    (rows[activeSearchHintIdx] as HTMLElement).style.background = "#eff6ff"; rows[activeSearchHintIdx].scrollIntoView({ block: "nearest" });
                } else if (e.key === "ArrowUp") {
                    e.preventDefault(); (rows[activeSearchHintIdx] as HTMLElement).style.background = "";
                    activeSearchHintIdx = (activeSearchHintIdx - 1 + currentSearchMatches.length) % currentSearchMatches.length;
                    (rows[activeSearchHintIdx] as HTMLElement).style.background = "#eff6ff"; rows[activeSearchHintIdx].scrollIntoView({ block: "nearest" });
                } else if (e.key === "Enter" || e.key === "Tab") {
                    e.preventDefault();
                    searchInp.value = currentSearchMatches[activeSearchHintIdx];
                    searchHintBox.style.display = "none";
                    updateFilterEditorMetrics(undefined, undefined, searchInp.value);
                }
            }
        };

        document.addEventListener("click", () => { searchHintBox.style.display = "none"; });
        searchInp.onclick = (e: MouseEvent) => e.stopPropagation();

        setTimeout(() => updateFilterEditorMetrics(), 50);

        // ⚙️ ENGINE CẤU TRÚC: Cải tiến bóc tách dòng thông minh bảo vệ dòng comment // không bị gãy dòng
        const beautifyExpression = (expr: string): string => {
            const lines = expr.split("\n");
            let depth = 0;
            const outputLines: string[] = [];

            lines.forEach((line: string) => {
                const trimmed = line.trim();
                if (trimmed.startsWith("//")) {
                    outputLines.push("    ".repeat(depth) + trimmed);
                    return;
                }

                let codePart = trimmed;
                let commentPart = "";
                const commentIdx = trimmed.indexOf("//");
                if (commentIdx !== -1) {
                    codePart = trimmed.substring(0, commentIdx).trim();
                    commentPart = trimmed.substring(commentIdx).trim();
                }

                if (!codePart) {
                    if (commentPart) outputLines.push("    ".repeat(depth) + commentPart);
                    return;
                }

                let cleanText = codePart
                    .replace(/\s+/g, " ")
                    .replace(/\b(and|or|not|in|like|contains|startswith|endswith)\b/gi, (m: string) => m.toUpperCase())
                    .replace(/\s*([=<>(),])\s*/g, " $1 ")
                    .replace(/\s*===\s*/g, " = ")
                    .replace(/\(\s+/g, "(")
                    .replace(/\s+\)/g, ")")
                    .replace(/\(\s*\)/g, "()");

                let parts = cleanText.split(/(\bAND\b|\bOR\b|\(|\))/g).map((p: string) => p.trim()).filter((p: string) => p.length > 0);
                let currentLineAccumulator = "";

                parts.forEach((part: string) => {
                    if (part === "(") {
                        if (currentLineAccumulator.trim()) {
                            outputLines.push("    ".repeat(depth) + currentLineAccumulator.trim());
                        }
                        outputLines.push("    ".repeat(depth) + "(");
                        depth++;
                        currentLineAccumulator = "";
                    } else if (part === ")") {
                        if (currentLineAccumulator.trim()) {
                            outputLines.push("    ".repeat(depth) + currentLineAccumulator.trim());
                        }
                        depth = Math.max(0, depth - 1);
                        outputLines.push("    ".repeat(depth) + ")");
                        currentLineAccumulator = "";
                    } else if (part === "AND" || part === "OR") {
                        if (currentLineAccumulator.trim()) {
                            outputLines.push("    ".repeat(depth) + currentLineAccumulator.trim());
                        }
                        currentLineAccumulator = part + " ";
                    } else {
                        currentLineAccumulator += part;
                    }
                });

                if (currentLineAccumulator.trim()) {
                    let finalLine = currentLineAccumulator.trim();
                    if (commentPart) finalLine += " " + commentPart;
                    outputLines.push("    ".repeat(depth) + finalLine);
                } else if (commentPart) {
                    outputLines.push("    ".repeat(depth) + commentPart);
                }
            });

            return outputLines.filter((l: string) => l.trim().length > 0).join("\n");
        };

        const footer = document.createElement("div");
        footer.className = "pm-popup-footer";

        const btnSave = document.createElement("button");
        btnSave.className = "pm-btn";
        btnSave.style.backgroundColor = "#0d9488";
        btnSave.style.color = "#ffffff";
        btnSave.style.borderColor = "#0d9488";
        btnSave.style.fontWeight = "600";
        btnSave.textContent = "Apply Filter ⚡";

        btnSave.onclick = () => {
            logPanel.style.display = "none";
            let code = textarea.value;
            const fixes: string[] = [];

            activeDims.forEach((dim: string) => {
                const escDim = dim.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&');
                const plainRegex = new RegExp(`(?<!\\[)\\b${escDim}\\b(?!\\])`, 'g');
                if (plainRegex.test(code)) {
                    code = code.replace(plainRegex, `[${dim}]`);
                    fixes.push(`🧱 Đưa trường dữ liệu <b>${dim}</b> về dạng chuẩn ngoặc vuông <b>[${dim}]</b>.`);
                }
            });

            const doubleCommaRegex = /(?<=\bin\s*\([^)]*),(\s*,)+/gi;
            if (doubleCommaRegex.test(code)) {
                code = code.replace(doubleCommaRegex, "");
                fixes.push(`🧹 Lọc bỏ các dấu phẩy bị gõ lặp liên tục ở tập hợp lệnh IN.`);
            }
            const trailingCommaInRegex = /,\s*(?=\))/g;
            if (trailingCommaInRegex.test(code)) {
                code = code.replace(trailingCommaInRegex, "");
                fixes.push(`🧹 Xóa dấu phẩy thừa nằm cô độc trước dấu đóng ngoặc <b>)</b>.`);
            }

            filterKeywords.forEach((kw: string) => {
                const kwRegex = new RegExp(`\\b${kw}\\b`, 'gi');
                if (kwRegex.test(code) && (code.match(kwRegex)?.some((m: string) => m !== kw.toUpperCase()))) {
                    code = code.replace(kwRegex, kw.toUpperCase());
                    fixes.push(`⚙️ Đưa từ khóa hàm <b>${kw}</b> về dạng chữ in hoa tiêu chuẩn.`);
                }
            });

            let openCount = (code.match(/\(/g) || []).length;
            let closeCount = (code.match(/\)/g) || []).length;
            if (openCount > closeCount) {
                const missingClose = openCount - closeCount;
                code = code.trim() + ")".repeat(missingClose);
                fixes.push(`🧱 Cân bằng cấu trúc: Tự bổ sung thêm <b>${missingClose} dấu đóng ngoặc đơn )</b> ở cuối biểu thức.`);
            } else if (closeCount > openCount) {
                const missingOpen = closeCount - openCount;
                code = "(".repeat(missingOpen) + code.trim();
                fixes.push(`🧱 Cân bằng cấu trúc: Tự bổ sung thêm <b>${missingOpen} dấu mở ngoặc đơn (</b> ở đầu biểu thức.`);
            }

            code = beautifyExpression(code);
            textarea.value = code;

            textarea.scrollTop = 0;
            gutter.scrollTop = 0;

            checkFilterBracketsHighlight();

            this.advancedFilterScript = code.trim();
            // ĐỒNG BỘ: Chỉ truyền script sang renderer nếu cờ hoạt động đang bật là true
            this.renderer.advancedFilterScript = this.isAdvancedFilterActive ? this.advancedFilterScript : "";
            this.renderer.evaluateAdvancedFilter = this.compileAdvancedFilter(this.advancedFilterScript);

            this.persistInternalState(); // 🌟 GHI NHỚ LẠI LẬP TỨC XUỐNG CƠ SỞ DỮ LIỆU POWER BI
            this.updateAdvancedFilterButtonUI(); // Đồng bộ lại dải gạt ngoài rìa
            this.updateTreeAndRender();

            if (fixes.length > 0) {
                logPanel.style.display = "block";
                logPanel.innerHTML = `<b style="color:#0f766e; font-size:9pt; display:block; margin-bottom:4px;">⚡ Biểu thức đã được tự động sửa đổi và chuẩn hóa lề thành công:</b>` +
                    fixes.map((f: string) => `<div style="margin-left:4px; margin-bottom:2px;">• ${f}</div>`).join("");
                btnSave.textContent = "Applied with Smart Fixes! ⚡";
                btnSave.style.backgroundColor = "#0d9488";
            } else {
                btnSave.textContent = "Applied & Beautifully Formatted! ✓";
                btnSave.style.backgroundColor = "#15803d";
            }

            setTimeout(() => {
                btnSave.textContent = "Apply Filter ⚡";
                btnSave.style.backgroundColor = "#0d9488";
            }, 2000);
        };
        footer.appendChild(btnSave);

        const btnClose = document.createElement("button");
        btnClose.className = "pm-btn"; btnClose.textContent = "Close Workspace";
        btnClose.onclick = () => this.closeAllPopups();
        footer.appendChild(btnClose);
        popup.appendChild(footer);

        // 🌟 NÂNG CẤP DỊCH CHUYỂN CON RESIZER SANG BIÊN GÓC TRÁI DƯỚI (BOTTOM-LEFT) ĐÚNG YÊU CẦU
        const leftResizer = document.createElement("div");
        leftResizer.style.cssText = "position: absolute; left: 0; bottom: 0; width: 14px; height: 14px; cursor: sw-resize; z-index: 10005; background: linear-gradient(135deg, #94a3b8 50%, transparent 50%); border-radius: 0 0 0 4px;";
        popup.appendChild(leftResizer);

        leftResizer.onmousedown = (e: MouseEvent) => {
            e.preventDefault();
            const startWidth = popup.offsetWidth;
            const startHeight = popup.offsetHeight;
            const startX = e.clientX;
            const startY = e.clientY;
            const startLeft = popup.offsetLeft;

            const onMouseMove = (moveEvent: MouseEvent) => {
                const deltaX = startX - moveEvent.clientX;
                const deltaY = moveEvent.clientY - startY;

                const newWidth = Math.max(500, startWidth + deltaX);
                const newHeight = Math.max(350, startHeight + deltaY);

                popup.style.width = newWidth + "px";
                popup.style.height = newHeight + "px";
                popup.style.left = (startLeft - deltaX) + "px";
            };

            const onMouseUp = () => {
                document.removeEventListener("mousemove", onMouseMove);
                document.removeEventListener("mouseup", onMouseUp);
            };

            document.addEventListener("mousemove", onMouseMove);
            document.addEventListener("mouseup", onMouseUp);
        };

        this.makeDraggable(popup, header);
    }

    private toggleVirtualMeasuresPopup(): void {
        this.sortPopup.classList.add("pm-hidden");
        this.checkFixPopup.classList.add("pm-hidden");
        this.jsonWorkspacePopup.classList.add("pm-hidden");
        this.advancedFilterPopup.classList.add("pm-hidden");

        const isHidden = this.virtualMeasuresPopup.classList.toggle("pm-hidden");
        if (!isHidden) {
            this.backdrop.classList.remove("pm-hidden");
            this.renderVirtualMeasuresPopupContent();
            if (this.host && this.host.switchFocusModeState) {
                this.host.switchFocusModeState(true);
            }
        } else {
            this.closeAllPopups();
        }
    }

    private renderVirtualMeasuresPopupContent(): void {
        const popup = this.virtualMeasuresPopup;
        while (popup.firstChild) popup.removeChild(popup.firstChild);

        const activeMeasures: string[] = (this.lastMatrix?.valueSources || []).map(src => src ? src.displayName : "Measure");

        // Format Allman cao cấp phân cấp khối ngoặc
        const allmanFormat = (obj: any, indentLevel: number = 0): string => {
            const spaces = "    ".repeat(indentLevel);
            const nextSpaces = "    ".repeat(indentLevel + 1);
            if (typeof obj !== "object" || obj === null) return JSON.stringify(obj);
            if (Array.isArray(obj)) {
                if (obj.length === 0) return "[]";
                return "[\n" + obj.map(item => nextSpaces + allmanFormat(item, indentLevel + 1)).join(",\n") + "\n" + spaces + "]";
            }
            const keys = Object.keys(obj);
            if (keys.length === 0) return "{}";
            return "{\n" + keys.map(key => {
                const val = obj[key];
                if (typeof val === "object" && val !== null) {
                    return `"${key}":\n${nextSpaces}${allmanFormat(val, indentLevel + 1)}`;
                }
                return `"${key}": ${JSON.stringify(val)}`;
            }).map(p => nextSpaces + p).join(",\n") + "\n" + spaces + "}";
        };

        // Trích bóc duy nhất nút "virtualMeasures" từ dữ liệu cấu hình chung của Pane
        const currentVirtualObj = this.parsedJsonConfig?.virtualMeasures || {
            "Tỷ lệ Lợi Nhuận Biên": {
                "formula": "[Tổng Lợi Nhuận] / [Tổng Doanh Thu]"
            }
        };
        let initialValue = allmanFormat(currentVirtualObj, 0);

        const header = document.createElement("div");
        header.className = "pm-popup-header";
        header.style.cssText = "display: flex; align-items: center; justify-content: space-between; padding: 12px; border-bottom: 1px solid #cbd5e1; cursor: move;";
        header.innerHTML = `<span>🧮 Runtime Virtual Measures Canvas</span>`;
        popup.appendChild(header);

        const body = document.createElement("div");
        body.style.cssText = "display: flex; flex: 1; overflow: hidden; padding: 12px; gap: 16px; position: relative;";
        popup.appendChild(body);

        // Biên trái: Khung tài liệu chỉ dẫn
        const guidePanel = document.createElement("div");
        guidePanel.style.cssText = "flex: 3.8; display: flex; flex-direction: column; background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 4px; padding: 12px; overflow-y: auto; font-family: 'Segoe UI', system-ui; font-size: 9pt; color: #334155; line-height: 1.5; text-align: left; user-select: text !important; -webkit-user-select: text !important;";

        let measuresBadges = activeMeasures.map(m => `<span style="font-family:monospace; color:#ea580c; font-weight:700; background:#fff7ed; padding:2px 5px; border-radius:3px; border:1px solid #ffedd5; display:inline-block; margin:2px;">[${m}]</span>`).join("");

        guidePanel.innerHTML = `
            <div style="margin-bottom: 12px;">
                <b style="font-size:9.5pt; color:#0f172a;">📋 Measures gốc khả dụng làm đối số:</b><br/>
                <div style="margin-top: 6px; max-height: 130px; overflow-y: auto; background:#ffffff; border:1px solid #e2e8f0; padding:6px; border-radius:4px;">
                    ${measuresBadges || "<i style='color:#94a3b8;'>Không tìm thấy measure gốc</i>"}
                </div>
            </div>
            <div style="font-weight: 700; font-size: 9.5pt; color: #0f172a; margin-top: 4px; margin-bottom: 4px; border-bottom: 1px solid #e2e8f0; padding-bottom: 4px;">📖 Quy tắc cấu trúc mẫu:</div>
            <div style="font-size:8.5pt; color:#475569; margin-bottom:6px;">Khai báo tên Measure ảo mong muốn tạo, gán từ khóa <code style="font-family:monospace; font-weight:700; color:#ea580c;">"formula"</code> kèm công thức tính toán toán học bao bọc tên trường bởi dấu ngoặc vuông:</div>
            <div style="position: relative; margin-bottom: 4px; text-align: left;">
                <pre style="background: #ffffff; border-left: 4px solid #ea580c; padding: 8px; padding-right: 32px; border-radius: 4px; font-size: 8.5pt; font-family: Consolas, monospace; color: #1e293b; box-shadow: 0 1px 2px rgba(0,0,0,0.05); line-height: 1.45;">{\n    "A chia B nhân 100":\n    {\n        "formula": "[Biến A] / [Biến B] * 100"\n    }\n}</pre>
                <button class="pm-workspace-copy-btn" style="position: absolute; top: 4px; right: 4px; background: #ffffff; border: 1px solid #cbd5e1; border-radius: 3px; cursor: pointer; padding: 2px 4px; font-size: 8.5pt; display: flex; align-items: center; justify-content: center; box-shadow: 0 1px 2px rgba(0,0,0,0.05); z-index:10;" title="Copy cấu hình mẫu">📋</button>
            </div>
            <div style="font-size:8pt; color:#64748b; margin-top:10px; line-height:1.4;">💡 <b>Mẹo nâng cao:</b> Sau khi tạo xong tại đây, bạn có thể sang tab <i>Style JSON Workspace</i> để cấu hình màu chữ, màu nền, hay số lượng chữ số thập phân cho chính tên Measure ảo này!</div>
        `;
        body.appendChild(guidePanel);

        // Logic thực thi sao chép cho nút copy mẫu của Virtual Measures
        guidePanel.querySelectorAll(".pm-workspace-copy-btn").forEach((btn: any) => {
            btn.onclick = (e: MouseEvent) => {
                e.stopPropagation();
                const container = btn.parentElement;
                const preElement = container ? container.querySelector("pre") : null;
                if (preElement) {
                    const codeText = preElement.textContent || "";
                    const triggerSuccessState = () => {
                        btn.textContent = "✓";
                        btn.style.borderColor = "#16a34a";
                        btn.style.color = "#16a34a";
                        btn.style.backgroundColor = "#f0fdf4";
                        setTimeout(() => {
                            btn.textContent = "📋";
                            btn.style.borderColor = "#cbd5e1";
                            btn.style.color = "";
                            btn.style.backgroundColor = "#ffffff";
                        }, 1200);
                    };
                    try {
                        const tempTextArea = document.createElement("textarea");
                        tempTextArea.value = codeText;
                        tempTextArea.style.position = "fixed"; tempTextArea.style.opacity = "0";
                        document.body.appendChild(tempTextArea);
                        tempTextArea.focus(); tempTextArea.select();
                        const isSuccessful = document.execCommand("copy");
                        document.body.removeChild(tempTextArea);
                        if (isSuccessful) { triggerSuccessState(); return; }
                    } catch (err) { }
                    if (navigator.clipboard && navigator.clipboard.writeText) {
                        navigator.clipboard.writeText(codeText).then(() => { triggerSuccessState(); }).catch(() => { });
                    }
                }
            };
        });

        // Biên phải: Vùng soạn thảo
        const editorSection = document.createElement("div");
        editorSection.style.cssText = "flex: 6.2; display: flex; flex-direction: column; gap: 8px;";

        // Thanh công cụ tìm kiếm nội bộ tích hợp
        const searchContainer = document.createElement("div");
        searchContainer.style.cssText = "display: flex; gap: 6px; align-items: center; width: 100%; position: relative;";

        const searchInp = document.createElement("input");
        searchInp.type = "text"; searchInp.placeholder = "🔍 Find text, formula rules or measure names...";
        searchInp.style.cssText = "flex: 1; padding: 5px 10px; font-size: 9.5pt; border: 1px solid #cbd5e1; border-radius: 4px; outline: none; box-sizing: border-box;";
        searchContainer.appendChild(searchInp);

        const searchHintBox = document.createElement("div");
        searchHintBox.style.cssText = "position: absolute; display: none; width: 100%; max-height: 140px; background: #ffffff; border: 1px solid #cbd5e1; box-shadow: 0 4px 12px rgba(0,0,0,0.15); border-radius: 4px; overflow-y: auto; z-index: 10000; font-family: Consolas, monospace; font-size: 9pt; top: 32px; left: 0;";
        searchContainer.appendChild(searchHintBox);
        editorSection.appendChild(searchContainer);

        const editorWrapper = document.createElement("div");
        editorWrapper.style.cssText = "flex: 1; display: flex; border: 1px solid #cbd5e1; border-radius: 4px; overflow: hidden; background: #ffffff; position: relative;";

        const gutter = document.createElement("div");
        gutter.style.cssText = "width: 45px; background: #f1f5f9; color: #94a3b8; text-align: right; padding: 12px 8px; font-family: Consolas, Monaco, monospace; font-size: 10pt; line-height: 20px; user-select: none; border-right: 1px solid #cbd5e1; overflow: hidden; box-sizing: border-box;";

        const textarea = document.createElement("textarea");
        textarea.style.cssText = "flex: 1; border: none; outline: none; padding: 12px; resize: none; font-family: Consolas, Monaco, monospace; font-size: 10pt; line-height: 20px; white-space: pre; overflow-x: auto; background: #ffffff; color: #0f172a; margin: 0; position: relative; z-index: 2;";
        textarea.value = initialValue;

        // Kích hoạt Indentation Guides vạch dọc hướng dòng thụt lề mảnh nhạt
        textarea.style.setProperty("background-image", "linear-gradient(to right, rgba(148, 163, 184, 0.12) 1px, transparent 1px)", "important");
        textarea.style.setProperty("background-size", "4ch 100%", "important");
        textarea.style.setProperty("background-position", "12px 0", "important");
        textarea.style.setProperty("background-repeat", "repeat-x", "important");

        editorWrapper.appendChild(gutter);
        editorWrapper.appendChild(textarea);
        editorSection.appendChild(editorWrapper);

        const logPanel = document.createElement("div");
        logPanel.style.cssText = "padding: 8px 12px; background: #fef2f2; border: 1px solid #fca5a5; border-radius: 6px; color: #991b1b; font-size: 8.5pt; text-align: left; max-height: 80px; overflow-y: auto; display: none; line-height: 1.4; font-family: system-ui, sans-serif;";
        editorSection.appendChild(logPanel);
        body.appendChild(editorSection);

        const filterHintBox = document.createElement("div");
        filterHintBox.style.cssText = "position: absolute; display: none; width: 280px; max-height: 160px; background: #ffffff; border: 1px solid #94a3b8; box-shadow: 0 4px 12px rgba(0,0,0,0.15); border-radius: 4px; overflow-y: auto; z-index: 9999; font-family: Consolas, Monaco, monospace; font-size: 9.5pt;";
        body.appendChild(filterHintBox);

        let activeFilterHintIdx = 0;
        let currentFilterMatches: string[] = [];
        const hideFilterHintBox = () => { filterHintBox.style.display = "none"; currentFilterMatches = []; };

        const updateLineNumbers = (searchQuery?: string) => {
            const lines = textarea.value.split("\n");
            gutter.innerHTML = "";
            lines.forEach((lineText, idx) => {
                const div = document.createElement("div");
                div.style.cssText = "height: 20px; line-height: 20px; width: 100%; display: block; text-align: right; font-size: 9.5pt; box-sizing: border-box; padding-right: 2px; border-left: 4px solid transparent; transition: all 0.05s;";
                div.textContent = (idx + 1).toString();

                if (searchQuery && searchQuery.trim().length > 0 && lineText.toLowerCase().includes(searchQuery.toLowerCase())) {
                    div.style.setProperty("background-color", "#fef08a", "important");
                    div.style.setProperty("color", "#854d0e", "important");
                    div.style.setProperty("font-weight", "700", "important");
                    div.style.setProperty("border-left", "4px solid #eab308", "important");
                } else {
                    div.style.color = "#94a3b8";
                }
                gutter.appendChild(div);
            });
        };
        textarea.onscroll = () => gutter.scrollTop = textarea.scrollTop;

        // Logic Autocomplete tra cứu thông minh khi gõ ký tự
        textarea.oninput = () => {
            updateLineNumbers(searchInp.value);

            const cursor = textarea.selectionStart;
            const text = textarea.value;

            let startIdx = cursor - 1;
            while (startIdx >= 0 && /[a-zA-Z0-9_\u00A0-\uFFFF]/.test(text[startIdx])) startIdx--;
            startIdx++;
            const currentWord = text.substring(startIdx, cursor).trim();

            currentFilterMatches = [];
            if (currentWord.length > 0) {
                if ("formula".startsWith(currentWord.toLowerCase()) && "formula" !== currentWord.toLowerCase()) {
                    currentFilterMatches.push("formula");
                }
                activeMeasures.forEach(m => {
                    if (m.toLowerCase().includes(currentWord.toLowerCase()) && m !== currentWord) {
                        currentFilterMatches.push(m);
                    }
                });
            }

            if (currentFilterMatches.length > 0) {
                filterHintBox.innerHTML = ""; activeFilterHintIdx = 0;
                currentFilterMatches.forEach((match, idx) => {
                    const row = document.createElement("div");
                    row.style.cssText = "padding: 5px 10px; cursor: pointer; color: #1e293b; text-align: left; border-bottom: 1px dashed #f1f5f9;";
                    if (idx === 0) row.style.cssText += "background: #eff6ff; font-weight:600;";

                    const isKeyword = match === "formula";
                    row.innerHTML = `<span style="color:${isKeyword ? '#7c3aed' : '#ea580c'}; font-weight:700; margin-right:6px;">${isKeyword ? '[K]' : '[M]'}</span>${match}`;
                    row.onclick = (e) => {
                        e.stopPropagation();
                        insertHintAtCursor(match, currentWord);
                    };
                    filterHintBox.appendChild(row);
                });
                filterHintBox.style.display = "block";
                filterHintBox.style.left = "380px"; filterHintBox.style.bottom = "60px";
            } else {
                hideFilterHintBox();
            }
        };

        const insertHintAtCursor = (completedText: string, typedWord: string) => {
            const cursor = textarea.selectionStart;
            const text = textarea.value;
            let start = cursor - typedWord.length;

            const isKeyword = completedText === "formula";
            const insertedString = isKeyword ? `"${completedText}"` : `[${completedText}]`;

            textarea.value = text.substring(0, start) + insertedString + text.substring(cursor);
            textarea.focus();
            const newPos = start + insertedString.length;
            textarea.setSelectionRange(newPos, newPos);
            hideFilterHintBox();
            updateLineNumbers(searchInp.value);
        };

        textarea.onkeydown = (e: KeyboardEvent) => {
            if (filterHintBox.style.display === "block" && currentFilterMatches.length > 0) {
                const rows = filterHintBox.children;
                if (e.key === "ArrowDown") {
                    e.preventDefault(); (rows[activeFilterHintIdx] as HTMLElement).style.background = "";
                    activeFilterHintIdx = (activeFilterHintIdx + 1) % currentFilterMatches.length;
                    (rows[activeFilterHintIdx] as HTMLElement).style.background = "#eff6ff"; rows[activeFilterHintIdx].scrollIntoView({ block: "nearest" });
                } else if (e.key === "ArrowUp") {
                    e.preventDefault(); (rows[activeFilterHintIdx] as HTMLElement).style.background = "";
                    activeFilterHintIdx = (activeFilterHintIdx - 1 + currentFilterMatches.length) % currentFilterMatches.length;
                    (rows[activeFilterHintIdx] as HTMLElement).style.background = "#eff6ff"; rows[activeFilterHintIdx].scrollIntoView({ block: "nearest" });
                } else if (e.key === "Enter" || e.key === "Tab") {
                    e.preventDefault();

                    // VÁ BUG CHÍ MẠNG: Đo đạc chính xác độ dài thực tế của cụm từ đang gõ dở để cắt chuỗi thay thế chuẩn xác
                    const cursor = textarea.selectionStart;
                    let startIdx = cursor - 1;
                    while (startIdx >= 0 && /[a-zA-Z0-9_\u00A0-\uFFFF]/.test(textarea.value[startIdx])) startIdx--;
                    startIdx++;
                    const typed = textarea.value.substring(startIdx, cursor).trim();

                    insertHintAtCursor(currentFilterMatches[activeFilterHintIdx], typed);
                } else if (e.key === "Escape") {
                    hideFilterHintBox();
                }
            }
        };

        // Tìm kiếm và highlight mốc dòng tức thì của ô Search
        searchInp.oninput = () => {
            const query = searchInp.value.trim();
            updateLineNumbers(query);

            if (query.length > 0) {
                searchHintBox.innerHTML = "";
                const allTerms = ["formula", ...activeMeasures];
                let currentSearchMatches = allTerms.filter(t => t.toLowerCase().includes(query.toLowerCase()) && t.toLowerCase() !== query.toLowerCase());

                if (currentSearchMatches.length > 0) {
                    currentSearchMatches.forEach((term, idx) => {
                        const row = document.createElement("div");
                        row.style.cssText = "padding: 5px 10px; cursor: pointer; color: #334155; border-bottom: 1px dashed #f1f5f9; text-align: left;";
                        if (idx === 0) row.style.cssText += "background: #eff6ff; font-weight: 600;";
                        row.innerHTML = term;
                        row.onclick = (e) => {
                            e.stopPropagation();
                            searchInp.value = term;
                            searchHintBox.style.display = "none";
                            updateLineNumbers(term);
                        };
                        searchHintBox.appendChild(row);
                    });
                    searchHintBox.style.display = "block";
                } else {
                    searchHintBox.style.display = "none";
                }
            } else {
                searchHintBox.style.display = "none";
            }
        };

        document.addEventListener("click", () => { searchHintBox.style.display = "none"; });
        searchInp.onclick = (e) => e.stopPropagation();

        setTimeout(() => updateLineNumbers(), 50);

        const footer = document.createElement("div");
        footer.className = "pm-popup-footer";

        const btnSave = document.createElement("button");
        btnSave.className = "pm-btn";
        btnSave.style.backgroundColor = "#ea580c";
        btnSave.style.color = "#ffffff";
        btnSave.style.borderColor = "#ea580c";
        btnSave.style.fontWeight = "600";
        btnSave.textContent = "Save Measures 💾";

        btnSave.onclick = () => {
            logPanel.style.display = "none";
            logPanel.innerHTML = "";
            const autofixWarnings: string[] = [];

            let textVal = textarea.value.trim();
            let rawText = textVal;

            // 🚨 KEYWORD FIXER ENGINE: Tự động phát hiện và sửa các biến thể gõ lỗi của từ khóa cấu hình "formula"
            const originalKeysText = rawText;
            rawText = rawText.replace(/"(formu|formul|formular|fomula|form|furmula)"\s*:/gi, '"formula":');
            if (rawText !== originalKeysText) {
                autofixWarnings.push(`⚙️ Tự động sửa lỗi chính tả từ khóa: Đổi trường cấu hình về tên chuẩn <b>"formula"</b>.`);
            }

            // 🚨 ENGINE BIẾN ĐỔI THÔNG MINH: Tự động sửa lỗi bất đối xứng dấu nháy và bù ngoặc vuông [] cho đối số dựa trên Live Metadata

            // 🚨 LOCAL FUZZY ENGINE: Thuật toán so sánh khoảng cách ký tự thông minh bảo vệ biên dữ liệu
            const getClosestMeasureFuzzy = (input: string, validList: string[], maxDistance: number = 3): string | null => {
                const cleanInput = input.replace(/\s+/g, "").toLowerCase();
                let bestMatch: string | null = null;
                let minDistance = Infinity;
                for (const valid of validList) {
                    const cleanValid = valid.replace(/\s+/g, "").toLowerCase();
                    if (cleanInput === cleanValid) return valid;
                    const a = cleanInput, b = cleanValid;
                    const matrix = Array.from({ length: a.length + 1 }, (_, i) => [i]);
                    for (let j = 0; j <= b.length; j++) matrix[0][j] = j;
                    for (let i = 1; i <= a.length; i++) {
                        for (let j = 1; j <= b.length; j++) {
                            matrix[i][j] = b[j - 1] === a[i - 1] ? matrix[i - 1][j - 1] : Math.min(matrix[i - 1][j - 1] + 1, matrix[i][j - 1] + 1, matrix[i - 1][j] + 1);
                        }
                    }
                    const dist = matrix[a.length][b.length];
                    if (dist < minDistance) { minDistance = dist; bestMatch = valid; }
                }
                return minDistance <= maxDistance ? bestMatch : null;
            };

            // 🧠 TOKENIZED AUTO-FIX ENGINE: Tách phân đoạn công thức theo toán tử toán học để tự sửa lỗi chính tả từng biến
            const originalFormulaText = rawText;
            rawText = rawText.replace(/"formula"\s*:\s*([^,}\n\r]+)/gi, (match, val) => {
                let cleanVal = val.trim();

                // Tước bỏ sạch sẽ các dấu nháy lỗi, gạch chéo bọc sai quy cách ở hai đầu rìa công thức
                let rawExpr = cleanVal.replace(/^[\s\\"']+|[\s\\"']+$/g, "").replace(/\\"/g, "").trim();

                // Tách chuỗi biểu thức theo các toán tử toán học phổ biến (+, -, *, /, (, )) để định vị phân đoạn cấu trúc biến
                // Tách chuỗi biểu thức theo các toán tử toán học phổ biến (+, -, *, /, (, )) để định vị phân đoạn cấu trúc biến
                let tokens = rawExpr.split(/([+\-*/()])/);
                let correctedTokens = tokens.map((token: string, idx: number) => {
                    // Nếu là toán tử (vị trí index lẻ), giữ nguyên vẹn
                    if (idx % 2 !== 0) return token;

                    let trimmedToken = token.trim();
                    if (trimmedToken === "" || !isNaN(Number(trimmedToken))) return token;

                    // Loại bỏ lớp ngoặc vuông bị gõ lỗi/thiếu sót để lấy phần lõi tên biến thô
                    let cleanVarName = trimmedToken.replace(/^\[|\]$/g, "").trim();
                    if (cleanVarName === "") return token;

                    // Nếu đã trùng khớp 100% với một measure hiện hành, bọc chuẩn ngoặc vuông và cho qua
                    if (activeMeasures.includes(cleanVarName)) {
                        return `[${cleanVarName}]`;
                    }

                    // Kích hoạt nhận diện sai sót chính tả bằng thuật toán Fuzzy Match
                    const closestMeasure = getClosestMeasureFuzzy(cleanVarName, activeMeasures, 4);
                    if (closestMeasure) {
                        autofixWarnings.push(`⚙️ Tự động nhận diện và sửa lỗi biến gõ sai: <b>"${cleanVarName}"</b> &rarr; <b>[${closestMeasure}]</b>`);
                        return `[${closestMeasure}]`;
                    }

                    // Trả về mặc định nếu không khớp mẫu nào gần nhất
                    return trimmedToken.startsWith('[') || trimmedToken.endsWith(']') ? `[${cleanVarName}]` : cleanVarName;
                });

                return `"formula": "${correctedTokens.join("")}"`;
            });

            if (rawText !== originalFormulaText) {
                autofixWarnings.push(`🧮 Đồng bộ chuỗi công thức: Vá nháy kép lỗi và tự động phân tách sửa đổi chính tả cho từng biến số.`);
            }

            // 3. Sửa lỗi phím/key thiếu nháy kép
            rawText = rawText.replace(/(^|[{,]\s*)([a-zA-Z0-9_*]+)\s*:/g, (match, p1, p2) => {
                if (/^\d+$/.test(p2) || p2.startsWith('"')) return match;
                autofixWarnings.push(`🧱 Sửa lỗi tên trường thiếu dấu nháy kép: <b>${p2}</b> &rarr; <b>"${p2}"</b>`);
                return p1 + '"' + p2 + '":';
            });

            // 4. Tự động sửa lỗi khuyết cấu trúc dấu mở ngoặc nhọn {
            const doubleKeyColonRegex = /("([^"\\]|\\.)*")\s*:\s*(?!\{)([\s\r\n]*"([^"\\]|\\.)*"\s*:)/g;
            while (doubleKeyColonRegex.test(rawText)) {
                rawText = rawText.replace(doubleKeyColonRegex, (match, p1, p2, p3) => {
                    autofixWarnings.push(`🧱 Chèn dấu mở ngoặc nhọn <b>{</b> phân cấp tiêu chí bị khuyết.`);
                    return p1 + ": {" + p3;
                });
            }

            // 5. Khôi phục cân bằng các dấu đóng ngoặc vuông / ngoặc nhọn
            let sanitizedText = "";
            let containerStack: string[] = [];
            let isInsideString = false;
            let charIndex = 0;

            while (charIndex < rawText.length) {
                let char = rawText[charIndex];
                if (char === '"' && rawText[charIndex - 1] !== '\\') {
                    isInsideString = !isInsideString;
                    sanitizedText += char;
                    charIndex++;
                    continue;
                }
                if (isInsideString) {
                    sanitizedText += char;
                    charIndex++;
                    continue;
                }

                if (char === '{') {
                    containerStack.push('{');
                    sanitizedText += char;
                } else if (char === '[') {
                    containerStack.push('[');
                    sanitizedText += char;
                } else if (char === '}') {
                    if (containerStack.length > 0) {
                        let topElement = containerStack[containerStack.length - 1];
                        if (topElement === '{') {
                            containerStack.pop();
                            sanitizedText += char;
                        } else if (topElement === '[') {
                            sanitizedText += ']';
                            containerStack.pop();
                            charIndex--;
                            autofixWarnings.push(`🧱 Bổ sung dấu đóng ngoặc vuông <b>]</b> bị khuyết.`);
                        }
                    }
                } else if (char === ']') {
                    if (containerStack.length > 0) {
                        let topElement = containerStack[containerStack.length - 1];
                        if (topElement === '[') {
                            containerStack.pop();
                            sanitizedText += char;
                        } else if (topElement === '{') {
                            sanitizedText += '}';
                            containerStack.pop(); charIndex--;
                            autofixWarnings.push(`🧱 Bổ sung dấu đóng ngoặc nhọn <b>}</b> bị khuyết.`);
                        }
                    }
                } else {
                    sanitizedText += char;
                }
                charIndex++;
            }

            while (containerStack.length > 0) {
                let remaining = containerStack.pop();
                if (remaining === '{') { sanitizedText += "\n}"; autofixWarnings.push(`🧱 Bổ sung dấu đóng nhọn <b>}</b> khuyết ở cuối biểu thức.`); }
                else if (remaining === '[') { sanitizedText += "\n]"; autofixWarnings.push(`🧱 Bổ sung dấu đóng vuông <b>]</b> khuyết ở cuối mảng.`); }
            }

            sanitizedText = sanitizedText.replace(/([}\]"'\d]|true|false|null)\s*[\r\n]+\s*"/g, "$1,\n\"");
            sanitizedText = sanitizedText.replace(/,\s*([}\]])/g, "$1");

            try {
                let parsedVirtual = JSON.parse(sanitizedText);

                // Đồng bộ làm đẹp code bằng Allman Format lên Textarea
                const beautifiedJson = allmanFormat(parsedVirtual, 0);
                textarea.value = beautifiedJson;

                // Hòa trộn cục bộ, bảo lưu dữ liệu Style cũ đang lưu trên Formatting Pane
                let masterJsonStr = this.formattingSettings.advancedFormatting?.jsonConfig?.value || "{}";
                let masterObj: any = {};
                try {
                    masterObj = JSON.parse(masterJsonStr);
                } catch (e) { }

                masterObj.virtualMeasures = parsedVirtual;
                const fullBeautifiedJson = allmanFormat(masterObj, 0);

                // 🌐 ĐỒNG BỘ INTERNAL STATE: Sử dụng cơ chế ép kiểu động để trích xuất measureOrder từ Power BI State Store
                let currentOrderStr = "";
                const dynamicSettings = this.formattingSettings as any;

                if (dynamicSettings && dynamicSettings.internalState && dynamicSettings.internalState.measureOrder) {
                    currentOrderStr = dynamicSettings.internalState.measureOrder.value || "";
                } else {
                    // Luồng dự phòng: Đọc trực tiếp từ Live Metadata Objects của Power BI nếu Model chưa cập nhật kịp
                    const selfAny = this as any;
                    const liveDataView = selfAny.currentDataView || (selfAny.dataView ? selfAny.dataView : null);
                    if (liveDataView && liveDataView.metadata && liveDataView.metadata.objects && liveDataView.metadata.objects.internalState) {
                        const mo = liveDataView.metadata.objects.internalState.measureOrder;
                        currentOrderStr = typeof mo === "object" && mo !== null ? (mo.value || "") : (mo || "");
                    }
                }

                let currentOrder: string[] = [];
                if (currentOrderStr && currentOrderStr.trim().startsWith("[")) {
                    try { currentOrder = JSON.parse(currentOrderStr); } catch (e) { }
                }
                if (!Array.isArray(currentOrder)) {
                    currentOrder = currentOrderStr ? currentOrderStr.split(",").map((s: string) => s.trim()).filter(Boolean) : [];
                }

                const newVirtualNames = Object.keys(parsedVirtual);

                // Đăng ký bổ sung các Measure ảo mới tạo vào cuối danh sách hiển thị nếu chưa tồn tại
                newVirtualNames.forEach((name: string) => {
                    if (!currentOrder.includes(name)) {
                        currentOrder.push(name);
                    }
                });

                // Tự động dọn dẹp các Measure ảo cũ đã bị người dùng xóa khỏi khung cấu hình
                currentOrder = currentOrder.filter((name: string) => {
                    if (activeMeasures.includes(name)) return true; // Giữ lại measure gốc từ Power BI
                    if (newVirtualNames.includes(name)) return true; // Giữ lại measure ảo đang hoạt động
                    return false;
                });

                const updatedOrderStr = JSON.stringify(currentOrder);

                // Thực thi ghi nhận đồng thời cả 2 Object thuộc tính qua Power BI Host API
                // Thực thi ghi nhận đồng thời cả 2 Object thuộc tính qua Power BI Host API
                this.isSyncingFromJson = true;
                this.host.persistProperties({
                    merge: [
                        {
                            objectName: "advancedFormatting",
                            properties: {
                                jsonConfig: fullBeautifiedJson,
                                styleTemplate: "Custom" // Đẩy dropdown về Custom khi sinh thêm hoặc sửa đổi measure ảo
                            },
                            selector: null as any
                        },
                        {
                            objectName: "internalState",
                            properties: { measureOrder: updatedOrderStr },
                            selector: null as any
                        }
                    ]
                });

                // 🔄 TÍNH NĂNG SẴN CÓ CỦA POWER BI HOST: Ép buộc Host làm mới luồng dữ liệu (Data View) và gọi hàm update() ngay lập tức
                if (this.host && typeof this.host.refreshHostData === "function") {
                    this.host.refreshHostData();
                }

                if (autofixWarnings.length > 0) {
                    logPanel.style.display = "block";
                    logPanel.style.background = "#fffbeb";
                    logPanel.style.border = "1px solid #fef3c7";
                    logPanel.style.color = "#b45309";
                    logPanel.innerHTML = `<b style="color:#9a3412; font-size:9pt; display:block; margin-bottom:4px;">⚡ Hệ thống đã tự động sửa lỗi và áp dụng công thức thành công:</b>` +
                        autofixWarnings.map(w => `<div style="margin-left:4px; margin-bottom:2px;">• ${w}</div>`).join("");
                    btnSave.textContent = "Applied with Auto-Fixes! ⚡";
                    btnSave.style.backgroundColor = "#d97706";
                    btnSave.style.borderColor = "#d97706";
                } else {
                    btnSave.textContent = "Applied Successfully! ✓";
                    btnSave.style.backgroundColor = "#16a34a";
                    btnSave.style.borderColor = "#16a34a";
                }

                setTimeout(() => {
                    btnSave.textContent = "Save Measures 💾";
                    btnSave.style.backgroundColor = "#ea580c";
                    btnSave.style.borderColor = "#ea580c";
                }, 2000);

                updateLineNumbers();

            } catch (err) {
                btnSave.textContent = "❌ Syntax Error!";
                btnSave.style.backgroundColor = "#dc2626";
                btnSave.style.borderColor = "#dc2626";

                logPanel.style.display = "block";
                logPanel.style.background = "#fef2f2";
                logPanel.style.border = "1px solid #fca5a5";
                logPanel.style.color = "#991b1b";
                logPanel.innerHTML = `<b>Lỗi cấu trúc khối JSON:</b> Gãy liên kết ngữ cảnh do viết sai quy cách nghiêm trọng không thể tự sửa.`;

                setTimeout(() => {
                    btnSave.textContent = "Save Measures 💾";
                    btnSave.style.backgroundColor = "#ea580c";
                    btnSave.style.borderColor = "#ea580c";
                }, 3000);
            }
        };
        footer.appendChild(btnSave);

        const btnClose = document.createElement("button");
        btnClose.className = "pm-btn"; btnClose.textContent = "Close";
        btnClose.onclick = () => this.closeAllPopups();
        footer.appendChild(btnClose);
        popup.appendChild(footer);

        // Kéo giãn Popup biên trái dưới (Bottom-Left Resizer)
        const leftResizer = document.createElement("div");
        leftResizer.style.cssText = "position: absolute; left: 0; bottom: 0; width: 14px; height: 14px; cursor: sw-resize; z-index: 10005; background: linear-gradient(135deg, #94a3b8 50%, transparent 50%); border-radius: 0 0 0 4px;";
        popup.appendChild(leftResizer);

        leftResizer.onmousedown = (e: MouseEvent) => {
            e.preventDefault();
            const startWidth = popup.offsetWidth;
            const startHeight = popup.offsetHeight;
            const startX = e.clientX;
            const startY = e.clientY;
            const startLeft = popup.offsetLeft;

            const onMouseMove = (moveEvent: MouseEvent) => {
                const deltaX = startX - moveEvent.clientX;
                const deltaY = moveEvent.clientY - startY;
                popup.style.width = Math.max(500, startWidth + deltaX) + "px";
                popup.style.height = Math.max(350, startHeight + deltaY) + "px";
                popup.style.left = (startLeft - (startX - moveEvent.clientX)) + "px";
            };
            const onMouseUp = () => {
                document.removeEventListener("mousemove", onMouseMove);
                document.removeEventListener("mouseup", onMouseUp);
            };
            document.addEventListener("mousemove", onMouseMove);
            document.addEventListener("mouseup", onMouseUp);
        };

        this.makeDraggable(popup, header);
    }

    private getTemplateJson(templateName: string): string {
        switch (templateName) {
            // =========================================================================
            // STYLE 1: CLASSIC SLATE (Bản gốc - Thanh lịch cơ bản)
            // =========================================================================
            case "ClassicSlate":
                return `{\n    "measures":\n    {\n        "*":\n        {\n            "alignment": "Right",\n            "textColor": "#2d2d2d",\n            "backgroundColor": "#ffffff",\n            "fontFamily": "Segoe UI",\n            "fontSize": 10,\n            "bold": false,\n            "italic": false,\n            "underline": false,\n            "textWrap": true,\n            "switchValuesToRows": false,\n            "decimalPlaces": 0,\n            "displayUnits": "None"\n        }\n    },\n    "headers":\n    {\n        "*":\n        {\n            "textColor": "#2d2d2d",\n            "backgroundColor": "#f3f6f9",\n            "alignment": "Center",\n            "fontFamily": "Segoe UI",\n            "fontSize": 10,\n            "bold": true,\n            "italic": false,\n            "underline": false,\n            "textWrap": true\n        },\n        "rowHeaders":\n        {\n            "backgroundColor": "#ffffff",\n            "alignment": "Left",\n            "textWrap": true\n        },\n        "columnHeaders":\n        {\n            "alignment": "Center",\n            "bold": true,\n            "textWrap": true\n        },\n        "measureHeaders":\n        {\n            "*":\n            {\n                "bold": true\n            }\n        },\n        "rowCorners":\n        {\n            "alignment": "Left"\n        }\n    },\n    "subtotals":\n    {\n        "*":\n        {\n            "showSubtotal": true,\n            "subtotalLabel": "Total",\n            "position": "Top",\n            "labelStyle":\n            {\n                "alignment": "Left",\n                "textColor": "#2d2d2d",\n                "backgroundColor": "#f3f6f9",\n                "fontFamily": "Segoe UI",\n                "fontSize": 10,\n                "bold": true,\n                "textWrap": true\n            },\n            "valueStyle":\n            {\n                "alignment": "Right",\n                "textColor": "#2d2d2d",\n                "backgroundColor": "#f3f6f9",\n                "fontFamily": "Segoe UI",\n                "fontSize": 10,\n                "bold": true,\n                "italic": false,\n                "textWrap": true,\n                "decimalPlaces": 0,\n                "displayUnits": "None"\n            }\n        }\n    },\n    "grandTotals":\n    {\n        "*":\n        {\n            "showGrandTotal": true,\n            "position": "Bottom",\n            "subtotalLabel": "Grand Total",\n            "labelStyle":\n            {\n                "alignment": "Left",\n                "textColor": "#2d2d2d",\n                "backgroundColor": "#f3f6f9",\n                "fontFamily": "Segoe UI",\n                "fontSize": 11,\n                "bold": true,\n                "italic": false\n            },\n            "valueStyle":\n            {\n                "alignment": "Right",\n                "textColor": "#2d2d2d",\n                "backgroundColor": "#f3f6f9",\n                "fontFamily": "Segoe UI",\n                "fontSize": 11,\n                "bold": true,\n                "italic": false,\n                "decimalPlaces": 0,\n                "displayUnits": "None"\n            }\n        },\n        "rowGrandTotal":\n        {\n            "subtotalLabel": "Grand Total"\n        },\n        "columnGrandTotal":\n        {\n            "position": "Right"\n        }\n    }\n}`;

            // =========================================================================
            // STYLE 2: EXECUTIVE GRAPHITE (Tối giản - Khóa đáy đen chữ trắng)
            // =========================================================================
            case "ExecutiveGraphite":
                return `{\n    "measures":\n    {\n        "*":\n        {\n            "alignment": "Right",\n            "textColor": "#2d2d2d",\n            "backgroundColor": "#ffffff",\n            "fontFamily": "Segoe UI",\n            "fontSize": 10,\n            "bold": false,\n            "italic": false,\n            "underline": false,\n            "textWrap": true,\n            "switchValuesToRows": false,\n            "decimalPlaces": 0,\n            "displayUnits": "None"\n        }\n    },\n    "headers":\n    {\n        "*":\n        {\n            "textColor": "#2d2d2d",\n            "backgroundColor": "#f1f5f9",\n            "alignment": "Center",\n            "fontFamily": "Segoe UI",\n            "fontSize": 10,\n            "bold": true,\n            "italic": false,\n            "underline": false,\n            "textWrap": true\n        },\n        "rowHeaders":\n        {\n            "backgroundColor": "#ffffff",\n            "alignment": "Left",\n            "textWrap": true\n        },\n        "columnHeaders":\n        {\n            "alignment": "Center",\n            "bold": true,\n            "textWrap": true\n        },\n        "measureHeaders":\n        {\n            "*":\n            {\n                "bold": true\n            }\n        },\n        "rowCorners":\n        {\n            "alignment": "Left"\n        }\n    },\n    "subtotals":\n    {\n        "*":\n        {\n            "showSubtotal": true,\n            "subtotalLabel": "Total",\n            "position": "Top",\n            "labelStyle":\n            {\n                "alignment": "Left",\n                "textColor": "#2d2d2d",\n                "backgroundColor": "#f1f5f9",\n                "fontFamily": "Segoe UI",\n                "fontSize": 10,\n                "bold": true,\n                "textWrap": true\n            },\n            "valueStyle":\n            {\n                "alignment": "Right",\n                "textColor": "#2d2d2d",\n                "backgroundColor": "#f1f5f9",\n                "fontFamily": "Segoe UI",\n                "fontSize": 10,\n                "bold": true,\n                "italic": false,\n                "textWrap": true,\n                "decimalPlaces": 0,\n                "displayUnits": "None"\n            }\n        }\n    },\n    "grandTotals":\n    {\n        "*":\n        {\n            "showGrandTotal": true,\n            "position": "Bottom",\n            "subtotalLabel": "Grand Total",\n            "labelStyle":\n            {\n                "alignment": "Left",\n                "textColor": "#ffffff",\n                "backgroundColor": "#0f172a",\n                "fontFamily": "Segoe UI",\n                "fontSize": 11,\n                "bold": true,\n                "italic": false\n            },\n            "valueStyle":\n            {\n                "alignment": "Right",\n                "textColor": "#ffffff",\n                "backgroundColor": "#0f172a",\n                "fontFamily": "Segoe UI",\n                "fontSize": 11,\n                "bold": true,\n                "italic": false,\n                "decimalPlaces": 0,\n                "displayUnits": "None"\n            }\n        },\n        "rowGrandTotal":\n        {\n            "subtotalLabel": "Grand Total"\n        },\n        "columnGrandTotal":\n        {\n            "position": "Right"\n        }\n    }\n}`;

            // =========================================================================
            // STYLE 3: HIGH-CONTRAST CHARCOAL (Trần đáy Đen mực - Dải tổng Xám thạch anh)
            // =========================================================================
            case "CharcoalLedger":
                return `{\n    "measures":\n    {\n        "*":\n        {\n            "alignment": "Right",\n            "textColor": "#000000",\n            "backgroundColor": "#ffffff",\n            "fontFamily": "Segoe UI",\n            "fontSize": 10,\n            "bold": false,\n            "italic": false,\n            "underline": false,\n            "textWrap": true,\n            "switchValuesToRows": false,\n            "decimalPlaces": 0,\n            "displayUnits": "None"\n        }\n    },\n    "headers":\n    {\n        "*":\n        {\n            "textColor": "#ffffff",\n            "backgroundColor": "#0f172a",\n            "alignment": "Center",\n            "fontFamily": "Segoe UI",\n            "fontSize": 10,\n            "bold": true,\n            "italic": false,\n            "underline": false,\n            "textWrap": true\n        },\n        "rowHeaders":\n        {\n            "textColor": "#0f172a",\n            "backgroundColor": "#ffffff",\n            "alignment": "Left",\n            "textWrap": true\n        },\n        "columnHeaders":\n        {\n            "textColor": "#ffffff",\n            "alignment": "Center",\n            "bold": true,\n            "textWrap": true\n        },\n        "measureHeaders":\n        {\n            "*":\n            {\n                "bold": true,\n                "backgroundColor": "#1e293b",\n                "textColor": "#ffffff"\n            }\n        },\n        "rowCorners":\n        {\n            "alignment": "Left"\n        }\n    },\n    "subtotals":\n    {\n        "*":\n        {\n            "showSubtotal": true,\n            "subtotalLabel": "Total",\n            "position": "Top",\n            "labelStyle":\n            {\n                "alignment": "Left",\n                "textColor": "#000000",\n                "backgroundColor": "#cbd5e1",\n                "fontFamily": "Segoe UI",\n                "fontSize": 10,\n                "bold": true,\n                "textWrap": true\n            },\n            "valueStyle":\n            {\n                "alignment": "Right",\n                "textColor": "#000000",\n                "backgroundColor": "#cbd5e1",\n                "fontFamily": "Segoe UI",\n                "fontSize": 10,\n                "bold": true,\n                "italic": false,\n                "textWrap": true,\n                "decimalPlaces": 0,\n                "displayUnits": "None"\n            }\n        }\n    },\n    "grandTotals":\n    {\n        "*":\n        {\n            "showGrandTotal": true,\n            "position": "Bottom",\n            "subtotalLabel": "Grand Total",\n            "labelStyle":\n            {\n                "alignment": "Left",\n                "textColor": "#ffffff",\n                "backgroundColor": "#0f172a",\n                "fontFamily": "Segoe UI",\n                "fontSize": 11,\n                "bold": true,\n                "italic": false\n            },\n            "valueStyle":\n            {\n                "alignment": "Right",\n                "textColor": "#ffffff",\n                "backgroundColor": "#0f172a",\n                "fontFamily": "Segoe UI",\n                "fontSize": 11,\n                "bold": true,\n                "italic": false,\n                "decimalPlaces": 0,\n                "displayUnits": "None"\n            }\n        },\n        "rowGrandTotal":\n        {\n            "subtotalLabel": "Grand Total"\n        },\n        "columnGrandTotal":\n        {\n            "position": "Right"\n        }\n    }\n}`;

            // =========================================================================
            // STYLE 4: COOL STEEL LEDGER (Thép nguội công nghệ - Chữ in nghiêng thanh thanh)
            // =========================================================================
            case "CoolSteel":
                return `{\n    "measures":\n    {\n        "*":\n        {\n            "alignment": "Right",\n            "textColor": "#000000",\n            "backgroundColor": "#ffffff",\n            "fontFamily": "Segoe UI",\n            "fontSize": 10,\n            "bold": false,\n            "italic": false,\n            "underline": false,\n            "textWrap": true,\n            "switchValuesToRows": false,\n            "decimalPlaces": 0,\n            "displayUnits": "None"\n        }\n    },\n    "headers":\n    {\n        "*":\n        {\n            "textColor": "#ffffff",\n            "backgroundColor": "#18181b",\n            "alignment": "Center",\n            "fontFamily": "Segoe UI",\n            "fontSize": 10,\n            "bold": true,\n            "italic": false,\n            "underline": false,\n            "textWrap": true\n        },\n        "rowHeaders":\n        {\n            "textColor": "#18181b",\n            "backgroundColor": "#ffffff",\n            "alignment": "Left",\n            "textWrap": true\n        },\n        "columnHeaders":\n        {\n            "textColor": "#ffffff",\n            "alignment": "Center",\n            "bold": true,\n            "textWrap": true\n        },\n        "measureHeaders":\n        {\n            "*":\n            {\n                "bold": true,\n                "backgroundColor": "#27272a",\n                "textColor": "#ffffff"\n            }\n        },\n        "rowCorners":\n        {\n            "alignment": "Left"\n        }\n    },\n    "subtotals":\n    {\n        "*":\n        {\n            "showSubtotal": true,\n            "subtotalLabel": "Total",\n            "position": "Top",\n            "labelStyle":\n            {\n                "alignment": "Left",\n                "textColor": "#09090b",\n                "backgroundColor": "#e4e4e7",\n                "fontFamily": "Segoe UI",\n                "fontSize": 10,\n                "bold": true,\n                "italic": true,\n                "textWrap": true\n            },\n            "valueStyle":\n            {\n                "alignment": "Right",\n                "textColor": "#09090b",\n                "backgroundColor": "#e4e4e7",\n                "fontFamily": "Segoe UI",\n                "fontSize": 10,\n                "bold": true,\n                "italic": true,\n                "textWrap": true,\n                "decimalPlaces": 0,\n                "displayUnits": "None"\n            }\n        }\n    },\n    "grandTotals":\n    {\n        "*":\n        {\n            "showGrandTotal": true,\n            "position": "Bottom",\n            "subtotalLabel": "Grand Total",\n            "labelStyle":\n            {\n                "alignment": "Left",\n                "textColor": "#ffffff",\n                "backgroundColor": "#18181b",\n                "fontFamily": "Segoe UI",\n                "fontSize": 11,\n                "bold": true,\n                "italic": true\n            },\n            "valueStyle":\n            {\n                "alignment": "Right",\n                "textColor": "#ffffff",\n                "backgroundColor": "#18181b",\n                "fontFamily": "Segoe UI",\n                "fontSize": 11,\n                "bold": true,\n                "italic": true,\n                "decimalPlaces": 0,\n                "displayUnits": "None"\n            }\n        },\n        "rowGrandTotal":\n        {\n            "subtotalLabel": "Grand Total"\n        },\n        "columnGrandTotal":\n        {\n            "position": "Right"\n        }\n    }\n}`;

            // =========================================================================
            // STYLE 5: TYPOGRAPHIC STARK LEDGER (Phong cách Ấn bản Báo cáo Tài chính Quốc tế)
            // =========================================================================
            case "TypographicStark":
                return `{\n    "measures":\n    {\n        "*":\n        {\n            "alignment": "Right",\n            "textColor": "#334155",\n            "backgroundColor": "#ffffff",\n            "fontFamily": "Segoe UI",\n            "fontSize": 10,\n            "bold": false,\n            "italic": false,\n            "underline": false,\n            "textWrap": true,\n            "switchValuesToRows": false,\n            "decimalPlaces": 0,\n            "displayUnits": "None"\n        }\n    },\n    "headers":\n    {\n        "*":\n        {\n            "textColor": "#000000",\n            "backgroundColor": "#ffffff",\n            "alignment": "Center",\n            "fontFamily": "Segoe UI",\n            "fontSize": 10,\n            "bold": true,\n            "italic": false,\n            "underline": false,\n            "textWrap": true\n        },\n        "rowHeaders":\n        {\n            "textColor": "#000000",\n            "backgroundColor": "#ffffff",\n            "alignment": "Left",\n            "textWrap": true\n        },\n        "columnHeaders":\n        {\n            "textColor": "#000000",\n            "alignment": "Center",\n            "bold": true,\n            "textWrap": true\n        },\n        "measureHeaders":\n        {\n            "*":\n            {\n                "bold": true,\n                "backgroundColor": "#ffffff",\n                "textColor": "#000000"\n            }\n        },\n        "rowCorners":\n        {\n            "alignment": "Left"\n        }\n    },\n    "subtotals":\n    {\n        "*":\n        {\n            "showSubtotal": true,\n            "subtotalLabel": "Total",\n            "position": "Top",\n            "labelStyle":\n            {\n                "alignment": "Left",\n                "textColor": "#000000",\n                "backgroundColor": "#ffffff",\n                "fontFamily": "Segoe UI",\n                "fontSize": 10,\n                "bold": true,\n                "underline": true,\n                "textWrap": true\n            },\n            "valueStyle":\n            {\n                "alignment": "Right",\n                "textColor": "#000000",\n                "backgroundColor": "#ffffff",\n                "fontFamily": "Segoe UI",\n                "fontSize": 10,\n                "bold": true,\n                "italic": false,\n                "underline": true,\n                "textWrap": true,\n                "decimalPlaces": 0,\n                "displayUnits": "None"\n            }\n        }\n    },\n    "grandTotals":\n    {\n        "*":\n        {\n            "showGrandTotal": true,\n            "position": "Bottom",\n            "subtotalLabel": "Grand Total",\n            "labelStyle":\n            {\n                "alignment": "Left",\n                "textColor": "#000000",\n                "backgroundColor": "#ffffff",\n                "fontFamily": "Segoe UI",\n                "fontSize": 11,\n                "bold": true,\n                "italic": false,\n                "underline": true\n            },\n            "valueStyle":\n            {\n                "alignment": "Right",\n                "textColor": "#000000",\n                "backgroundColor": "#ffffff",\n                "fontFamily": "Segoe UI",\n                "fontSize": 11,\n                "bold": true,\n                "italic": false,\n                "underline": true,\n                "decimalPlaces": 0,\n                "displayUnits": "None"\n            }\n        },\n        "rowGrandTotal":\n        {\n            "subtotalLabel": "Grand Total"\n        },\n        "columnGrandTotal":\n        {\n            "position": "Right"\n        }\n    }\n}`;

            // =========================================================================
            // STYLE 6: OCEANIC SEAMLESS LEDGER (Đồng bộ dải màu Ocean Breeze phẳng lì, mờ lưới)
            // =========================================================================
            case "OceanicSeamless":
                return `{\n    "measures":\n    {\n        "*":\n        {\n            "alignment": "Right",\n            "textColor": "#003138",\n            "backgroundColor": "#edf4f6",\n            "alternateTextColor": "#003138",\n            "alternateBackgroundColor": "#e2edf0",\n            "fontFamily": "Segoe UI",\n            "fontSize": 10,\n            "bold": false,\n            "italic": false,\n            "underline": false,\n            "textWrap": true,\n            "switchValuesToRows": false,\n            "decimalPlaces": 0,\n            "displayUnits": "None"\n        }\n    },\n    "headers":\n    {\n        "*":\n        {\n            "textColor": "#ffffff",\n            "backgroundColor": "#003138",\n            "alignment": "Center",\n            "fontFamily": "Segoe UI",\n            "fontSize": 10,\n            "bold": true,\n            "italic": false,\n            "underline": false,\n            "textWrap": true\n        },\n        "rowHeaders":\n        {\n            "textColor": "#003138",\n            "backgroundColor": "#edf4f6",\n            "alignment": "Left",\n            "bold": true,\n            "textWrap": true\n        },\n        "columnHeaders":\n        {\n            "textColor": "#ffffff",\n            "alignment": "Center",\n            "bold": true,\n            "textWrap": true\n        },\n        "measureHeaders":\n        {\n            "*":\n            {\n                "bold": true,\n                "backgroundColor": "#00535c",\n                "textColor": "#ffffff"\n            }\n        },\n        "rowCorners":\n        {\n            "alignment": "Left"\n        }\n    },\n    "subtotals":\n    {\n        "*":\n        {\n            "showSubtotal": true,\n            "subtotalLabel": "Total",\n            "position": "Top",\n            "labelStyle":\n            {\n                "alignment": "Left",\n                "textColor": "#003138",\n                "backgroundColor": "#cde0e4",\n                "fontFamily": "Segoe UI",\n                "fontSize": 10,\n                "bold": true,\n                "italic": true,\n                "textWrap": true\n            },\n            "valueStyle":\n            {\n                "alignment": "Right",\n                "textColor": "#003138",\n                "backgroundColor": "#cde0e4",\n                "fontFamily": "Segoe UI",\n                "fontSize": 10,\n                "bold": true,\n                "italic": true,\n                "textWrap": true,\n                "decimalPlaces": 0,\n                "displayUnits": "None"\n            }\n        }\n    },\n    "grandTotals":\n    {\n        "*":\n        {\n            "showGrandTotal": true,\n            "position": "Bottom",\n            "subtotalLabel": "Grand Total",\n            "labelStyle":\n            {\n                "alignment": "Left",\n                "textColor": "#ffffff",\n                "backgroundColor": "#00535c",\n                "fontFamily": "Segoe UI",\n                "fontSize": 11,\n                "bold": true,\n                "italic": true\n            },\n            "valueStyle":\n            {\n                "alignment": "Right",\n                "textColor": "#ffffff",\n                "backgroundColor": "#00535c",\n                "fontFamily": "Segoe UI",\n                "fontSize": 11,\n                "bold": true,\n                "italic": true,\n                "decimalPlaces": 0,\n                "displayUnits": "None"\n            }\n        },\n        "rowGrandTotal":\n        {\n            "subtotalLabel": "Grand Total"\n        },\n        "columnGrandTotal":\n        {\n            "position": "Right"\n        }\n    }\n}`;

            // =========================================================================
            // STYLE 7: PREMIUM CORPORATE LEDGER (Hệ màu Executive lịch lãm, khử sắc xanh chói)
            // =========================================================================
            case "PremiumCorporate":
                return `{\n    "measures":\n    {\n        "*":\n        {\n            "alignment": "Right",\n            "textColor": "#1e293b",\n            "backgroundColor": "#f8fafc",\n            "alternateTextColor": "#1e293b",\n            "alternateBackgroundColor": "#f0f4f8",\n            "fontFamily": "Segoe UI",\n            "fontSize": 10,\n            "bold": false,\n            "italic": false,\n            "underline": false,\n            "textWrap": true,\n            "switchValuesToRows": false,\n            "decimalPlaces": 0,\n            "displayUnits": "None"\n        }\n    },\n    "headers":\n    {\n        "*":\n        {\n            "textColor": "#ffffff",\n            "backgroundColor": "#1e293b",\n            "alignment": "Center",\n            "fontFamily": "Segoe UI",\n            "fontSize": 10,\n            "bold": true,\n            "italic": false,\n            "underline": false,\n            "textWrap": true\n        },\n        "rowHeaders":\n        {\n            "textColor": "#1e293b",\n            "backgroundColor": "#f8fafc",\n            "alignment": "Left",\n            "bold": true,\n            "textWrap": true\n        },\n        "columnHeaders":\n        {\n            "textColor": "#ffffff",\n            "alignment": "Center",\n            "bold": true,\n            "textWrap": true\n        },\n        "measureHeaders":\n        {\n            "*":\n            {\n                "bold": true,\n                "backgroundColor": "#334155",\n                "textColor": "#ffffff"\n            }\n        },\n        "rowCorners":\n        {\n            "alignment": "Left"\n        }\n    },\n    "subtotals":\n    {\n        "*":\n        {\n            "showSubtotal": true,\n            "subtotalLabel": "Total",\n            "position": "Top",\n            "labelStyle":\n            {\n                "alignment": "Left",\n                "textColor": "#1e3a8a",\n                "backgroundColor": "#d9e2ec",\n                "fontFamily": "Segoe UI",\n                "fontSize": 10,\n                "bold": true,\n                "italic": true,\n                "textWrap": true\n            },\n            "valueStyle":\n            {\n                "alignment": "Right",\n                "textColor": "#1e3a8a",\n                "backgroundColor": "#d9e2ec",\n                "fontFamily": "Segoe UI",\n                "fontSize": 10,\n                "bold": true,\n                "italic": true,\n                "textWrap": true,\n                "decimalPlaces": 0,\n                "displayUnits": "None"\n            }\n        }\n    },\n    "grandTotals":\n    {\n        "*":\n        {\n            "showGrandTotal": true,\n            "position": "Bottom",\n            "subtotalLabel": "Grand Total",\n            "labelStyle":\n            {\n                "alignment": "Left",\n                "textColor": "#ffffff",\n                "backgroundColor": "#0f172a",\n                "fontFamily": "Segoe UI",\n                "fontSize": 11,\n                "bold": true,\n                "italic": true\n            },\n            "valueStyle":\n            {\n                "alignment": "Right",\n                "textColor": "#ffffff",\n                "backgroundColor": "#0f172a",\n                "fontFamily": "Segoe UI",\n                "fontSize": 11,\n                "bold": true,\n                "italic": true,\n                "decimalPlaces": 0,\n                "displayUnits": "None"\n            }\n        },\n        "rowGrandTotal":\n        {\n            "subtotalLabel": "Grand Total"\n        },\n        "columnGrandTotal":\n        {\n            "position": "Right"\n        }\n    }\n}`;

            default:
                return "";
        }
    }
}