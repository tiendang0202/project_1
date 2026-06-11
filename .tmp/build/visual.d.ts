import powerbi from "powerbi-visuals-api";
import "../style/visual.less";
import VisualConstructorOptions = powerbi.extensibility.visual.VisualConstructorOptions;
import VisualUpdateOptions = powerbi.extensibility.visual.VisualUpdateOptions;
import IVisual = powerbi.extensibility.visual.IVisual;
export declare class Visual implements IVisual {
    private host;
    private formattingSettings;
    private formattingSettingsService;
    private dataParser;
    private renderer;
    private selectionManager;
    private tooltipServiceWrapper;
    private collapsedKeys;
    private measureOrder;
    private lastMatrix;
    private treeRoots;
    private reorderPopup;
    constructor(options?: VisualConstructorOptions);
    update(options: VisualUpdateOptions): void;
    private updateTreeAndRender;
    private toggleNode;
    private toggleReorderPopup;
    private renderReorderPopupContent;
    private createReorderSection;
    private makeDraggable;
    getFormattingModel(): powerbi.visuals.FormattingModel;
}
