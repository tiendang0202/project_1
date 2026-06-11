import powerbi from "powerbi-visuals-api";
import ITooltipService = powerbi.extensibility.ITooltipService;
import VisualTooltipDataItem = powerbi.extensibility.VisualTooltipDataItem;
import ISelectionId = powerbi.visuals.ISelectionId;
export declare class TooltipServiceWrapper {
    private tooltipService;
    private rootElement;
    constructor(tooltipService: ITooltipService, rootElement: HTMLElement);
    addTooltip(element: HTMLElement, getTooltipData: () => VisualTooltipDataItem[], selectionId?: ISelectionId | null): void;
}
