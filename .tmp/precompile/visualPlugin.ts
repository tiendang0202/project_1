import { Visual } from "../../src/visual";
import powerbiVisualsApi from "powerbi-visuals-api";
import IVisualPlugin = powerbiVisualsApi.visuals.plugins.IVisualPlugin;
import VisualConstructorOptions = powerbiVisualsApi.extensibility.visual.VisualConstructorOptions;
import DialogConstructorOptions = powerbiVisualsApi.extensibility.visual.DialogConstructorOptions;
var powerbiKey: any = "powerbi";
var powerbi: any = window[powerbiKey];
var proMatrixV8D2E5C9A4B8F34E8A9B1D7C5E2A1B3D4F_DEBUG: IVisualPlugin = {
    name: 'proMatrixV8D2E5C9A4B8F34E8A9B1D7C5E2A1B3D4F_DEBUG',
    displayName: 'Pro Matrix V8',
    class: 'Visual',
    apiVersion: '5.3.0',
    create: (options?: VisualConstructorOptions) => {
        if (Visual) {
            return new Visual(options);
        }
        throw 'Visual instance not found';
    },
    createModalDialog: (dialogId: string, options: DialogConstructorOptions, initialState: object) => {
        const dialogRegistry = (<any>globalThis).dialogRegistry;
        if (dialogId in dialogRegistry) {
            new dialogRegistry[dialogId](options, initialState);
        }
    },
    custom: true
};
if (typeof powerbi !== "undefined") {
    powerbi.visuals = powerbi.visuals || {};
    powerbi.visuals.plugins = powerbi.visuals.plugins || {};
    powerbi.visuals.plugins["proMatrixV8D2E5C9A4B8F34E8A9B1D7C5E2A1B3D4F_DEBUG"] = proMatrixV8D2E5C9A4B8F34E8A9B1D7C5E2A1B3D4F_DEBUG;
}
export default proMatrixV8D2E5C9A4B8F34E8A9B1D7C5E2A1B3D4F_DEBUG;