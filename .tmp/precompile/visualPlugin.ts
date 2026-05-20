import { Visual } from "../../src/visual";
import powerbiVisualsApi from "powerbi-visuals-api";
import IVisualPlugin = powerbiVisualsApi.visuals.plugins.IVisualPlugin;
import VisualConstructorOptions = powerbiVisualsApi.extensibility.visual.VisualConstructorOptions;
import DialogConstructorOptions = powerbiVisualsApi.extensibility.visual.DialogConstructorOptions;
var powerbiKey: any = "powerbi";
var powerbi: any = window[powerbiKey];
var KpiSparklineAnalytics_8d7f2b3c_0b5a_4f65_9a1e_6a2d8f4c1e77: IVisualPlugin = {
    name: 'KpiSparklineAnalytics_8d7f2b3c_0b5a_4f65_9a1e_6a2d8f4c1e77',
    displayName: 'Kpi Sparkline Analytics',
    class: 'Visual',
    apiVersion: '5.11.0',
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
    powerbi.visuals.plugins["KpiSparklineAnalytics_8d7f2b3c_0b5a_4f65_9a1e_6a2d8f4c1e77"] = KpiSparklineAnalytics_8d7f2b3c_0b5a_4f65_9a1e_6a2d8f4c1e77;
}
export default KpiSparklineAnalytics_8d7f2b3c_0b5a_4f65_9a1e_6a2d8f4c1e77;