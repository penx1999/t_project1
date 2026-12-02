sap.ui.define([
    "sap/ui/core/UIComponent",
    "sap/ui/Device",
    "t_project1/model/models"
], function(UIComponent, Device, models) {
    "use strict";

    return UIComponent.extend("t_project1.Component", {
        metadata: {
            manifest: "json",
            config: {
                fullWidth: true
            }
        },

        init: function() {
            UIComponent.prototype.init.apply(this, arguments);

            this.getRouter().initialize();

            this.setModel(models.createDeviceModel(), "device");

            this._attachODataTiming();
        },

        // Mide en consola el tiempo de cada peticion OData (envio -> respuesta).
        // Cada medicion se guarda tambien en window._perfLog para poder
        // copiarla completa: copy(JSON.stringify(window._perfLog, null, 1)).
        _attachODataTiming: function () {
            var oODataModel = this.getModel();
            if (!oODataModel || !oODataModel.attachRequestSent || typeof performance === "undefined") { return; }

            var oPending = {};
            var aLog = window._perfLog = window._perfLog || [];
            var fnKey = function (oP) { return (oP.method || oP.type || "?") + " " + oP.url; };
            var fnName = function (sUrl) {
                return String(sUrl || "").split("?")[0].replace(/^.*\/ZSD_PAL_APP_GW_SRV\//, "") || String(sUrl || "");
            };

            oODataModel.attachRequestSent(function (oEvt) {
                var sKey = fnKey(oEvt.getParameters());
                (oPending[sKey] = oPending[sKey] || []).push(performance.now());
            });
            oODataModel.attachRequestCompleted(function (oEvt) {
                var oP = oEvt.getParameters();
                var aStarts = oPending[fnKey(oP)];
                var iStart = aStarts && aStarts.shift();
                if (iStart === undefined) { return; }
                var iMs = Math.round(performance.now() - iStart);
                var sMethod = oP.method || oP.type || "?";
                aLog.push({ method: sMethod, entity: fnName(oP.url), ms: iMs, ok: !!oP.success, at: new Date().toISOString() });
                console.log("[Perf] " + sMethod + " " + fnName(oP.url) + " -> " + iMs + " ms " + (oP.success ? "OK" : "ERROR"));
            });
        }
    });
});
