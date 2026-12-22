sap.ui.define([
    "sap/ui/core/mvc/Controller",
    "sap/ui/core/routing/History",
    "sap/ui/model/json/JSONModel",
    "sap/ui/model/Filter",
    "sap/ui/model/FilterOperator",
    "sap/ui/core/CustomData",
    "sap/m/MessageBox",
    "sap/m/MessageToast",
    "sap/m/Text",
    "sap/m/Input",
    "sap/m/ComboBox",
    "sap/ui/core/ListItem",
    "sap/m/Label",
    "sap/m/DatePicker",
    "sap/m/Dialog",
    "sap/m/SearchField",
    "sap/m/VBox",
    "sap/m/HBox",
    "sap/m/Button",
    "sap/m/Table",
    "sap/m/Column",
    "sap/m/ColumnListItem",
    "sap/ui/table/Column",
    "sap/ui/table/RowSettings",
    "sap/ui/core/format/DateFormat",
    "sap/ui/core/BusyIndicator"
], function (Controller, History, JSONModel, Filter, FilterOperator, CustomData, MessageBox, MessageToast, Text, Input, ComboBox, CoreListItem, Label, DatePicker, Dialog, SearchField, VBox, HBox, Button, MTable, MColumn, ColumnListItem, UIColumn, RowSettings, DateFormat, BusyIndicator) {
    "use strict";

    var EDITABLE_FIELDS = [
        "ZZRFCUT",
        "PRODALLOCCHARCVALUECOMBNCMNT",
        "PRODUCTALLOCATIONQUANTITY",
        "PRODALLOCPERDSTARTUTCDATE",
        "PRODALLOCPERIODENDUTCDATE",
        "PRODALLOCATIONACTIVATIONSTATUS",
        "PRODALLOCCHARCCONSTRAINTSTATUS"
    ];

    var NON_EDITABLE_FIELDS = [
        "PRODUCTALLOCATIONOBJECT",
        "PRODALLOCATIONACTIVATIONSTATUS",
        "PRODALLOCCHARCCONSTRAINTSTATUS"
    ];

    return Controller.extend("t_project1.controller.Detail", {

        _oOriginalData: null,
        _oFieldMetadata: null,
        _hasDeletedRows: false,
        _aDeletedRows: [],

        // ===================================================================
        // LOCKING (bloqueo optimista a nivel TABLA)
        // ===================================================================
        // Para evitar que dos usuarios editen al mismo tiempo la misma tabla
        // (mismo ProductAllocationObject + Division), el backend debe exponer
        // una entidad OData "CharcLockSet" respaldada por una tabla Z
        // (ej. ZSD_PAL_LOCK: MANDT, LOCK_KEY, PRODALLOCOBJECT, DIVISION,
        // LOCKED_BY, LOCKED_AT), con el siguiente contrato:
        //
        //   GET /CharcLockSet?$filter=ProductAllocationObject eq '<id>'
        //       and Division eq '<division>'
        //     -> devuelve los locks activos para ese Allocation Object
        //        (a lo sumo 1 por tabla). Campos esperados por fila: LOCK_KEY,
        //     ProductAllocationObject, Division, LockedBy, LockedByName
        //     (opcional), LockedAt, IsLockedByMe (boolean, calculado por el
        //     backend comparando LockedBy contra el usuario de la sesion).
        //
        //   POST /CharcLockSet  body: { LOCK_KEY, ProductAllocationObject, Division }
        //     -> intenta tomar el lock de la tabla (LOCK_KEY =
        //        '<ProductAllocationObject>|<Division>'):
        //        - si no existe lock previo: lo crea (LockedBy/LockedAt
        //          desde la sesion del backend, nunca desde el cliente) y
        //          responde 201 con IsLockedByMe = true.
        //        - si ya existe un lock del MISMO usuario: responde 200/201
        //          igual (renovar/idempotente).
        //        - si ya existe un lock de OTRO usuario: responde error
        //          (ej. 409) con el formato estandar OData
        //          { error: { message: { value: "Locked by <user>" } } },
        //          igual al patron de errores ya usado en este controller.
        //
        //   DELETE /CharcLockSet('<LOCK_KEY>')
        //     -> libera el lock SOLO si pertenece al usuario de la sesion
        //        (no-op si no existe o pertenece a otro usuario).
        //
        // El lock se libera explicitamente al Guardar, Cancelar o salir de
        // la pantalla (sin expiracion pasiva por tiempo, segun lo definido).
        _aHeldLockKeys: [],
        _oLockStatusByKey: null,

        onInit: function () {
            this._aHeldLockKeys = [];
            this._oLockStatusByKey = {};

            var oToday = new Date();
            var oFirstOfMonth = new Date(oToday.getFullYear(), oToday.getMonth(), 1);
            var oNextYear = new Date(oFirstOfMonth.getFullYear(), oFirstOfMonth.getMonth() + 2, 0);

            var oModel = new JSONModel({
                productAllocationObject: "",
                allocationObjectFilter: "",
                materialFilter: "",
                plantFilter: "",
                l_key_char: "",
                division: "",
                divisionDesc: "",
                tableTitle: "",
                columns: [],
                rows: [],
                rowCount: 5,
                busy: false,
                hasChanges: false,
                cancelForceEnabled: false,
                editMode: false,
                fec_ini: this._formatDateValue(oFirstOfMonth),
                fec_fin: this._formatDateValue(oNextYear),
                messageText: "",
                messageType: "None",
                messageVisible: false
            });
            this.getView().setModel(oModel, "detailModel");

            var oRouter = this.getOwnerComponent().getRouter();
            oRouter.getRoute("RouteDetail").attachPatternMatched(this._onRouteMatched, this);

            // Registra en consola cada peticion HTTP real que UI5 envia a
            // CharcLockSet (metodo, URL y estado), para ver si realmente sale
            // el DELETE/POST de lock.
            var oODataModel = this.getOwnerComponent().getModel();
            if (oODataModel) {
                this._fnLockRequestSent = function (oEvt) {
                    var oP = oEvt.getParameters();
                    if (String(oP.url || "").indexOf("CharcLockSet") !== -1) {
                        console.log("[Lock][HTTP enviado] " + (oP.method || oP.type || "?") + " " + oP.url);
                    }
                };
                this._fnLockRequestCompleted = function (oEvt) {
                    var oP = oEvt.getParameters();
                    if (String(oP.url || "").indexOf("CharcLockSet") !== -1) {
                        var oErr = oP.errorobject;
                        console.log("[Lock][HTTP completado] " + (oP.method || oP.type || "?") + " " + oP.url +
                            " -> " + (oP.success ? "OK" : "ERROR") +
                            (oErr && oErr.statusCode ? " (HTTP " + oErr.statusCode + ")" : ""));
                    }
                };
                oODataModel.attachRequestSent(this._fnLockRequestSent);
                oODataModel.attachRequestCompleted(this._fnLockRequestCompleted);
            }
        },

        // Red de seguridad adicional: si la vista se destruye por cualquier
        // otro medio distinto de onNavBack/onCancel (navegacion directa,
        // recarga del router, etc.), se liberan igualmente los locks tomados.
        onExit: function () {
            this._releaseAllHeldLocks();
            var oODataModel = this.getOwnerComponent().getModel();
            if (oODataModel && this._fnLockRequestSent) {
                oODataModel.detachRequestSent(this._fnLockRequestSent);
                oODataModel.detachRequestCompleted(this._fnLockRequestCompleted);
            }
        },

        _formatDateValue: function (oDate) {
            var sDay   = ("0" + oDate.getDate()).slice(-2);
            var sMon   = ("0" + (oDate.getMonth() + 1)).slice(-2);
            var sYear  = oDate.getFullYear();
            return sDay + "/" + sMon + "/" + sYear;
        },

        _parseDateValue: function (sDate) {
            var aParts = sDate.split("/");
            return new Date(parseInt(aParts[2]), parseInt(aParts[1]) - 1, parseInt(aParts[0]));
        },

        _toODataDate: function (sDate) {
            if (!sDate) { return ""; }
            var aParts = sDate.split("/");
            return aParts[2] + aParts[1] + aParts[0];
        },

        _normalizeDateValue: function (sValue, oRowData, sFieldName) {
            var sStr = String(sValue || "").replace(/[^\d]/g, "");
            if (/^\d{8}$/.test(sStr)) {
                return sStr;
            }
            if (sFieldName && oRowData) {
                var sUpper = sFieldName.toUpperCase();
                var sDtField = null;
                if (sUpper === "PRODALLOCPERDSTARTUTCDATE") { sDtField = "PRODALLOCPERDSTARTUTCDATETIME"; }
                else if (sUpper === "PRODALLOCPERIODENDUTCDATE") { sDtField = "PRODALLOCPERIODENDUTCDATETIME"; }
                if (sDtField && oRowData[sDtField]) {
                    var vDt = oRowData[sDtField];
                    if (vDt instanceof Date) {
                        return vDt.toISOString().slice(0, 10).replace(/-/g, "");
                    }
                    var sDt = String(vDt);
                    var m = sDt.match(/^(\d{4})[-/]?(\d{2})[-/]?(\d{2})/) || sDt.match(/^(\d{4})(\d{2})(\d{2})/);
                    if (m) { return m[1] + m[2] + m[3]; }
                }
            }
            return "";
        },

        _onRouteMatched: function (oEvent) {
            // La vista puede reutilizarse entre entradas a esta ruta (UI5 no
            // siempre la destruye), por lo que onExit no es suficiente: se
            // liberan aqui tambien los locks que hubieran quedado de una
            // visita anterior antes de cargar el nuevo Allocation Object.
            this._releaseAllHeldLocks();

            var sQuotaId = decodeURIComponent(oEvent.getParameter("arguments").quotaId);
            var oOwner = this.getOwnerComponent();
            var that = this;

            var oCompDetailModel = oOwner.getModel("detailModel");
            var oCompData = oCompDetailModel ? oCompDetailModel.getData() : null;
            var bIsInitial = (sQuotaId || "").toUpperCase() === "INITIAL";
            if (!bIsInitial && !oCompData) { bIsInitial = true; }
            if (!bIsInitial && oCompData) {
                var sProdAllocObj = (oCompData.PRODUCTALLOCATIONOBJECT || "").toString().trim();
                var sDescription = (oCompData.DESCRIPTION || "").toString().trim();
                if (!sProdAllocObj && !sDescription) { bIsInitial = true; }
                for (var sCompKey in oCompData) {
                    if (String(oCompData[sCompKey] || "").toUpperCase() === "INITIAL") {
                        bIsInitial = true;
                        break;
                    }
                }
            }
            if (bIsInitial) {
                console.log("[Detail] Variables de pantalla 1 en estado 'initial' o vacío. Redirigiendo a pantalla 1.");
                this.getOwnerComponent().getRouter().navTo("RouteListReport", {}, true);
                return;
            }

            var sCurrentHash = sap.ui.core.routing.HashChanger.getInstance().getHash();
            var aAppStateMatch = /sap-iapp-state=([^&]+)/.exec(sCurrentHash || "");
            if (aAppStateMatch && sap.ushell && sap.ushell.Container) {
                var sAppStateKey = aAppStateMatch[1];
                sap.ushell.Container.getServiceAsync("CrossApplicationNavigation").then(function (oCrossAppNav) {
                    oCrossAppNav.getAppState(oOwner, sAppStateKey).done(function (oAppState) {
                        var oSaved = oAppState.getData();
                        if (oSaved && oSaved.detailModel) {
                            var oModel = that.getView().getModel("detailModel");
                            oModel.setData(oSaved.detailModel);
                            that._oCellKeys = oSaved.cellKeys || {};
                            that._oOriginalData = oSaved.originalData || [];
                            that._hasDeletedRows = oSaved.hasDeletedRows || false;
                            that._aDeletedRows = oSaved.deletedRows || [];
                            that._buildTable(oSaved.detailModel.columns || []);
                        }
                    });
                });
                return;
            }

            if (oOwner._bPreventDetailReload) {
                oOwner._bPreventDetailReload = false;
                this._showUnsavedPopup(function () {
                    var oDetailModel = that.getView().getModel("detailModel");
                    oDetailModel.setProperty("/hasChanges", false);
                    oDetailModel.setProperty("/messageVisible", false);
                    oDetailModel.setProperty("/messageText", "");
                    oDetailModel.setProperty("/messageType", "None");
                    that.getOwnerComponent().getRouter().navTo("RouteListReport", {}, true);
                });
                return;
            }
            var oModel = this.getView().getModel("detailModel");
            oOwner._oDetailModel = oModel;

            var oCompDetailModel = oOwner.getModel("detailModel");
            var sKeyChar = "";
            if (oCompDetailModel) {
                var oCompData = oCompDetailModel.getData();
                if (oCompData) {
                    for (var sKey in oCompData) {
                        if (sKey.toUpperCase() === "DESCRIPTION") {
                            sKeyChar = oCompData[sKey] || "";
                            break;
                        }
                    }
                }
            }
            oModel.setProperty("/l_key_char", sKeyChar);
            oModel.setProperty("/division", (oCompData && oCompData.division) ? oCompData.division : "");
            oModel.setProperty("/divisionDesc", (oCompData && oCompData.divisionDesc) ? oCompData.divisionDesc : "");
            console.log("[Detail] l_key_char capturado de pantalla 1:", sKeyChar, "| datos completos:", oCompDetailModel ? oCompDetailModel.getData() : null);

            oModel.setProperty("/productAllocationObject", sQuotaId);
            oModel.setProperty("/busy", false);
            oModel.setProperty("/messageVisible", false);
            oModel.setProperty("/messageText", "");
            oModel.setProperty("/messageType", "None");
            oModel.setProperty("/editMode", false);
            oModel.setProperty("/columns", []);
            oModel.setProperty("/rows", []);
            oModel.setProperty("/rowCount", 5);
            oModel.setProperty("/tableTitle", "");
            oModel.setProperty("/hasChanges", false);
            oModel.setProperty("/cancelForceEnabled", false);
            oModel.setProperty("/allocationObjectFilter", "");
            oModel.setProperty("/materialFilter", "");
            oModel.setProperty("/plantFilter", "");
            var oTable = this.byId("idDynamicTable");
            if (oTable) { oTable.removeAllColumns(); }
            var oToday = new Date();
            var oFirstOfMonth = new Date(oToday.getFullYear(), oToday.getMonth(), 1);
            var oNextYear = new Date(oFirstOfMonth.getFullYear(), oFirstOfMonth.getMonth() + 2, 0);
            oModel.setProperty("/fec_ini", this._formatDateValue(oFirstOfMonth));
            oModel.setProperty("/fec_fin", this._formatDateValue(oNextYear));

            // If screen 1 had a value in 'Allocation Object' when navigating here, carry it
            // over and trigger Go automatically, as if the user had pressed it here.
            if (oOwner._sPendingAllocationObjectFilter) {
                var sPendingFilter = oOwner._sPendingAllocationObjectFilter;
                oOwner._sPendingAllocationObjectFilter = null;
                oModel.setProperty("/allocationObjectFilter", sPendingFilter);
                oModel.setProperty("/fec_ini", "");
                oModel.setProperty("/fec_fin", "");
                this._bLogODataResponseFromScreen1 = true;
                this.onGoFilter();
            }
        },

        onEdit: function () {
            var oModel = this.getView().getModel("detailModel");
            var sQuotaId = oModel.getProperty("/productAllocationObject");
            var sFilterValue = (oModel.getProperty("/allocationObjectFilter") || "").trim();
            oModel.setProperty("/messageVisible", false);
            oModel.setProperty("/messageText", "");
            oModel.setProperty("/messageType", "None");
            oModel.setProperty("/cancelForceEnabled", true);
            var that = this;
            if (sQuotaId) {
                oModel.setProperty("/busy", true);
                this._loadDynamicFields(sQuotaId, function () {
                    // Se espera la respuesta del lock ANTES de habilitar la
                    // edicion: solo si se obtuvo (o ya era del mismo usuario)
                    // la tabla pasa a editable. Si la edita otro usuario o el
                    // servicio no responde, permanece en solo lectura.
                    oModel.setProperty("/busy", true);
                    that._acquireTableLock().then(function (bLockOk) {
                        oModel.setProperty("/busy", false);
                        if (bLockOk) { oModel.setProperty("/editMode", true); }
                    });
                }, sFilterValue);
            } else {
                oModel.setProperty("/editMode", true);
            }
        },

        _isRealDate: function (sValue) {
            if (!sValue) { return true; }
            var m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(String(sValue).trim());
            if (!m) { return false; }
            var iDay = parseInt(m[1], 10);
            var iMonth = parseInt(m[2], 10);
            var iYear = parseInt(m[3], 10);
            if (iMonth < 1 || iMonth > 12 || iDay < 1 || iDay > 31) { return false; }
            var oDate = new Date(iYear, iMonth - 1, iDay);
            return oDate.getFullYear() === iYear && oDate.getMonth() === iMonth - 1 && oDate.getDate() === iDay;
        },

        onDateChange: function (oEvent) {
            var oSource = oEvent.getSource();
            var sValue = oEvent.getParameter("value");
            var bValid = this._isRealDate(sValue);

            if (!bValid) {
                console.log("[Detail] Invalid date in", oSource.getId(), ":", sValue);
                oSource.setValueState("Error");
                oSource.setValueStateText("Enter a real, valid date (dd/mm/yyyy).");
                MessageBox.error("ERROR! The entered date is not a real date.", { actions: ["OK"] });
                return;
            }
            oSource.setValueState("None");
            this.onGoFilter();
        },

        onAllocationObjectLiveChange: function (oEvent) {
            var oInput = oEvent.getSource();
            var sValue = oInput.getValue();
            var sClean = sValue.replace(/[^a-zA-Z0-9-]/g, "").toUpperCase();
            if (sClean !== sValue) {
                oInput.setValue(sClean);
            }
        },

        onAllocationObjectChange: function () {
            var oModel = this.getView().getModel("detailModel");
            var sValue = (oModel.getProperty("/allocationObjectFilter") || "");
            var sClean = sValue.replace(/[^a-zA-Z0-9-]/g, "").toUpperCase().trim();
            oModel.setProperty("/allocationObjectFilter", sClean);
        },

        onMaterialFilterLiveChange: function (oEvent) {
            var oInput = oEvent.getSource();
            var sValue = oInput.getValue();
            var sClean = sValue.replace(/[^a-zA-Z0-9*]/g, "").toUpperCase();
            if (sClean !== sValue) {
                oInput.setValue(sClean);
            }
        },

        onMaterialFilterChange: function () {
            var oModel = this.getView().getModel("detailModel");
            var sValue = (oModel.getProperty("/materialFilter") || "");
            var sClean = sValue.replace(/[^a-zA-Z0-9*]/g, "").toUpperCase().trim();
            oModel.setProperty("/materialFilter", sClean);
        },

        onPlantFilterLiveChange: function (oEvent) {
            var oInput = oEvent.getSource();
            var sValue = oInput.getValue();
            var sClean = sValue.replace(/[^a-zA-Z0-9*]/g, "").toUpperCase();
            if (sClean !== sValue) {
                oInput.setValue(sClean);
            }
        },

        onPlantFilterChange: function () {
            var oModel = this.getView().getModel("detailModel");
            var sValue = (oModel.getProperty("/plantFilter") || "");
            var sClean = sValue.replace(/[^a-zA-Z0-9*]/g, "").toUpperCase().trim();
            oModel.setProperty("/plantFilter", sClean);
        },

        onGoFilter: function () {
            var oModel = this.getView().getModel("detailModel");
            var sQuotaId = oModel.getProperty("/productAllocationObject");
            var sFilterValue = (oModel.getProperty("/allocationObjectFilter") || "").trim();

            var sFecIniCheck = oModel.getProperty("/fec_ini");
            var sFecFinCheck = oModel.getProperty("/fec_fin");
            var oDateFrom = this.byId("idDateFrom");
            var oDateTo = this.byId("idDateTo");
            var bFecIniValid = this._isRealDate(sFecIniCheck);
            var bFecFinValid = this._isRealDate(sFecFinCheck);
            if (oDateFrom) { oDateFrom.setValueState(bFecIniValid ? "None" : "Error"); }
            if (oDateTo) { oDateTo.setValueState(bFecFinValid ? "None" : "Error"); }
            if (!bFecIniValid || !bFecFinValid) {
                console.log("[Detail] Rango de fechas invalido, no se ejecuta el OData. fec_ini:", sFecIniCheck, ", fec_fin:", sFecFinCheck);
                MessageBox.error("ERROR! The entered date is not a real date.", { actions: ["OK"] });
                return;
            }

            if (oModel.getProperty("/hasChanges")) {
                var that = this;
                this._showUnsavedPopup(function () {
                    oModel.setProperty("/hasChanges", false);
                    that._executeGoFilter(sQuotaId, sFilterValue);
                });
                return;
            }
            this._executeGoFilter(sQuotaId, sFilterValue);
        },

        _executeGoFilter: function (sQuotaId, sFilterValue) {
            var oModel = this.getView().getModel("detailModel");
            oModel.setProperty("/messageVisible", false);
            oModel.setProperty("/messageText", "");
            oModel.setProperty("/messageType", "None");
            if (sQuotaId) {
                oModel.setProperty("/busy", true);
                this._loadDynamicFields(sQuotaId, null, sFilterValue);
            }
        },

        _loadDynamicFields: function (sProductAllocationObject, fnAfterSuccess, sType) {
            var oODataModel = this.getOwnerComponent().getModel();
            var oModel = this.getView().getModel("detailModel");
            var oBundle = this.getView().getModel("i18n").getResourceBundle();
            var that = this;
            var tLoadStart = performance.now();

            var sFecIni = oModel.getProperty("/fec_ini");
            var sFecFin = oModel.getProperty("/fec_fin");

            var sMatFilter = (oModel.getProperty("/materialFilter") || "").trim();
            var sPlantFilter = (oModel.getProperty("/plantFilter") || "").trim();
            var sLKeyChar = oModel.getProperty("/l_key_char") || (sProductAllocationObject === "-" ? "" : sProductAllocationObject);
            var sDivision = (oModel.getProperty("/division") || "").trim();

            var aFilterParts = [
                "tablename eq '" + String(sLKeyChar).replace(/'/g, "''") + "'"
            ];
            if (sFecIni) { aFilterParts.push("fec_ini eq '" + this._toODataDate(sFecIni) + "'"); }
            if (sFecFin) { aFilterParts.push("fec_fin eq '" + this._toODataDate(sFecFin) + "'"); }
            if (sType) { aFilterParts.push("data_element eq '" + String(sType).replace(/'/g, "''") + "'"); }
            if (sPlantFilter) { aFilterParts.push("werks eq '" + sPlantFilter.replace(/'/g, "''") + "'"); }
            if (sMatFilter) { aFilterParts.push("matnr eq '" + sMatFilter.replace(/'/g, "''") + "'"); }
            if (sDivision) { aFilterParts.push("Division eq '" + sDivision.replace(/'/g, "''") + "'"); }

            console.log("[DynamicTable] Ejecutando OData /DynamicFieldSet", {
                productAllocationObject: sLKeyChar,
                fec_ini: sFecIni || "",
                fec_fin: sFecFin || "",
                data_element: sType || "",
                MATNR: sMatFilter || "",
                WERKS: sPlantFilter || "",
                Division: sDivision || ""
            });
            oODataModel.read("/DynamicFieldSet", {
                urlParameters: { "$expand": "DataSetAsoc", "$filter": aFilterParts.join(" and ") },
                success: function (oData, oResponse) {
                    if (that._bLogODataResponseFromScreen1) {
                        that._bLogODataResponseFromScreen1 = false;
                        console.log("[DynamicTable] Response de OData /DynamicFieldSet (Allocation Object recibido de pantalla 1):", oResponse);
                    }
                    var aFields = oData.results || [];
                    console.log("[DynamicTable] Registros devueltos por OData /DynamicFieldSet:", aFields.length);

                    var oZsdCharsField = null;
                    var oZsdCharField = null;
                    aFields = aFields.filter(function (oField) {
                        var sFieldNameUpper = (oField.name || "").toUpperCase();
                        if (sFieldNameUpper === "ZSD_CHARS") {
                            oZsdCharsField = oField;
                            return false;
                        }
                        if (sFieldNameUpper === "ZSD_CHAR") {
                            oZsdCharField = oField;
                            return false;
                        }
                        return true;
                    });

                    aFields.sort(function (a, b) {
                        return parseInt(a.position) - parseInt(b.position);
                    });

                    var bEn = that._getSapLang() === "en";
                    var aColumns = aFields.map(function (oField) {
                        var sLabel = oField.description || oField.name;
                        if (bEn && (oField.name || "").toUpperCase() === "PRODALLOCCHARCVALUECOMBNCMNT") {
                            sLabel = "Comment";
                        }
                        return {
                            name: oField.name,
                            label: sLabel
                        };
                    });

                    var iMaxRows = 0;
                    aFields.forEach(function (oField) {
                        var aData = (oField.DataSetAsoc && oField.DataSetAsoc.results) ? oField.DataSetAsoc.results : [];
                        if (aData.length > iMaxRows) { iMaxRows = aData.length; }
                    });

                    var aRows = [];
                    for (var i = 0; i < iMaxRows; i++) { aRows.push({}); }

                    that._oFieldMetadata = {};

                    that._oCellKeys = {};

                    // Seed per-field metadata from the DynamicField level (data_element here applies to all cells of the column)
                    aFields.forEach(function (oField) {
                        that._oFieldMetadata[oField.name] = {
                            tabname: oField.tablename || "",
                            position: oField.position || "",
                            data_element: oField.data_element || ""
                        };
                    });
                    aFields.forEach(function (oField) {
                        var aData = (oField.DataSetAsoc && oField.DataSetAsoc.results) ? oField.DataSetAsoc.results : [];
                        aData.forEach(function (oEntry, iIdx) {
                            if (!aRows[iIdx].CHARCVALUECOMBINATIONUUID) {
                                aRows[iIdx].CHARCVALUECOMBINATIONUUID = oEntry.CHARCVALUECOMBINATIONUUID;
                            }
                            if (!aRows[iIdx].PRODALLOCPERDSTARTUTCDATETIME) {
                                aRows[iIdx].PRODALLOCPERDSTARTUTCDATETIME = oEntry.PRODALLOCPERDSTARTUTCDATETIME;
                            }
                            if (!aRows[iIdx].PRODALLOCPERIODENDUTCDATETIME) {
                                aRows[iIdx].PRODALLOCPERIODENDUTCDATETIME = oEntry.PRODALLOCPERIODENDUTCDATETIME;
                            }
                            if (!aRows[iIdx].prodallocationtimeseriesuuid) {
                                aRows[iIdx].prodallocationtimeseriesuuid = oEntry.prodallocationtimeseriesuuid;
                            }
                            if (!aRows[iIdx].productallocationsequence) {
                                aRows[iIdx].productallocationsequence = oEntry.productallocationsequence || "";
                            }
                            var sValue = (oEntry.Value || "").toString().trim();
                            var sValueOld = (oEntry.Value_old || oEntry.Value || "").toString().trim();
                            aRows[iIdx][oField.name] = sValue;
                            aRows[iIdx][oField.name + "_old"] = sValueOld;

                            var sCellKey = iIdx + "_" + oField.name;
                            that._oCellKeys[sCellKey] = {
                                key: oEntry.key,
                                tabname: oEntry.tabname || oField.tablename || "",
                                position: oField.position || "",
                                prodallocationtimeseriesuuid: oEntry.prodallocationtimeseriesuuid,
                                productallocationobject: oEntry.productallocationobject,
                                CHARCVALUECOMBINATIONUUID: oEntry.CHARCVALUECOMBINATIONUUID,
                                PRODALLOCPERDSTARTUTCDATETIME: oEntry.PRODALLOCPERDSTARTUTCDATETIME,
                                PRODALLOCPERIODENDUTCDATETIME: oEntry.PRODALLOCPERIODENDUTCDATETIME,
                                productallocationsequence: oEntry.productallocationsequence || "",
                                ind_ope: oEntry.ind_ope || "",
                                data_element: oEntry.data_element || ""
                            };

                            if (!that._oFieldMetadata[oField.name]) {
                                that._oFieldMetadata[oField.name] = {
                                    tabname: oEntry.tabname || oField.tablename || "",
                                    position: oField.position || "",
                                    data_element: oEntry.data_element || ""
                                };
                            } else if (!that._oFieldMetadata[oField.name].data_element && oEntry.data_element) {
                                that._oFieldMetadata[oField.name].data_element = oEntry.data_element;
                            }
                        });
                    });

                    var oVarCharCol = { name: "VAR_CHAR", label: "Var_CHAR" };
                    var iVarCharIdx = -1;
                    aColumns.forEach(function (oCol, iIdx) {
                        if (iVarCharIdx === -1 && oCol.name.toUpperCase() === "PRODUCTALLOCATIONOBJECT") {
                            iVarCharIdx = iIdx;
                        }
                    });
                    if (iVarCharIdx === -1) { iVarCharIdx = aColumns.length - 1; }
                    aColumns.splice(iVarCharIdx + 1, 0, oVarCharCol);

                    var sKeyCharValue = oModel.getProperty("/l_key_char") || "";
                    var bKeyCharWasEmpty = !sKeyCharValue;

                    var sFirstZsdCharValue = "";
                    if (oZsdCharField) {
                        var aZsdCharData = (oZsdCharField.DataSetAsoc && oZsdCharField.DataSetAsoc.results) ? oZsdCharField.DataSetAsoc.results : [];
                        if (aZsdCharData.length > 0) {
                            sFirstZsdCharValue = (aZsdCharData[0].Value || "").toString().trim();
                        }
                    }

                    if (!sKeyCharValue && oZsdCharsField) {
                        var aZsdData = (oZsdCharsField.DataSetAsoc && oZsdCharsField.DataSetAsoc.results) ? oZsdCharsField.DataSetAsoc.results : [];
                        if (aZsdData.length > 0) {
                            sKeyCharValue = (aZsdData[0].Value || "").toString().trim();
                            oModel.setProperty("/l_key_char", sKeyCharValue);
                        }
                    }
                    if (!sKeyCharValue && sFirstZsdCharValue) {
                        sKeyCharValue = sFirstZsdCharValue;
                        oModel.setProperty("/l_key_char", sKeyCharValue);
                    }
                    if (bKeyCharWasEmpty && sFirstZsdCharValue) {
                        oModel.setProperty("/productAllocationObject", sFirstZsdCharValue);
                        sProductAllocationObject = sFirstZsdCharValue;
                    }
                    var oKeyCharCol = { name: "KEY_CHAR", label: "Key_Char" };
                    aColumns.splice(iVarCharIdx + 2, 0, oKeyCharCol);

                    aRows.forEach(function (oRow) {
                        oRow.VAR_CHAR = sProductAllocationObject || "";
                        oRow.VAR_CHAR_old = sProductAllocationObject || "";
                        oRow.KEY_CHAR = sKeyCharValue;
                        oRow.KEY_CHAR_old = sKeyCharValue;
                    });

                    that._oOriginalData = JSON.parse(JSON.stringify(aRows));
                    that._hasDeletedRows = false;
                    that._aDeletedRows = [];

                    var sTitle = oBundle.getText("tableDataTitle") + " (" + aRows.length + ")";

                    oModel.setProperty("/columns", aColumns);
                    oModel.setProperty("/rows", aRows);
                    oModel.setProperty("/rowCount", aRows.length || 1);
                    oModel.setProperty("/tableTitle", sTitle);
                    oModel.setProperty("/hasChanges", false);
                    oModel.setProperty("/editMode", false);
                    oModel.setProperty("/busy", false);

                    console.log("[DynamicTable] Tras GET - productAllocationObject:", oModel.getProperty("/productAllocationObject"), "| l_key_char:", oModel.getProperty("/l_key_char"));

                    var tBuildStart = performance.now();
                    that._buildTable(aColumns);
                    console.log("[Perf] _buildTable (construccion de la tabla en pantalla): " + Math.round(performance.now() - tBuildStart) +
                        " ms | columnas: " + aColumns.length + " | filas: " + ((oModel.getProperty("/rows") || []).length));

                    // Un nuevo GET siempre vuelve a modo lectura (ver arriba:
                    // /editMode = false), asi que cualquier lock que se tuviera
                    // de una edicion anterior sobre este mismo Allocation Object
                    // ya no aplica; se libera y se consulta el estado vigente
                    // (solo informativo, no intenta tomar locks).
                    // La consulta de estado espera a que termine la liberacion
                    // (incluida una ya iniciada por Cancel): si no, el GET puede
                    // adelantarse al DELETE y ver un lock que ya se esta borrando.
                    that._releaseAllHeldLocks().then(function () {
                        return that._refreshLockStatus(sProductAllocationObject);
                    }).then(function () {
                        console.log("[Perf] Carga completa de la tabla (OData + construccion + estado de locks): " +
                            Math.round(performance.now() - tLoadStart) + " ms");
                        if (typeof fnAfterSuccess === "function") {
                            fnAfterSuccess();
                        }
                    }).catch(function (oErr) {
                        // Sin estado de locks no se puede garantizar la
                        // exclusividad de edicion: se muestra el error y se
                        // regresa a pantalla 1 (no se permite continuar).
                        console.error("[Lock] CharcLockSet no disponible, se interrumpe la carga:", oErr);
                        MessageBox.error(oBundle.getText("msgLockServiceUnavailable"), {
                            actions: [MessageBox.Action.OK],
                            emphasizedAction: MessageBox.Action.OK,
                            onClose: function () {
                                that.getOwnerComponent().getRouter().navTo("RouteListReport", {}, true);
                            }
                        });
                    });
                },
                error: function (oError) {
                    oModel.setProperty("/busy", false);
                    var sMsg = oBundle.getText("msgReadError");
                    try {
                        var oResp = JSON.parse(oError.responseText);
                        sMsg = oResp.error.message.value || sMsg;
                    } catch (e) {}
                    MessageBox.error(sMsg);
                }
            });
        },

        _buildTable: function (aColumns) {
            var oTable = this.byId("idDynamicTable");
            if (!oTable) { return; }

            var that = this;

            var fnUpper = function (oEvent) {
                var oInput = oEvent.getSource();
                var sValue = oInput.getValue();
                var sUpper = sValue.toUpperCase();
                if (sValue !== sUpper) {
                    oInput.setValue(sUpper);
                }
                that._onFieldChange(oEvent);
            };

            var aVisibleColumns = aColumns.filter(function (oCol) {
                var sName = (oCol.name || "").toUpperCase();
                if (sName.indexOf("PROD") === 0 && sName.lastIndexOf("DESC") === sName.length - 4) { return false; }
                if (sName === "PRODUCTALLOCATIONOBJECTUUID" || sName === "VAR_CHAR" || sName === "KEY_CHAR") { return false; }
                return true;
            });

            oTable.destroyColumns();

            var sColWidth = "150px";

            // El scroll horizontal debe cubrir toda la tabla: la única columna fija
            // es el checkbox de selección (columna nativa de sap.ui.table), por lo
            // que no fijamos ninguna columna de datos.
            var iFixedCount = 0;

            jQuery.sap.log.info("Detail._buildTable: columns=" + JSON.stringify(aVisibleColumns.map(function(c){ return c.name; })) + " | iFixedCount=" + iFixedCount);

            var oDateFormat = DateFormat.getDateInstance({
                style: "medium"
            });

            var sConsumedQtyField = "";
            aVisibleColumns.forEach(function (oCol) {
                if ((oCol.label || "").toUpperCase().trim() === "CNSMD QTY") {
                    sConsumedQtyField = oCol.name;
                }
            });

            // Preload the "RoC" drop-down options from the same OData source (/ValueHelpSet)
            // used for the other F4 fields, into a dedicated named model shared by every row.
            var oRocCol = null;
            aVisibleColumns.forEach(function (oCol) {
                if (!oRocCol && (oCol.label || "").toUpperCase().trim() === "ROC") { oRocCol = oCol; }
            });
            if (oRocCol) {
                var sRocDataElement = "ZRFCUT_FIORI";

                var oRocOptionsModel = that.getView().getModel("rocOptions");
                if (!oRocOptionsModel) {
                    oRocOptionsModel = new JSONModel({ allItems: [], items: [] });
                    that.getView().setModel(oRocOptionsModel, "rocOptions");
                }
                var fnApplyRocOptions = function () {
                    var aAll = oRocOptionsModel.getProperty("/allItems") || [];
                    oRocOptionsModel.setProperty("/items", [{ Clave: "", Desc: "" }].concat(aAll));
                };
                // Cache de la lista ROC por division + objeto de asignacion + data
                // element: la lista no cambia entre GOs, asi que solo se pide al
                // backend la primera vez de cada combinacion en la sesion.
                var oRocDetailModel = that.getView().getModel("detailModel");
                var sRocCacheKey = [
                    (oRocDetailModel.getProperty("/division") || "").trim(),
                    oRocDetailModel.getProperty("/productAllocationObject") || oRocDetailModel.getProperty("/l_key_char") || "",
                    sRocDataElement
                ].join("|");
                that._oRocCache = that._oRocCache || {};
                var aRocCached = that._oRocCache[sRocCacheKey];
                if (aRocCached) {
                    console.log("[Perf] ValueHelp ROC tomado de cache (sin llamada al backend):", sRocCacheKey);
                    oRocOptionsModel.setSizeLimit(Math.max(aRocCached.length, 100));
                    oRocOptionsModel.setProperty("/allItems", aRocCached);
                    fnApplyRocOptions();
                } else {
                    that._loadValueHelp("*", "", oRocOptionsModel, sRocDataElement, null, function () {
                        fnApplyRocOptions();
                        var aRocLoaded = oRocOptionsModel.getProperty("/allItems") || [];
                        if (aRocLoaded.length > 0) { that._oRocCache[sRocCacheKey] = aRocLoaded; }
                    });
                }
            }

            aVisibleColumns.forEach(function (oCol) {
                var sFieldName = oCol.name;
                var sFieldUpper = sFieldName.toUpperCase();

                var bNonEditableText = false;
                
                var sLabelUpper = (oCol.label || "").toUpperCase().trim();
                var bNeverEditable = (sLabelUpper === "AVBL QTY" || sLabelUpper === "CNSMD QTY" ||
                                      sFieldUpper === "PRODUCTALLOCATIONOBJECT");

                var bNonEditableInput = (sFieldUpper === "PRODALLOCATIONACTIVATIONSTATUS" ||
                                         sFieldUpper === "PRODALLOCCHARCCONSTRAINTSTATUS");
                
                var bRocField = (sLabelUpper === "ROC");

                var bEditableField = (!bRocField && sFieldUpper === "ZZRFCUT") ||
                                      sFieldUpper === "PRODALLOCCHARCVALUECOMBNCMNT" ||
                                      sFieldUpper === "PRODUCTALLOCATIONQUANTITY";

                var bDateField = (sFieldUpper === "PRODALLOCPERDSTARTUTCDATE" ||
                                  sFieldUpper === "PRODALLOCPERIODENDUTCDATE");

                var bIsComment = (sFieldUpper === "PRODALLOCCHARCVALUECOMBNCMNT");
                var bIsRequired = !bNonEditableText && !bNeverEditable && !bNonEditableInput && !bIsComment;

                var oTemplate;
                if (bNonEditableText) {
                    oTemplate = new Text({ text: "{detailModel>" + sFieldName + "}", wrapping: false });
                } else if (bNeverEditable) {
                    oTemplate = new Input({
                        value: "{detailModel>" + sFieldName + "}",
                        editable: false
                    }).addStyleClass("sapUiSizeCompact");
                } else if (bDateField) {
                    var sDateFieldName = sFieldName;
                    var bEndDateAlwaysEditable = (sFieldUpper === "PRODALLOCPERIODENDUTCDATE");
                    var fnDateChange = (function (sField) {
                        return function (oEvent) {
                            var oDP = oEvent.getSource();
                            var sNewValue = oDP.getValue().replace(/-/g, "");
                            var oCtx = oDP.getBindingContext("detailModel");
                            if (oCtx) {
                                oCtx.getModel().setProperty(oCtx.getPath() + "/" + sField, sNewValue);
                            }
                            that._onFieldChange(oEvent);
                        };
                    }(sDateFieldName));
                    oTemplate = new DatePicker({
                        value: {
                            path: "detailModel>" + sFieldName,
                            formatter: function (vValue) {
                                if (!vValue) {
                                    return "";
                                }
                                var sValue = String(vValue);
                                if (/^\d{8}$/.test(sValue)) {
                                    return sValue.substring(0, 4) + "-" + sValue.substring(4, 6) + "-" + sValue.substring(6, 8);
                                }
                                return sValue;
                            }
                        },
                        valueFormat: "yyyy-MM-dd",
                        displayFormat: "medium",
                        placeholder: " ",
                        editable: bEndDateAlwaysEditable
                            ? "{= ${detailModel>/editMode} === true && ${detailModel>_lockedByOther} !== true }"
                            : "{= ${detailModel>/editMode} === true && ${detailModel>_isNew} === true }",
                        required: bEndDateAlwaysEditable ? true : "{= ${detailModel>_isNew} === true }",
                        valueState: "{= ${detailModel>_err_" + sFieldName + "} ? 'Error' : 'None' }",
                        change: fnDateChange,
                        liveChange: fnDateChange
                    }).addStyleClass("sapUiSizeCompact");
                } else if (bNonEditableInput) {
                    oTemplate = new Input({
                        value: "{detailModel>" + sFieldName + "}",
                        editable: false
                    }).addStyleClass("sapUiSizeCompact");
                } else if (bRocField) {
                    that._sRocField = sFieldName;
                    var bLockRocWhenConsumed = !!sConsumedQtyField;
                    oTemplate = new ComboBox({
                        value: "{detailModel>" + sFieldName + "}",
                        width: "100%",
                        showSecondaryValues: true,
                        valueState: "{= ${detailModel>_err_" + sFieldName + "} ? 'Error' : 'None' }",
                        enabled: bLockRocWhenConsumed ? {
                            parts: [
                                { path: "detailModel>/editMode" },
                                { path: "detailModel>" + sConsumedQtyField },
                                { path: "detailModel>_lockedByOther" }
                            ],
                            formatter: function (bEditMode, vConsumedQty, bLockedByOther) {
                                var fConsumedQty = parseFloat(String(vConsumedQty || "0").replace(/,/g, ""));
                                return bEditMode === true && !(fConsumedQty > 0) && bLockedByOther !== true;
                            }
                        } : "{= ${detailModel>/editMode} === true && ${detailModel>_lockedByOther} !== true }",
                        change: (function (sRocField) {
                            return function (oEvent) {
                                that._onRocChange(oEvent, sRocField);
                            };
                        }(sFieldName)),
                        items: {
                            path: "rocOptions>/items",
                            templateShareable: false,
                            template: new CoreListItem({
                                key: "{rocOptions>Clave}",
                                text: "{rocOptions>Clave}",
                                additionalText: "{rocOptions>Desc}"
                            })
                        }
                    }).addStyleClass("sapUiSizeCompact");
                } else if (bEditableField) {
                    var oInputCfg = {
                        value: "{detailModel>" + sFieldName + "}",
                        editable: "{= ${detailModel>/editMode} === true && ${detailModel>_lockedByOther} !== true }",
                        change: that._onFieldChange.bind(that),
                        liveChange: bIsComment ? that._onFieldChange.bind(that) : fnUpper
                    };
                    if (!bIsComment) {
                        oInputCfg.valueState = "{= ${detailModel>_err_" + sFieldName + "} ? 'Error' : 'None' }";
                        oInputCfg.required = true;
                    }
                    oTemplate = new Input(oInputCfg).addStyleClass("sapUiSizeCompact");
                } else {
                    var sVHField = sFieldName;
                    var sVHLabel = oCol.label || sFieldName;
                    oTemplate = new Input({
                        value: "{detailModel>" + sFieldName + "}",
                        editable: "{= ${detailModel>/editMode} === true && ${detailModel>_isNew} === true }",
                        required: "{= ${detailModel>_isNew} === true }",
                        valueState: "{= ${detailModel>_err_" + sFieldName + "} ? 'Error' : 'None' }",
                        showValueHelp: "{= ${detailModel>/editMode} === true && ${detailModel>_isNew} === true }",
                        valueHelpRequest: function (oEvent) {
                            that._onValueHelpRequest(oEvent, sVHField, sVHLabel);
                        },
                        change: that._onFieldChange.bind(that),
                        liveChange: bIsComment ? that._onFieldChange.bind(that) : fnUpper
                    }).addStyleClass("sapUiSizeCompact");
                }

                oTable.addColumn(new UIColumn({
                    width: "150px",
                    label: new Label({ text: oCol.label + (bIsRequired ? " *" : ""), wrapping: false }),
                    template: oTemplate,
                    resizable: true,
                    autoResizable: bRocField ? false : true
                }));
            });

            oTable.setFixedColumnCount(iFixedCount);
            oTable.setRowSettingsTemplate(new RowSettings({
                highlight: "{= ${detailModel>_overlapError} ? 'Error' : (${detailModel>_lockedByOther} ? 'Information' : 'None') }",
                highlightText: "{= ${detailModel>_lockedByOther} ? ${detailModel>_lockedByUser} : '' }"
            }));
            oTable.bindRows("detailModel>/rows");

            var oModel = this.getView().getModel("detailModel");
            oModel.attachPropertyChange(this._onModelPropertyChange, this);
        },

        _onModelPropertyChange: function (oEvent) {
            var sPath = oEvent.getParameter("path");
            if (sPath && sPath.indexOf("/rows") === 0) {
                var oModel = this.getView().getModel("detailModel");
                var aRows = oModel.getProperty("/rows");
                var bHasChanges = this._detectChanges(aRows);
                if (oModel.getProperty("/hasChanges") !== bHasChanges) {
                    oModel.setProperty("/hasChanges", bHasChanges);
                }
            }
        },

        onNavBack: function () {
            var oModel = this.getView().getModel("detailModel");
            if (oModel.getProperty("/hasChanges")) {
                var that = this;
                this._showUnsavedPopup(function () {
                    var oDetailModel = that.getView().getModel("detailModel");
                    oDetailModel.setProperty("/hasChanges", false);
                    oDetailModel.setProperty("/messageVisible", false);
                    oDetailModel.setProperty("/messageText", "");
                    oDetailModel.setProperty("/messageType", "None");
                    that._releaseAllHeldLocks();
                    that.getOwnerComponent().getRouter().navTo("RouteListReport", {}, true);
                });
                return;
            }
            this._doNavBack();
        },

        _doNavBack: function () {
            // Salir de la pantalla de detalle tambien libera explicitamente
            // todos los locks que esta sesion tenia tomados (ver onNavBack).
            this._releaseAllHeldLocks();
            var oModel = this.getView().getModel("detailModel");
            oModel.setProperty("/messageVisible", false);
            oModel.setProperty("/messageText", "");
            oModel.setProperty("/messageType", "None");
            var oHistory = History.getInstance();
            var sPreviousHash = oHistory.getPreviousHash();
            if (sPreviousHash !== undefined) {
                window.history.go(-1);
            } else {
                this.getOwnerComponent().getRouter().navTo("RouteListReport", {}, true);
            }
        },

        _showUnsavedPopup: function (fnOnAbandon, fnOnContinue) {
            if (this._bUnsavedPopupOpen) { return; }
            this._bUnsavedPopupOpen = true;
            var that = this;
            var oBundle = this.getView().getModel("i18n").getResourceBundle();
            var oDialog = new sap.m.Dialog({
                title: oBundle.getText("warningTitle"),
                type: "Message",
                state: "Warning",
                content: [new sap.m.Text({ text: oBundle.getText("msgUnsavedChanges") })],
                beginButton: new sap.m.Button({
                    text: oBundle.getText("continuarEdicion"),
                    press: function () {
                        oDialog.close();
                        if (fnOnContinue) { fnOnContinue(); }
                    }
                }),
                endButton: new sap.m.Button({
                    text: oBundle.getText("abandonar"),
                    type: "Reject",
                    press: function () { oDialog.close(); fnOnAbandon(); }
                }),
                afterClose: function () {
                    that._bUnsavedPopupOpen = false;
                    oDialog.destroy();
                }
            });
            oDialog.open();
        },

        onAddNewRow: function () {
            var oModel = this.getView().getModel("detailModel");
            var aRows = oModel.getProperty("/rows") || [];
            var aColumns = oModel.getProperty("/columns") || [];
            var sProductAllocationObject = oModel.getProperty("/productAllocationObject") || "";

            var oNewRow = {};
            aColumns.forEach(function (oCol) {
                oNewRow[oCol.name] = "";
                oNewRow[oCol.name + "_old"] = "";
            });

            oNewRow["PRODUCTALLOCATIONOBJECT"] = "";
            oNewRow["PRODUCTALLOCATIONOBJECT_old"] = "";
            oNewRow["VAR_CHAR"] = sProductAllocationObject;
            oNewRow["VAR_CHAR_old"] = sProductAllocationObject;
            var sKeyChar = oModel.getProperty("/l_key_char") || "";
            oNewRow["KEY_CHAR"] = sKeyChar;
            oNewRow["KEY_CHAR_old"] = sKeyChar;
            var bEn = this._getSapLang() === "en";
            var sDefStatus     = "Active";
            var sDefConstraint = bEn ? "Restricted Availablity" : "Disponibilidad restringida";
            oNewRow["PRODALLOCATIONACTIVATIONSTATUS"] = sDefStatus;
            oNewRow["PRODALLOCATIONACTIVATIONSTATUS_old"] = sDefStatus;
            oNewRow["PRODALLOCCHARCCONSTRAINTSTATUS"] = sDefConstraint;
            oNewRow["PRODALLOCCHARCCONSTRAINTSTATUS_old"] = sDefConstraint;
            oNewRow["ZZRFCUT"] = "";
            oNewRow["ZZRFCUT_old"] = "";
            oNewRow["_isNew"] = true;

            aRows.push(oNewRow);
            oModel.setProperty("/rows", aRows);

            var iNewRowCount = Math.min(aRows.length, 15);
            oModel.setProperty("/rowCount", iNewRowCount);

            oModel.setProperty("/hasChanges", true);

            this._oOriginalData.push(JSON.parse(JSON.stringify(oNewRow)));
        },

        onDeleteRows: function () {
            var oTable = this.byId("idDynamicTable");
            var aSelectedIndices = oTable.getSelectedIndices();

            if (aSelectedIndices.length === 0) {
                MessageToast.show(this.getView().getModel("i18n").getResourceBundle().getText("msgSelectItem"));
                return;
            }

            var oModel = this.getView().getModel("detailModel");
            var aRows = oModel.getProperty("/rows") || [];
            var aColumns = oModel.getProperty("/columns") || [];

            // Locate the consumed quantity field by its column label
            var sConsumedQtyField = "";
            aColumns.forEach(function (oCol) {
                if ((oCol.label || "").toUpperCase().trim() === "CNSMD QTY") {
                    sConsumedQtyField = oCol.name;
                }
            });

            // if (sConsumedQtyField) {
            //     for (var iSel = 0; iSel < aSelectedIndices.length; iSel++) {
            //         var oRow = aRows[aSelectedIndices[iSel]];
            //         var fConsumedQty = parseFloat(String(oRow[sConsumedQtyField] || "0").replace(/,/g, ""));
            //         if (!isNaN(fConsumedQty) && fConsumedQty > 0) {
            //             MessageBox.error(this.getView().getModel("i18n").getResourceBundle().getText("msgConsumeDetected"));
            //             return;
            //         }
            //     }
            // }

            aSelectedIndices.sort(function (a, b) { return b - a; });

            for (var i = 0; i < aSelectedIndices.length; i++) {
                var iIndex = aSelectedIndices[i];
                var oRowCopy = JSON.parse(JSON.stringify(aRows[iIndex]));
                aColumns.forEach(function (oCol) {
                    var sField = oCol.name;
                    var sOldKey = sField + "_old";
                    if (!oRowCopy[sOldKey]) {
                        oRowCopy[sOldKey] = oRowCopy[sField] || "";
                    }
                });
                if (!aRows[iIndex]._isNew) {
                    this._aDeletedRows.push({ rowIndex: iIndex, rowData: oRowCopy });
                }
                aRows.splice(iIndex, 1);
                if (this._oOriginalData && this._oOriginalData.length > iIndex) {
                    this._oOriginalData.splice(iIndex, 1);
                }
            }

            oModel.setProperty("/rows", aRows);

            var iNewRowCount = Math.min(aRows.length, 15);
            oModel.setProperty("/rowCount", iNewRowCount);

            oTable.clearSelection();

            this._hasDeletedRows = true;
            oModel.setProperty("/hasChanges", true);
        },

        onCopyRow: function () {
            var oTable = this.byId("idDynamicTable");
            var aSelectedIndices = oTable.getSelectedIndices();

            if (aSelectedIndices.length === 0) {
                MessageToast.show(this.getView().getModel("i18n").getResourceBundle().getText("msgSelectOneItem"));
                return;
            }

            if (aSelectedIndices.length > 1) {
                MessageToast.show(this.getView().getModel("i18n").getResourceBundle().getText("msgSelectOneItem"));
                return;
            }

            var oModel = this.getView().getModel("detailModel");
            var aRows = oModel.getProperty("/rows") || [];
            var iSelectedIndex = aSelectedIndices[0];
            var oSelectedRow = aRows[iSelectedIndex];

            var oNewRow = JSON.parse(JSON.stringify(oSelectedRow));

            var aColumns = oModel.getProperty("/columns") || [];
            aColumns.forEach(function (oCol) {
                var sLabel = (oCol.label || "").toLowerCase().trim();
                oNewRow[oCol.name + "_old"] = "";
                var sColUpper = (oCol.name || "").toUpperCase();
                if (sLabel === "avbl qty" || sLabel === "cnsmd qty" ||
                    sColUpper === "PRODUCTALLOCATIONOBJECT" ||
                    sColUpper === "PRODUCTALLOCATIONOBJECTUUID") {
                    oNewRow[oCol.name] = "";
                }
            });

            oNewRow["_isNew"] = true;

            aRows.push(oNewRow);
            oModel.setProperty("/rows", aRows);

            var iNewRowCount = Math.min(aRows.length, 15);
            oModel.setProperty("/rowCount", iNewRowCount);

            oTable.clearSelection();

            oModel.setProperty("/hasChanges", true);

            this._oOriginalData.push(JSON.parse(JSON.stringify(oNewRow)));
        },

        onOpenChangeStatusMenu: function (oEvent) {
            var oTable = this.byId("idDynamicTable");
            var aSelectedIndices = oTable.getSelectedIndices();
            var oBundle = this.getView().getModel("i18n").getResourceBundle();

            if (aSelectedIndices.length === 0) {
                MessageToast.show(oBundle.getText("msgSelectRows"));
                return;
            }

            var oButton = oEvent.getSource();
            if (!this._oStatusMenu) {
                var that = this;
                var bEnS = this._getSapLang() === "en";
                this._oStatusMenu = new sap.m.Menu({
                    title: oBundle.getText("changeStatusButton"),
                    items: [
                        new sap.m.MenuItem({ text: bEnS ? "Active"   : "Activos",  press: function () { that.onChangeStatus(bEnS ? "Active"   : "Activos");  } }),
                        new sap.m.MenuItem({ text: bEnS ? "Inactive" : "Inactivos", press: function () { that.onChangeStatus(bEnS ? "Inactive" : "Inactivos"); } })
                    ]
                });
                this.getView().addDependent(this._oStatusMenu);
            }
            this._oStatusMenu.openBy(oButton);
        },

        onChangeStatus: function (sEnglishValue) {
            var oTable = this.byId("idDynamicTable");
            var aSelectedIndices = oTable.getSelectedIndices();
            if (aSelectedIndices.length === 0) { return; }

            var oModel = this.getView().getModel("detailModel");
            aSelectedIndices.forEach(function (iIdx) {
                oModel.setProperty("/rows/" + iIdx + "/PRODALLOCATIONACTIVATIONSTATUS", sEnglishValue);
            });
            oModel.setProperty("/hasChanges", true);
        },

        onOpenChangeConstraintStatusMenu: function (oEvent) {
            var oTable = this.byId("idDynamicTable");
            var aSelectedIndices = oTable.getSelectedIndices();
            var oBundle = this.getView().getModel("i18n").getResourceBundle();

            if (aSelectedIndices.length === 0) {
                MessageToast.show(oBundle.getText("msgSelectRows"));
                return;
            }

            var oButton = oEvent.getSource();
            if (!this._oConstraintStatusMenu) {
                var that = this;
                var bEnC = this._getSapLang() === "en";
                this._oConstraintStatusMenu = new sap.m.Menu({
                    title: oBundle.getText("changeConstraintStatusButton"),
                    items: [
                        new sap.m.MenuItem({ text: bEnC ? "Unrestricted Availability" : "Disponibilidad no restringida",    press: that.onChangeConstraintStatus.bind(that) }),
                        new sap.m.MenuItem({ text: bEnC ? "Restricted Availablity"    : "Disponibilidad restringida",      press: that.onChangeConstraintStatus.bind(that) }),
                        new sap.m.MenuItem({ text: bEnC ? "No Availability"           : "Sin disponibilidad",              press: that.onChangeConstraintStatus.bind(that) }),
                        new sap.m.MenuItem({ text: bEnC ? "Not Relevant"              : "No relevante",                    press: that.onChangeConstraintStatus.bind(that) }),
                        new sap.m.MenuItem({ text: bEnC ? "As in Sequence Constraint" : "Como en restricci\u00f3n de secuencia", press: that.onChangeConstraintStatus.bind(that) })
                    ]
                });
                this.getView().addDependent(this._oConstraintStatusMenu);
            }
            this._oConstraintStatusMenu.openBy(oButton);
        },

        onChangeConstraintStatus: function (oEvent) {
            var oTable = this.byId("idDynamicTable");
            var aSelectedIndices = oTable.getSelectedIndices();
            if (aSelectedIndices.length === 0) { return; }

            var sNewStatus = oEvent.getSource().getText();
            var oModel = this.getView().getModel("detailModel");
            aSelectedIndices.forEach(function (iIdx) {
                oModel.setProperty("/rows/" + iIdx + "/PRODALLOCCHARCCONSTRAINTSTATUS", sNewStatus);
            });
            oModel.setProperty("/hasChanges", true);
        },

        onShowConsumption: function () {
            var oTable = this.byId("idDynamicTable");
            var aSelectedIndices = oTable.getSelectedIndices();
            var oBundle = this.getView().getModel("i18n").getResourceBundle();

            if (aSelectedIndices.length === 0) {
                MessageToast.show(oBundle.getText("msgSelectRows"));
                return;
            }

            if (aSelectedIndices.length > 1) {
                MessageBox.error(oBundle.getText("msgSelectExactlyOneItem"));
                return;
            }

            var oModel = this.getView().getModel("detailModel");
            var iSelectedIndex = aSelectedIndices[0];
            var oSelectedRow = oModel.getProperty("/rows/" + iSelectedIndex) || {};
            var aColumns = oModel.getProperty("/columns") || [];
            var sAllocationObject = "";
            for (var i = 0; i < aColumns.length && !sAllocationObject; i++) {
                var oCellMeta = (this._oCellKeys || {})[iSelectedIndex + "_" + aColumns[i].name] || {};
                sAllocationObject = oCellMeta.productallocationobject || "";
            }
            if (!sAllocationObject) {
                sAllocationObject = oSelectedRow.PRODUCTALLOCATIONOBJECT || oSelectedRow.productallocationobject || "";
            }

            if (!sAllocationObject) {
                MessageToast.show(oBundle.getText("msgSelectRows"));
                return;
            }

            if (!sap.ushell || !sap.ushell.Container) {
                MessageBox.error("La navegación a 'Show Consumption' solo está disponible dentro del Fiori Launchpad.");
                return;
            }

            // Se abre la pestaña nueva de forma SINCRONA, en el mismo gesto de
            // click del usuario, para evitar que el navegador bloquee el pop-up.
            // La URL se asigna luego, cuando el FLP la resuelve de forma asincrona.
            // La pestaña/ventana original NO se navega ni se recarga: sus datos
            // permanecen visibles tal como estaban.
            var oNewTab = window.open("", "_blank");

            sap.ushell.Container.getServiceAsync("CrossApplicationNavigation").then(function (oCrossAppNav) {
                return oCrossAppNav.hrefForExternal({
                    target: {
                        semanticObject: "OutboundDelivery",
                        action: "change"
                    },
                    params: {
                        productallocationobject: sAllocationObject
                    }
                }, true);
            }).then(function (sHref) {
                if (oNewTab) {
                    oNewTab.location.href = sHref;
                } else {
                    MessageBox.error(oBundle.getText("msgPopupBlocked"));
                }
            }).catch(function () {
                if (oNewTab) { oNewTab.close(); }
                MessageBox.error(oBundle.getText("msgShowConsumptionError"));
            });
        },

        onDownload: function () {
            var that = this;
            if (!this._oDownloadDialog) {
                var oCbDesc = new sap.m.CheckBox({ text: "With Descriptions", selected: false });
                var oRbgFormat = new sap.m.RadioButtonGroup({
                    columns: 1,
                    selectedIndex: 0,
                    buttons: [
                        new sap.m.RadioButton({ text: "As Spreadsheet (.xlsx)" }),
                        new sap.m.RadioButton({ text: "As Comma Separated Values File (.csv)" })
                    ]
                });
                this._oDownloadDialog = new sap.m.Dialog({
                    title: "Download Data",
                    contentWidth: "22rem",
                    content: [
                        new sap.m.VBox({
                            items: [oCbDesc, oRbgFormat]
                        }).addStyleClass("sapUiSmallMargin")
                    ],
                    beginButton: new sap.m.Button({
                        text: "OK",
                        type: "Emphasized",
                        press: function () {
                            var bWithDesc = oCbDesc.getSelected();
                            var sFormat = oRbgFormat.getSelectedIndex() === 0 ? "xlsx" : "csv";
                            that._oDownloadDialog.close();
                            that._executeDownload(sFormat, bWithDesc);
                        }
                    }),
                    endButton: new sap.m.Button({
                        text: "Cancel",
                        press: function () { that._oDownloadDialog.close(); }
                    })
                });
                this.getView().addDependent(this._oDownloadDialog);
            }
            this._oDownloadDialog.open();
        },

        _executeDownload: function (sFormat, bWithDesc) {
            var that = this;
            if (sFormat === "csv") {
                this._generateCsv(bWithDesc);
                return;
            }
            this._loadSheetJS().then(function (XLSX) {
                that._generateXlsx(XLSX, bWithDesc);
            }).catch(function (oError) {
                jQuery.sap.log.error("Could not load Excel library.", oError && (oError.message || oError.toString ? oError.toString() : ""));
                MessageToast.show("Excel library could not be loaded. Downloading CSV instead.");
                that._generateCsv(bWithDesc);
            });
        },

        _generateCsv: function (bWithDesc) {
            var oModel = this.getView().getModel("detailModel");
            var aColumns = this._getDownloadColumns(bWithDesc);
            var aRows = oModel.getProperty("/rows") || [];

            var aAoA = [
                ["Activation Status",  "Activation Status - Description"],
                ["01",                 "Inactive"],
                ["02",                 "Active"],
                [],
                ["Constraint Status",  "Constraint Status - Description"],
                ["01",                 "Unrestricted Availablity"],
                ["02",                 "Restricted Availablity"],
                ["03",                 "No Availability"],
                ["04",                 "Not Relevant"],
                ["05",                 "As in Sequence Constraint"],
                [],
                ["Delete CVC",         "Delete CVC - Description"],
                ["",                   "No Deletion"],
                ["1",                  "Standard Deletion"],
                []
            ];

            var aHeader = aColumns.map(function (oCol) { return oCol.label || oCol.name; });
            aAoA.push(aHeader);

            var that = this;
            aRows.forEach(function (oRow) {
                var aRow = aColumns.map(function (oCol) {
                    var v;
                    if (oCol.isStatusDesc) {
                        v = that._normalizeStatusFromExcel(oCol.sourceField, oRow[oCol.sourceField]);
                        if (v === null || v === undefined) { v = oRow[oCol.sourceField]; }
                    } else {
                        v = that._statusDescriptionToKey(oCol.name, oRow[oCol.name]);
                    }
                    return (v === undefined || v === null) ? "" : v;
                });
                aAoA.push(aRow);
            });

            var sSep = ";";
            var fnEscape = function (v) {
                var s = String(v == null ? "" : v);
                if (s.indexOf(sSep) !== -1 || s.indexOf("\"") !== -1 || s.indexOf("\n") !== -1 || s.indexOf("\r") !== -1) {
                    s = "\"" + s.replace(/"/g, "\"\"") + "\"";
                }
                return s;
            };
            var sCsv = aAoA.map(function (aRow) {
                return aRow.map(fnEscape).join(sSep);
            }).join("\r\n");

            // UTF-8 BOM so Excel detects encoding correctly
            var sContent = "\uFEFF" + sCsv;
            var oBlob = new Blob([sContent], { type: "text/csv;charset=utf-8;" });
            var sFileName = this._buildDownloadFileName("csv");
            var sUrl = URL.createObjectURL(oBlob);
            var oLink = document.createElement("a");
            oLink.href = sUrl;
            oLink.download = sFileName;
            document.body.appendChild(oLink);
            oLink.click();
            document.body.removeChild(oLink);
            URL.revokeObjectURL(sUrl);
        },

        _isProdDescColumn: function (oCol) {
            var sName = (oCol.name || "").toUpperCase();
            return sName.indexOf("PROD") === 0 && sName.lastIndexOf("DESC") === sName.length - 4;
        },

        _getDownloadColumns: function (bWithDesc) {
            var oModel = this.getView().getModel("detailModel");
            var aExcludedLabels = ["avbl qty", "cnsmd qty"];

            var aDownloadCols = (oModel.getProperty("/columns") || []).reduce(function (aAcc, oCol) {
                var sName = (oCol.name  || "").toUpperCase();
                var sLbl  = (oCol.label || "").toLowerCase().trim();
                var bProdDesc = this._isProdDescColumn(oCol);

                if (sName === "PRODUCTALLOCATIONOBJECTUUID" || sName === "VAR_CHAR" || sName === "KEY_CHAR") { return aAcc; }
                if (aExcludedLabels.indexOf(sLbl) !== -1) { return aAcc; }
                if (bProdDesc && !bWithDesc) { return aAcc; }

                var sLabel = oCol.label || oCol.name;
                if (bProdDesc) {
                    var oPreviousColumn = aAcc[aAcc.length - 1];
                    var sPreviousLabel = oPreviousColumn ? oPreviousColumn.label : sLabel;
                    sLabel = sPreviousLabel + " - Description";
                }

                aAcc.push({
                    name: oCol.name,
                    label: sLabel
                });

                return aAcc;
            }.bind(this), []);

            var iStatusIdx = -1;
            aDownloadCols.forEach(function (oCol, iIdx) {
                var sLbl = (oCol.label || "").toLowerCase().trim();
                var sName = (oCol.name || "").toUpperCase();
                if (iStatusIdx === -1 && (sLbl === "status" || sName === "PRODALLOCATIONACTIVATIONSTATUS")) {
                    iStatusIdx = iIdx;
                }
            });

            if (iStatusIdx >= 0) {
                aDownloadCols.splice(iStatusIdx, 0, { name: "Delete", label: "Delete" });
            } else {
                aDownloadCols.unshift({ name: "Delete", label: "Delete" });
            }

            // Insert a description column right after "Status" and right after
            // "Constraint Status", showing the description of the key to their left.
            // These extra columns are ignored when the file is uploaded back (see
            // _processUploadedRows: only the first column matching a given header
            // label is mapped).
            ["PRODALLOCATIONACTIVATIONSTATUS", "PRODALLOCCHARCCONSTRAINTSTATUS"].forEach(function (sSourceField) {
                var iIdx = -1;
                aDownloadCols.forEach(function (oCol, i) {
                    if (iIdx === -1 && (oCol.name || "").toUpperCase() === sSourceField) { iIdx = i; }
                });
                if (iIdx >= 0) {
                    aDownloadCols.splice(iIdx + 1, 0, {
                        name: aDownloadCols[iIdx].name,
                        label: aDownloadCols[iIdx].label,
                        isStatusDesc: true,
                        sourceField: sSourceField
                    });
                }
            });

            return aDownloadCols;
        },

        _loadSheetJS: function () {
            var sSrc = "https://cdn.jsdelivr.net/npm/xlsx-js-style@1.2.0/dist/xlsx.bundle.js";
            var fnIsValidXlsx = function (o) {
                return !!o && typeof o.read === "function";
            };
            return new Promise(function (resolve, reject) {
                if (fnIsValidXlsx(window.XLSX)) { resolve(window.XLSX); return; }

                // window.XLSX may exist but be a broken/stale stub (e.g. left over from a
                // previous failed/partial load). Discard it and force a fresh script load.
                if (window.XLSX) {
                    console.warn("[UploadExcel] window.XLSX existe pero es invalido (falta .read). Recargando SheetJS.");
                    delete window.XLSX;
                }
                Array.prototype.slice.call(document.querySelectorAll('script[src="' + sSrc + '"]'))
                    .forEach(function (oOld) { oOld.parentNode.removeChild(oOld); });

                var oScript = document.createElement("script");
                oScript.src = sSrc;
                oScript.onload = function () {
                    if (fnIsValidXlsx(window.XLSX)) {
                        resolve(window.XLSX);
                    } else {
                        reject(new Error("SheetJS script loaded but XLSX object is not available."));
                    }
                };
                oScript.onerror = function () { reject(new Error("SheetJS script could not be loaded from CDN.")); };
                document.head.appendChild(oScript);
            });
        },

        _buildDownloadFileName: function (sExt) {
            var oModel = this.getView().getModel("detailModel");
            var sObj = oModel.getProperty("/productAllocationObject") || "data";
            var d = new Date();
            var pad = function (n) { return ("0" + n).slice(-2); };
            var sTs = d.getFullYear() + pad(d.getMonth() + 1) + pad(d.getDate()) +
                      pad(d.getHours()) + pad(d.getMinutes()) + pad(d.getSeconds());
            return sObj + "_" + sTs + "." + sExt;
        },

        _generateXlsx: function (XLSX, bWithDesc) {
            var oModel = this.getView().getModel("detailModel");
            var aColumns = this._getDownloadColumns(bWithDesc);
            var aRows = oModel.getProperty("/rows") || [];

            // First 15 reference lines (lines 1-14 with content, line 15 blank)
            var aAoA = [
                ["Activation Status",  "Activation Status - Description"],
                ["01",                 "Inactive"],
                ["02",                 "Active"],
                [],
                ["Constraint Status",  "Constraint Status - Description"],
                ["01",                 "Unrestricted Availablity"],
                ["02",                 "Restricted Availablity"],
                ["03",                 "No Availability"],
                ["04",                 "Not Relevant"],
                ["05",                 "As in Sequence Constraint"],
                [],
                ["Delete CVC",         "Delete CVC - Description"],
                ["",                   "No Deletion"],
                ["1",                  "Standard Deletion"],
                []
            ];

            // Column headers from table
            var aHeader = aColumns.map(function (oCol) { return oCol.label || oCol.name; });
            aAoA.push(aHeader);

            // Data rows
            var that = this;
            aRows.forEach(function (oRow) {
                var aRow = aColumns.map(function (oCol) {
                    var v;
                    if (oCol.isStatusDesc) {
                        v = that._normalizeStatusFromExcel(oCol.sourceField, oRow[oCol.sourceField]);
                        if (v === null || v === undefined) { v = oRow[oCol.sourceField]; }
                    } else {
                        v = that._statusDescriptionToKey(oCol.name, oRow[oCol.name]);
                    }
                    return (v === undefined || v === null) ? "" : v;
                });
                aAoA.push(aRow);
            });

            var oWs = XLSX.utils.aoa_to_sheet(aAoA);

            // Apply font Aptos Narrow size 11 to every cell
            var oFontStyle = { font: { name: "Aptos Narrow", sz: 11 } };
            var oRange = XLSX.utils.decode_range(oWs["!ref"]);

            // Column widths: double the Excel default (8.43 ch -> ~17 ch)
            var aCols = [];
            for (var c = oRange.s.c; c <= oRange.e.c; c++) {
                aCols.push({ wch: 17 });
            }
            oWs["!cols"] = aCols;
            for (var R = oRange.s.r; R <= oRange.e.r; R++) {
                for (var C = oRange.s.c; C <= oRange.e.c; C++) {
                    var sAddr = XLSX.utils.encode_cell({ r: R, c: C });
                    var oCell = oWs[sAddr];
                    if (!oCell) {
                        oWs[sAddr] = { t: "s", v: "", s: oFontStyle };
                    } else {
                        oCell.s = Object.assign({}, oCell.s || {}, oFontStyle);
                    }
                }
            }

            var oWb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(oWb, oWs, "Data");
            var sFileName = this._buildDownloadFileName("xlsx");
            XLSX.writeFile(oWb, sFileName);
        },

        onUpload: function () {
            var that = this;
            if (!this._oUploadInput) {
                var oInput = document.createElement("input");
                oInput.type = "file";
                oInput.accept = ".xlsx,.xls";
                oInput.style.display = "none";
                oInput.addEventListener("change", function (e) {
                    var oFile = e.target.files && e.target.files[0];
                    if (oFile) { that._onUploadFileSelected(oFile); }
                    oInput.value = "";
                });
                document.body.appendChild(oInput);
                this._oUploadInput = oInput;
            }
            this._oUploadInput.click();
        },

        _onUploadFileSelected: function (oFile) {
            var that = this;
            this._loadSheetJS().then(function (XLSX) {
                var oReader = new FileReader();
                oReader.onload = function (e) {
                    try {
                        var oData = new Uint8Array(e.target.result);
                        var oWb = XLSX.read(oData, { type: "array", cellDates: true });
                        var sFirstSheet = oWb.SheetNames[0];
                        var oWs = oWb.Sheets[sFirstSheet];
                        var aAoA = XLSX.utils.sheet_to_json(oWs, { header: 1, defval: "", blankrows: true });
                        that._processUploadedRows(aAoA);
                    } catch (err) {
                        MessageBox.error("Error reading Excel file: " + err.message);
                    }
                };
                oReader.onerror = function () {
                    MessageBox.error("Could not read the selected file.");
                };
                oReader.readAsArrayBuffer(oFile);
            }).catch(function () {
                MessageBox.error("Could not load Excel library.");
            });
        },

        _processUploadedRows: function (aAoA) {
            var oModel = this.getView().getModel("detailModel");
            var sProductAllocationObject = oModel.getProperty("/productAllocationObject") || "";
            var oControllerForReload = this;
            var oBundle = this.getView().getModel("i18n").getResourceBundle();
            var fnReloadAfterError = function () {
                console.log("[UploadExcel] Validación fallida, re-lanzando OData /DynamicFieldSet para refrescar pantalla.");
                oModel.setProperty("/busy", true);
                oControllerForReload._loadDynamicFields(sProductAllocationObject);
            };

            // Skip first 15 reference lines, header is row 16 (index 15), data starts row 17 (index 16)
            if (!aAoA || aAoA.length < 16) {
                MessageBox.error("Invalid file structure. Expected the same layout as the downloaded template.");
                fnReloadAfterError();
                return;
            }
            var aHeader = aAoA[15] || [];
            var aDataRows = aAoA.slice(16).filter(function (aRow) {
                return aRow && aRow.some(function (v) { return v !== "" && v !== null && v !== undefined; });
            });

            if (aDataRows.length === 0) {
                MessageToast.show("No data rows found in file.");
                return;
            }

            var aColumns = oModel.getProperty("/columns") || [];

            // Map header label -> column index in header array. If a label appears more than
            // once (e.g. the "Status"/"Constraint Status" description columns added on
            // download, which repeat the same header as the technical key column to their
            // left), only the first occurrence is kept; later duplicates are ignored.
            var oLabelToHeaderIdx = {};
            aHeader.forEach(function (sLbl, i) {
                var sHeaderLabel = String(sLbl == null ? "" : sLbl).toLowerCase().trim();
                if (sHeaderLabel && sHeaderLabel.lastIndexOf(" - description") !== sHeaderLabel.length - 14) {
                    if (oLabelToHeaderIdx[sHeaderLabel] === undefined) {
                        oLabelToHeaderIdx[sHeaderLabel] = i;
                    }
                }
            });
            var iDeleteCol = oLabelToHeaderIdx["delete"];

            // Validate header labels match what is expected (same exclusions as download)
            var aExpectedLabels = aColumns.filter(function (oCol) {
                var sName = (oCol.name  || "").toUpperCase();
                var sLbl  = (oCol.label || "").toLowerCase().trim();
                if (sName === "PRODUCTALLOCATIONOBJECTUUID" || sName === "VAR_CHAR" || sName === "KEY_CHAR") { return false; }
                if (sLbl === "avbl qty" || sLbl === "cnsmd qty") { return false; }
                if (this._isProdDescColumn(oCol)) { return false; }
                return !!sLbl;
            }.bind(this)).map(function (oCol) { return (oCol.label || "").toLowerCase().trim(); });
            aExpectedLabels.push("delete");

            var aFileLabels = Object.keys(oLabelToHeaderIdx);
            var bLabelsOk = aExpectedLabels.length === aFileLabels.length &&
                aExpectedLabels.every(function (s) { return oLabelToHeaderIdx[s] !== undefined; });
            if (!bLabelsOk) {
                MessageBox.error("ERROR!: labels in file", { actions: ["OK"] });
                fnReloadAfterError();
                return;
            }

            // "Allocation Object" (PRODUCTALLOCATIONOBJECT) is a row-level UUID assigned by the
            // backend, unique per existing row (NOT the screen identifier stored in VAR_CHAR /
            // "/productAllocationObject"). Every row built from the uploaded file is, at this point,
            // only a *candidate*: it may later be matched against an existing row (in which case the
            // existing row's own UUID is kept untouched, see the merge logic below) or end up as a
            // genuinely new/unmatched row. A genuinely new row can never legitimately carry another
            // row's UUID (e.g. a stale value left over from copy/pasting a template row), so this
            // column is always left blank on the candidate here, regardless of whatever value the
            // file cell contains.

            var bEn = this._getSapLang() === "en";
            var sDefStatus     = "Active";
            var sDefConstraint = bEn ? "As in Sequence Constraint" : "Como en restricci\u00f3n de secuencia";

            var aExistingRows = oModel.getProperty("/rows") || [];

            // Identify date fields up front
            var oDateFieldSet = {};
            var sQuotaQtyField = null;
            var sConsumedQtyField = null;
            var sRocField = null;
            var sCommentField = null;
            aColumns.forEach(function (oCol) {
                var u = (oCol.name || "").toUpperCase();
                var sLabelUpper = (oCol.label || "").toUpperCase().trim();
                if (u === "PRODALLOCPERDSTARTUTCDATE" || u === "PRODALLOCPERIODENDUTCDATE") {
                    oDateFieldSet[oCol.name] = true;
                }
                if (sLabelUpper === "QUOTA QTY") { sQuotaQtyField = oCol.name; }
                if (sLabelUpper === "CNSMD QTY") { sConsumedQtyField = oCol.name; }
                if (sLabelUpper === "ROC") { sRocField = oCol.name; }
                if (sLabelUpper === "COMMENT" || u === "PRODALLOCCHARCVALUECOMBNCMNT") { sCommentField = oCol.name; }
            });

            // Robust date parser: accepts Date, number (Excel serial), or string in common formats.
            // Returns "yyyymmdd" if valid, "" if input is empty, null if invalid.
            var fnParseDateCell = function (v) {
                if (v === undefined || v === null || v === "") { return ""; }
                var d = null;
                if (v instanceof Date) {
                    d = v;
                } else if (typeof v === "number") {
                    var n = Math.round(v);
                    if (n >= 18000101 && n <= 22001231) {
                        // yyyymmdd numeric
                        var ny = Math.floor(n / 10000);
                        var nm = Math.floor((n % 10000) / 100);
                        var nd = n % 100;
                        d = new Date(Date.UTC(ny, nm - 1, nd));
                        if (d.getUTCFullYear() !== ny || (d.getUTCMonth() + 1) !== nm || d.getUTCDate() !== nd) { return null; }
                    } else if (n >= 1 && n <= 2958465) {
                        // Excel serial date (days since 1899-12-30)
                        var iEpoch = Date.UTC(1899, 11, 30);
                        d = new Date(iEpoch + n * 86400000);
                    } else {
                        return null;
                    }
                } else {
                    var s = String(v).trim();
                    if (!s) { return ""; }
                    var m;
                    if ((m = s.match(/^(\d{4})(\d{2})(\d{2})$/))) {
                        d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
                        if (d.getUTCFullYear() !== +m[1] || (d.getUTCMonth() + 1) !== +m[2] || d.getUTCDate() !== +m[3]) { return null; }
                    } else if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/))) {
                        d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
                        if (d.getUTCFullYear() !== +m[1] || (d.getUTCMonth() + 1) !== +m[2] || d.getUTCDate() !== +m[3]) { return null; }
                    } else if ((m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/))) {
                        d = new Date(Date.UTC(+m[3], +m[2] - 1, +m[1]));
                        if (d.getUTCFullYear() !== +m[3] || (d.getUTCMonth() + 1) !== +m[2] || d.getUTCDate() !== +m[1]) { return null; }
                    } else {
                        var t = Date.parse(s);
                        if (isNaN(t)) { return null; }
                        d = new Date(t);
                    }
                }
                if (!d || isNaN(d.getTime())) { return null; }
                var yyyy = String(d.getUTCFullYear());
                var mm = ("0" + (d.getUTCMonth() + 1)).slice(-2);
                var dd = ("0" + d.getUTCDate()).slice(-2);
                return yyyy + mm + dd;
            };

            // Build candidate new rows (not yet pushed)
            var bInvalidDate = false;
            var sInvalidDateRow = "";
            var bInvalidStatus = false;
            var oController = this;
            var aCandidateRows = aDataRows.map(function (aXlsxRow, iDataIdx) {
                var oNewRow = {};
                oNewRow._excelLine = iDataIdx + 17;
                aColumns.forEach(function (oCol) {
                    oNewRow[oCol.name] = "";
                    oNewRow[oCol.name + "_old"] = "";
                });
                oNewRow["PRODUCTALLOCATIONOBJECT"] = "";
                oNewRow["PRODUCTALLOCATIONOBJECT_old"] = "";
                oNewRow["VAR_CHAR"] = sProductAllocationObject;
                oNewRow["VAR_CHAR_old"] = sProductAllocationObject;
                oNewRow["KEY_CHAR"] = oController.getView().getModel("detailModel").getProperty("/l_key_char") || "";
                oNewRow["KEY_CHAR_old"] = oNewRow["KEY_CHAR"];
                oNewRow["PRODALLOCATIONACTIVATIONSTATUS"] = sDefStatus;
                oNewRow["PRODALLOCATIONACTIVATIONSTATUS_old"] = sDefStatus;
                oNewRow["PRODALLOCCHARCCONSTRAINTSTATUS"] = sDefConstraint;
                oNewRow["PRODALLOCCHARCCONSTRAINTSTATUS_old"] = sDefConstraint;
                oNewRow["ZZRFCUT"] = "08";
                oNewRow["ZZRFCUT_old"] = "08";
                oNewRow["_isNew"] = true;
                oNewRow._deleteFlag = (iDeleteCol !== undefined) ? String(aXlsxRow[iDeleteCol] || "").trim() : "";

                aColumns.forEach(function (oCol) {
                    if (oController._isProdDescColumn(oCol)) { return; }
                    var sLbl = (oCol.label || "").toLowerCase().trim();
                    if (!sLbl) { return; }
                    var iIdx = oLabelToHeaderIdx[sLbl];
                    if (iIdx === undefined) { return; }
                    var v = aXlsxRow[iIdx];
                    if (v === undefined || v === null || v === "") { return; }
                    var sVal;
                    var sFieldUpper = (oCol.name || "").toUpperCase();
                    if (oDateFieldSet[oCol.name]) {
                        var sParsed = fnParseDateCell(v);
                        if (sParsed === null) {
                            if (!oNewRow._deleteFlag) {
                                bInvalidDate = true;
                                if (!sInvalidDateRow) { sInvalidDateRow = oNewRow._excelLine; }
                                console.log("[UploadExcel] Fecha invalida en linea", oNewRow._excelLine, ", columna:", oCol.name, ", valor:", v);
                            }
                            sVal = "";
                        } else { sVal = sParsed; }
                    } else if (sFieldUpper === "PRODALLOCATIONACTIVATIONSTATUS" || sFieldUpper === "PRODALLOCCHARCCONSTRAINTSTATUS") {
                        var sNormalized = oController._normalizeStatusFromExcel(sFieldUpper, v);
                        if (sNormalized === null) {
                            if (!oNewRow._deleteFlag) { bInvalidStatus = true; }
                            sVal = String(v).trim();
                        } else { sVal = sNormalized; }
                        oNewRow["_has" + sFieldUpper] = true;
                    } else if (sFieldUpper === "PRODUCTALLOCATIONOBJECT") {
                        // Always blank on the candidate itself (see comment above): if this row
                        // later matches an existing one, the existing row's own UUID is preserved
                        // by the merge logic further below, untouched by this candidate value.
                        sVal = "";
                    } else {
                        sVal = String(v).trim();
                    }
                    oNewRow[oCol.name] = sVal;
                    oNewRow[oCol.name + "_old"] = sVal;
                });
                return oNewRow;
            });

            if (bInvalidDate) {
                MessageBox.error("ERROR! Dates in file! Row: " + sInvalidDateRow, { actions: ["OK"] });
                fnReloadAfterError();
                return;
            }

            if (bInvalidStatus) {
                MessageBox.error("ERROR! Status / Constraint Status values in file are invalid. Use one of the keys or descriptions listed in the reference lines 1-10.", { actions: ["OK"] });
                fnReloadAfterError();
                return;
            }

            // Identify date fields for key/match and range validation
            var sStartField = null, sEndField = null;
            aColumns.forEach(function (oCol) {
                var u = oCol.name.toUpperCase();
                if (u === "PRODALLOCPERDSTARTUTCDATE") { sStartField = oCol.name; }
                if (u === "PRODALLOCPERIODENDUTCDATE")  { sEndField   = oCol.name; }
            });
            var fnNormDate = function (s) {
                if (!s) { return ""; }
                var str = String(s).trim();
                if (/^\d{8}$/.test(str)) {
                    return str.substring(0, 4) + "-" + str.substring(4, 6) + "-" + str.substring(6, 8);
                }
                return str;
            };

            // Compute key fields (same rule as _hasDateOverlap / Save validation)
            var aKeyFields = this._getOverlapKeyFields(aColumns);

            // Build match key = keyFields + normalized start + normalized end
            var fnMatchKey = function (oRow) {
                var aParts = aKeyFields.map(function (f) {
                    var v = oRow[f];
                    return String(v == null ? "" : v).trim();
                });
                aParts.push(sStartField ? fnNormDate(oRow[sStartField]) : "");
                aParts.push(sEndField   ? fnNormDate(oRow[sEndField])   : "");
                return aParts.join("|");
            };

            // Build update key = keyFields + normalized start (used to allow End Date changes)
            var fnUpdateKey = function (oRow) {
                var aParts = aKeyFields.map(function (f) {
                    var v = oRow[f];
                    return String(v == null ? "" : v).trim();
                });
                aParts.push(sStartField ? fnNormDate(oRow[sStartField]) : "");
                return aParts.join("|");
            };

            // Separate delete markers from regular candidates
            var aDeleteCandidates = [];
            var aNonDeleteCandidates = [];
            aCandidateRows.forEach(function (oCand) {
                if (oCand._deleteFlag) { aDeleteCandidates.push(oCand); }
                else { aNonDeleteCandidates.push(oCand); }
            });

            var oControllerForDelete = this;
            var fnContinueUploadBody = function () {
            // Process Delete column: existing rows go to _aDeletedRows and are removed;
            // non-existing rows are added to _aDeletedRows as if added then deleted.
            var aDeletedExistingIndices = [];
            var oOriginalByKey = {};
            aExistingRows.forEach(function (oRow, iIdx) {
                var k = fnMatchKey(oRow);
                if (!oOriginalByKey[k]) { oOriginalByKey[k] = iIdx; }
            });

            var oController = oControllerForDelete;

            // Block delete markers that target existing rows with consumed quantity
            var bDeleteConsumedError = false;
            var iConsumeDetectedExcelLine = -1;
            if (sConsumedQtyField) {
                aDeleteCandidates.forEach(function (oCand) {
                    if (bDeleteConsumedError) { return; }
                    var k = fnMatchKey(oCand);
                    var iMatchedIdx = oOriginalByKey[k];
                    if (iMatchedIdx !== undefined) {
                        var fConsumedQty = parseFloat(String(aExistingRows[iMatchedIdx][sConsumedQtyField] || "0").replace(/,/g, ""));
                        if (!isNaN(fConsumedQty) && fConsumedQty > 0) {
                            bDeleteConsumedError = true;
                            iConsumeDetectedExcelLine = oCand._excelLine;
                        }
                    }
                });
            }
            if (bDeleteConsumedError) {
                var sConsumeMsg = oBundle.getText("msgConsumeDetected");
                if (iConsumeDetectedExcelLine !== -1) {
                    sConsumeMsg += " - Excel line: " + iConsumeDetectedExcelLine;
                }
                MessageBox.error(sConsumeMsg);
                fnReloadAfterError();
                return;
            }

            aDeleteCandidates.forEach(function (oCand) {
                var k = fnMatchKey(oCand);
                var iMatchedIdx = oOriginalByKey[k];
                if (iMatchedIdx !== undefined) {
                    var oRowCopy = JSON.parse(JSON.stringify(aExistingRows[iMatchedIdx]));
                    aColumns.forEach(function (oCol) {
                        var sField = oCol.name;
                        var sOldKey = sField + "_old";
                        if (oRowCopy[sOldKey] === undefined || oRowCopy[sOldKey] === null || oRowCopy[sOldKey] === "") {
                            oRowCopy[sOldKey] = oRowCopy[sField] || "";
                        }
                    });
                    oController._aDeletedRows.push({ rowIndex: iMatchedIdx, rowData: oRowCopy });
                    aDeletedExistingIndices.push(iMatchedIdx);
                } else {
                    oController._aDeletedRows.push({ rowIndex: -1, rowData: JSON.parse(JSON.stringify(oCand)) });
                }
            });

            if (aDeleteCandidates.length > 0) {
                oController._hasDeletedRows = true;
                // Remove deleted existing rows from original data snapshot to keep indices aligned
                if (!oController._oOriginalData) { oController._oOriginalData = []; }
                aDeletedExistingIndices.sort(function (a, b) { return b - a; }).forEach(function (iIdx) {
                    oController._oOriginalData.splice(iIdx, 1);
                });
                console.log("[UploadExcel] Delete match summary:", {
                    deleteMarkedRows: aDeleteCandidates.length,
                    matchedExistingRows: aDeletedExistingIndices.length,
                    addedThenDeleted: aDeleteCandidates.length - aDeletedExistingIndices.length
                });
            }

            // Per-row date range validation: end date must be after start date
            if (sStartField && sEndField) {
                var bRangeError = false;
                var sRangeErrorRow = "";
                aNonDeleteCandidates.forEach(function (oRow) {
                    if (bRangeError) { return; }
                    var s = fnNormDate(oRow[sStartField]);
                    var e = fnNormDate(oRow[sEndField]);
                    if (s && e && e < s) {
                        bRangeError = true;
                        sRangeErrorRow = oRow._excelLine;
                        console.log("[UploadExcel] Rango de fechas invalido en linea", oRow._excelLine, ", inicio:", s, ", fin:", e);
                    }
                });
                if (bRangeError) {
                    MessageBox.error("ERROR! Dates in file! Row: " + sRangeErrorRow, { actions: ["OK"] });
                    fnReloadAfterError();
                    return;
                }
            }

            // Try to merge each candidate into an existing row with identical match key.
            // If matched: copy non-key (and non-date) field values from candidate into existing,
            // and remove the candidate from the new-rows list.
            var aDeletedSet = {};
            aDeletedExistingIndices.forEach(function (iIdx) { aDeletedSet[iIdx] = true; });
            var aWorkingRows = JSON.parse(JSON.stringify(aExistingRows.filter(function (oRow, iIdx) { return !aDeletedSet[iIdx]; })));
            var oExistingByKey = {};
            var oExistingByUpdateKey = {};
            aWorkingRows.forEach(function (oRow, iIdx) {
                var k = fnMatchKey(oRow);
                if (!oExistingByKey[k]) { oExistingByKey[k] = iIdx; }
                var kUpd = fnUpdateKey(oRow);
                if (!oExistingByUpdateKey[kUpd]) { oExistingByUpdateKey[kUpd] = iIdx; }
            });

            var aRemainingCandidates = [];
            var aUpdatedDuplicateLogs = [];
            var iUpdatedCount = 0;
            aNonDeleteCandidates.forEach(function (oCand) {
                var k = fnMatchKey(oCand);
                var kUpd = "";
                var iIdx = oExistingByKey[k];
                if (iIdx === undefined && sStartField) {
                    kUpd = fnUpdateKey(oCand);
                    iIdx = oExistingByUpdateKey[kUpd];
                }
                if (iIdx !== undefined) {
                    var oTarget = aWorkingRows[iIdx];
                    var aUpdatedFields = [];
                    // If matched by start+key (not exact end), allow updating End Date
                    if (kUpd && sEndField && oCand[sEndField]) {
                        oTarget[sEndField] = oCand[sEndField];
                        aUpdatedFields.push("End Date");
                    }
                    if (sQuotaQtyField && oCand[sQuotaQtyField] !== undefined) {
                        oTarget[sQuotaQtyField] = oCand[sQuotaQtyField];
                        aUpdatedFields.push("Quota Qty");
                    }
                    if (sRocField && oCand[sRocField] !== undefined) {
                        var fTargetConsumedQty = sConsumedQtyField ?
                            parseFloat(String(oTarget[sConsumedQtyField] || "0").replace(/,/g, "")) : 0;
                        var bRocEditable = !(fTargetConsumedQty > 0);
                        if (bRocEditable) {
                            oTarget[sRocField] = oCand[sRocField];
                            aUpdatedFields.push("RoC");
                        }
                    }
                    if (sCommentField && oCand[sCommentField] !== undefined) {
                        oTarget[sCommentField] = oCand[sCommentField];
                        aUpdatedFields.push("Comment");
                    }
                    if (oCand["_hasPRODALLOCATIONACTIVATIONSTATUS"]) {
                        oTarget["PRODALLOCATIONACTIVATIONSTATUS"] = oCand["PRODALLOCATIONACTIVATIONSTATUS"];
                        aUpdatedFields.push("Status");
                    }
                    if (oCand["_hasPRODALLOCCHARCCONSTRAINTSTATUS"]) {
                        oTarget["PRODALLOCCHARCCONSTRAINTSTATUS"] = oCand["PRODALLOCCHARCCONSTRAINTSTATUS"];
                        aUpdatedFields.push("Constraint Status");
                    }
                    aUpdatedDuplicateLogs.push({
                        excelLine: oCand._excelLine,
                        tableRow: iIdx + 1,
                        updatedFields: aUpdatedFields,
                        matchKey: kUpd || k
                    });
                    iUpdatedCount++;
                } else {
                    aRemainingCandidates.push(oCand);
                }
            });
            console.log("[UploadExcel] Duplicate match summary:", {
                excelRows: aNonDeleteCandidates.length,
                existingRows: aWorkingRows.length,
                updatedDuplicates: aUpdatedDuplicateLogs.length,
                newRows: aRemainingCandidates.length,
                keyFields: aKeyFields,
                startField: sStartField || "",
                endField: sEndField || ""
            });
            if (aUpdatedDuplicateLogs.length > 0) {
                console.log("[UploadExcel] Duplicate lines updated:", aUpdatedDuplicateLogs);
            } else {
                console.log("[UploadExcel] No duplicate lines matched. Sample keys:", {
                    excel: aNonDeleteCandidates.slice(0, 5).map(function (oRow) {
                        return { excelLine: oRow._excelLine, matchKey: fnMatchKey(oRow) };
                    }),
                    existing: aWorkingRows.slice(0, 5).map(function (oRow, iIdx) {
                        return { tableRow: iIdx + 1, matchKey: fnMatchKey(oRow) };
                    })
                });
            }

            // Date overlap validation across existing + remaining new candidates
            var aAllRows = aWorkingRows.concat(aRemainingCandidates);
            var sOverlapDetail = oControllerForDelete._hasDateOverlap(aAllRows, aColumns);
            if (sOverlapDetail) {
                MessageBox.error("ERROR! Dates in file!" + sOverlapDetail, { actions: ["OK"] });
                fnReloadAfterError();
                return;
            }

            if (sQuotaQtyField && sConsumedQtyField) {
                var bQuotaConsumedError = aAllRows.some(function (oRow) {
                    var fQuotaQty = parseFloat(String(oRow[sQuotaQtyField] || "0").replace(/,/g, ""));
                    var fConsumedQty = parseFloat(String(oRow[sConsumedQtyField] || "0").replace(/,/g, ""));
                    return !isNaN(fQuotaQty) && !isNaN(fConsumedQty) && fQuotaQty < fConsumedQty;
                });
                if (bQuotaConsumedError) {
                    MessageBox.error("Quota Qty must be greater than or equal to Cnsmd QTy.");
                    fnReloadAfterError();
                    return;
                }
            }

            // Validation passed: commit rows
            if (!oControllerForDelete._oOriginalData) { oControllerForDelete._oOriginalData = []; }
            var aRows = aWorkingRows;
            aRemainingCandidates.forEach(function (oNewRow) {
                aRows.push(oNewRow);
                oControllerForDelete._oOriginalData.push(JSON.parse(JSON.stringify(oNewRow)));
            });

            oModel.setProperty("/rows", aRows);
            var iNewRowCount = Math.min(aRows.length, 15);
            oModel.setProperty("/rowCount", iNewRowCount);
            oModel.setProperty("/hasChanges", true);

            var sDeleteMsg = aDeleteCandidates.length > 0 ? (aDeleteCandidates.length + " row(s) marked for deletion, ") : "";
            var sMsg = sDeleteMsg + aRemainingCandidates.length + " new row(s) loaded and " +
                iUpdatedCount + " duplicate row(s) updated from file.";
            MessageToast.show(sMsg);
            };

            // Gate the upload on the "Plant" values (of rows contributing a value,
            // i.e. not marked for deletion) being present in the search help list
            // for their row's "DC Group" (same rule enforced on manual Save).
            var fnContinueUpload = function () {
                // El valor "#" en "Plant" solo es valido cuando la columna
                // "DC Group" de la misma linea del excel tiene un valor.
                var oPlantDcFields = oControllerForDelete._getPlantAndDcGroupFields(aColumns);
                var sPlantFieldXlsx = oPlantDcFields.plantField;
                var sDcGroupFieldXlsx = oPlantDcFields.dcGroupField;
                if (sPlantFieldXlsx) {
                    var oHashInvalidRow = null;
                    aNonDeleteCandidates.forEach(function (oCand) {
                        if (oHashInvalidRow) { return; }
                        var sPlantVal = (oCand[sPlantFieldXlsx] || "").toString().trim();
                        var sDcVal = sDcGroupFieldXlsx ? (oCand[sDcGroupFieldXlsx] || "").toString().trim() : "";
                        if (sPlantVal === "#" && !sDcVal) { oHashInvalidRow = oCand; }
                    });
                    if (oHashInvalidRow) {
                        var sHashMsg = oBundle.getText("msgPlantHashRequiresDcGroup");
                        if (oHashInvalidRow._excelLine) { sHashMsg += " - Excel line: " + oHashInvalidRow._excelLine; }
                        MessageBox.error(sHashMsg);
                        fnReloadAfterError();
                        return;
                    }
                }
                // La validacion de Plant contra el search help no se ejecuta si el
                // excel incluye filas marcadas para eliminar (columna Delete): borrar
                // filas no debe bloquearse ni condicionarse por el valor de Plant.
                if (aDeleteCandidates.length > 0) {
                    fnContinueUploadBody();
                    return;
                }
                var aPlantCheckEntries = aNonDeleteCandidates.map(function (oCand) {
                    return { rowData: oCand, rowIndex: -1 };
                });
                oControllerForDelete._validatePlantValues(aPlantCheckEntries, aColumns).then(function (aInvalidPlantRows) {
                    if (aInvalidPlantRows && aInvalidPlantRows.length > 0) {
                        var iInvalidExcelLine = aInvalidPlantRows[0]._excelLine || "";
                        var sPlantMsg = oBundle.getText("msgPlantNotInSearchHelp");
                        if (iInvalidExcelLine) { sPlantMsg += " - Excel line: " + iInvalidExcelLine; }
                        MessageBox.error(sPlantMsg);
                        fnReloadAfterError();
                        return;
                    }
                    fnContinueUploadBody();
                });
            };

            // For every row loaded from the excel (not only Delete-marked ones): verify
            // screen filters are blank and the 'Selection Range' covers the excel dates.
            // Fix on screen if not, log the reason and re-run the OData GET before continuing.
            var aConditionMsgs = [];
            var bNeedsReload = false;

            var sAllocFilterVal = (oModel.getProperty("/allocationObjectFilter") || "").trim();
            var sMatFilterVal = (oModel.getProperty("/materialFilter") || "").trim();
            var sPlantFilterVal = (oModel.getProperty("/plantFilter") || "").trim();

            if (sAllocFilterVal) {
                oModel.setProperty("/allocationObjectFilter", "");
                bNeedsReload = true;
                aConditionMsgs.push("Filtro 'Allocation Object' no estaba en blanco (" + sAllocFilterVal + "), se limpi\u00f3.");
            }
            if (sMatFilterVal) {
                oModel.setProperty("/materialFilter", "");
                bNeedsReload = true;
                aConditionMsgs.push("Filtro 'Material' no estaba en blanco (" + sMatFilterVal + "), se limpi\u00f3.");
            }
            if (sPlantFilterVal) {
                oModel.setProperty("/plantFilter", "");
                bNeedsReload = true;
                aConditionMsgs.push("Filtro 'Plant' no estaba en blanco (" + sPlantFilterVal + "), se limpi\u00f3.");
            }

            var fnDmyToYmd = function (s) {
                if (!s) { return ""; }
                var aParts = String(s).split("/");
                if (aParts.length !== 3) { return ""; }
                var dd = ("0" + aParts[0]).slice(-2);
                var mm = ("0" + aParts[1]).slice(-2);
                var yyyy = aParts[2];
                return yyyy + mm + dd;
            };
            var fnYmdToDmy = function (s) {
                if (!s || s.length !== 8) { return ""; }
                return s.substring(6, 8) + "/" + s.substring(4, 6) + "/" + s.substring(0, 4);
            };

            var sScreenIniYmd = fnDmyToYmd(oModel.getProperty("/fec_ini"));
            var sScreenFinYmd = fnDmyToYmd(oModel.getProperty("/fec_fin"));

            var sMinExcelDate = null, sMaxExcelDate = null;
            aCandidateRows.forEach(function (oCand) {
                [sStartField, sEndField].forEach(function (sField) {
                    if (!sField) { return; }
                    var sVal = oCand[sField];
                    if (!sVal) { return; }
                    if (sMinExcelDate === null || sVal < sMinExcelDate) { sMinExcelDate = sVal; }
                    if (sMaxExcelDate === null || sVal > sMaxExcelDate) { sMaxExcelDate = sVal; }
                });
            });

            if (sMinExcelDate && sScreenIniYmd && sMinExcelDate < sScreenIniYmd) {
                oModel.setProperty("/fec_ini", fnYmdToDmy(sMinExcelDate));
                bNeedsReload = true;
                aConditionMsgs.push("'Selection Range' no cubr\u00eda las fechas del excel, fec_ini ampliada a " + fnYmdToDmy(sMinExcelDate) + ".");
            }
            if (sMaxExcelDate && sScreenFinYmd && sMaxExcelDate > sScreenFinYmd) {
                oModel.setProperty("/fec_fin", fnYmdToDmy(sMaxExcelDate));
                bNeedsReload = true;
                aConditionMsgs.push("'Selection Range' no cubr\u00eda las fechas del excel, fec_fin ampliada a " + fnYmdToDmy(sMaxExcelDate) + ".");
            }

            if (bNeedsReload) {
                console.log("Condici\u00f3n no cumplida; " + aConditionMsgs.join(" | "));
                oModel.setProperty("/busy", true);
                oControllerForDelete._loadDynamicFields(sProductAllocationObject, function () {
                    // La recarga por ajuste de 'Selection Range' tambien
                    // vuelve a entrar a modo edicion, asi que hay que
                    // reintentar la toma del lock de la tabla y esperar su
                    // respuesta antes de habilitar la edicion.
                    oModel.setProperty("/busy", true);
                    oControllerForDelete._acquireTableLock().then(function (bLocksOk) {
                        oModel.setProperty("/busy", false);
                        // Si el lock no se obtuvo (servicio caido o tabla
                        // bloqueada por otro usuario) la funcion ya mostro el
                        // mensaje: queda en solo lectura y no se continua con
                        // la carga del excel.
                        if (!bLocksOk) { return; }
                        oModel.setProperty("/editMode", true);
                        aExistingRows = oModel.getProperty("/rows") || [];
                        console.log("[UploadExcel] OData re-ejecutado tras corregir condiciones. Filas recargadas:", aExistingRows.length, "- continuando match de borrado con el mismo criterio.");
                        fnContinueUpload();
                    });
                }, "");
                return;
            }

            fnContinueUpload();
        },

        _getStatusValueMaps: function () {
            return {
                PRODALLOCATIONACTIVATIONSTATUS: [
                    { key: "01", en: "Inactive", es: "Inactivos", alts: ["inactivo", "inactivos", "inactive"] },
                    { key: "02", en: "Active",   es: "Activos",   alts: ["activo", "activos", "active"] }
                ],
                PRODALLOCCHARCCONSTRAINTSTATUS: [
                    { key: "01", en: "Unrestricted Availability", es: "Disponibilidad no restringida", alts: ["unrestricted availability", "unrestricted availablity"] },
                    { key: "02", en: "Restricted Availablity",    es: "Disponibilidad restringida",    alts: ["restricted availablity", "restricted availability"] },
                    { key: "03", en: "No Availability",           es: "Sin disponibilidad",             alts: ["no availability", "no availablity"] },
                    { key: "04", en: "Not Relevant",              es: "No relevante",                   alts: ["not relevant"] },
                    { key: "05", en: "As in Sequence Constraint", es: "Como en restricci\u00f3n de secuencia", alts: ["as in sequence constraint", "como en restricci\u00f3n de secuencia"] }
                ]
            };
        },

        // Accepts the description (English or Spanish) currently stored for the Status /
        // Constraint Status columns and returns its technical key ("01", "02", ...). If the
        // value is not recognized (or the field is not a status field) it is returned unchanged.
        _statusDescriptionToKey: function (sFieldName, vValue) {
            var oMaps = this._getStatusValueMaps();
            var aMap = oMaps[sFieldName];
            var sValue = String(vValue == null ? "" : vValue).trim();
            if (!aMap || !sValue) { return sValue; }

            var sLower = sValue.toLowerCase();
            for (var i = 0; i < aMap.length; i++) {
                var oEntry = aMap[i];
                if (sValue === oEntry.key ||
                    sLower === oEntry.en.toLowerCase() ||
                    sLower === oEntry.es.toLowerCase() ||
                    (oEntry.alts && oEntry.alts.indexOf(sLower) !== -1)) {
                    return oEntry.key;
                }
            }
            return sValue;
        },

        // Accepts either the key ("01", "02", ...) or the description (in the language used in the
        // reference lines/menus) for the Status / Constraint Status columns and returns the canonical
        // text used internally (matching the current SAP logon language), or null if not recognized.
        _normalizeStatusFromExcel: function (sFieldName, vRaw) {
            var oMaps = this._getStatusValueMaps();
            var aMap = oMaps[sFieldName];
            if (!aMap) { return String(vRaw == null ? "" : vRaw).trim(); }

            var sRaw = String(vRaw == null ? "" : vRaw).trim();
            if (!sRaw) { return ""; }

            var sLower = sRaw.toLowerCase();
            var bEn = this._getSapLang() === "en";

            // Excel may drop leading zeros from numeric-looking cells ("01" -> 1),
            // so compare keys numerically as well as literally.
            var bRawIsNumeric = /^\d+$/.test(sRaw);
            var iRawNum = bRawIsNumeric ? parseInt(sRaw, 10) : NaN;

            for (var i = 0; i < aMap.length; i++) {
                var oEntry = aMap[i];
                var bKeyMatch = sRaw === oEntry.key ||
                    (bRawIsNumeric && iRawNum === parseInt(oEntry.key, 10));
                if (bKeyMatch ||
                    sLower === oEntry.en.toLowerCase() ||
                    sLower === oEntry.es.toLowerCase() ||
                    (oEntry.alts && oEntry.alts.indexOf(sLower) !== -1)) {
                    return bEn ? oEntry.en : oEntry.es;
                }
            }
            return null;
        },

        _getOverlapKeyFields: function (aColumns) {
            var that = this;
            var iCsIdx = -1;
            aColumns.forEach(function (oCol, iIdx) {
                if (oCol.name.toUpperCase().indexOf("STATUS") !== -1) { iCsIdx = iIdx; }
            });
            var aNonKey = ["PRODALLOCPERDSTARTUTCDATE", "PRODALLOCPERIODENDUTCDATE",
                           "PRODUCTALLOCATIONQUANTITY", "ZZRFCUT",
                           "PRODALLOCCHARCVALUECOMBNCMNT", "PRODUCTALLOCATIONOBJECTUUID",
                           "PRODUCTALLOCATIONOBJECT"];
            return (iCsIdx >= 0 ? aColumns.slice(0, iCsIdx + 1) : aColumns).filter(function (c) {
                var u = c.name.toUpperCase();
                return aNonKey.indexOf(u) === -1 &&
                       u.indexOf("STATUS") === -1 &&
                       u.indexOf("AVBL")   === -1 &&
                       u.indexOf("CNSMD")  === -1 &&
                       !that._isProdDescColumn(c);
            }).map(function (c) { return c.name; });
        },

        _hasDateOverlap: function (aRows, aColumns) {
            var sStartField = null, sEndField = null;
            aColumns.forEach(function (oCol) {
                var u = oCol.name.toUpperCase();
                if (u === "PRODALLOCPERDSTARTUTCDATE") { sStartField = oCol.name; }
                if (u === "PRODALLOCPERIODENDUTCDATE")  { sEndField   = oCol.name; }
            });
            if (!sStartField || !sEndField) { return false; }

            var fnNormDate = function (s) {
                if (!s) { return ""; }
                var str = String(s).trim();
                if (/^\d{8}$/.test(str)) {
                    return str.substring(0, 4) + "-" + str.substring(4, 6) + "-" + str.substring(6, 8);
                }
                return str;
            };

            // Key fields for grouping = only Material Number and Plant (same rule as onSave)
            var aKeyFields = aColumns.filter(function (c) {
                var lbl = (c.label || "").toLowerCase();
                return lbl.indexOf("material") !== -1 ||
                    lbl.indexOf("plant") !== -1 ||
                    lbl.indexOf("centro") !== -1;
            }).map(function (c) { return c.name; });

            // Dynamic fields to the left of "Status", excluding "Allocation Object" and
            // description (*DESC) columns. A conflict is only raised when dates overlap
            // AND all of these fields match exactly (trimmed) between the two rows.
            var iCsIdxLeft = -1;
            aColumns.forEach(function (oCol, iIdx) {
                if (oCol.name.toUpperCase().indexOf("STATUS") !== -1 && iCsIdxLeft === -1) { iCsIdxLeft = iIdx; }
            });
            var aLeftFields = (iCsIdxLeft >= 0 ? aColumns.slice(0, iCsIdxLeft) : aColumns.slice())
                .filter(function (c) {
                    var u = c.name.toUpperCase();
                    var lbl = (c.label || "").toLowerCase();
                    return u.indexOf("PRODUCTALLOCATIONOBJECT") === -1 &&
                        lbl.indexOf("allocation object") === -1 &&
                        u.slice(-4) !== "DESC";
                }).map(function (c) { return c.name; });

            var oGroups = {};
            aRows.forEach(function (oRow, iIdx) {
                var sGK = aKeyFields.map(function (f) {
                    var v = oRow[f];
                    return String(v == null ? "" : v).trim();
                }).join("|");
                if (!oGroups[sGK]) { oGroups[sGK] = []; }
                oGroups[sGK].push({ idx: iIdx, row: oRow });
            });

            var sOverlap = "";
            Object.keys(oGroups).forEach(function (sGK) {
                if (sOverlap) { return; }
                var aGrp = oGroups[sGK];
                if (aGrp.length < 2) { return; }
                for (var ii = 0; ii < aGrp.length; ii++) {
                    if (sOverlap) { break; }
                    for (var jj = ii + 1; jj < aGrp.length; jj++) {
                        var rA = aGrp[ii].row, rB = aGrp[jj].row;
                        var asStart = fnNormDate(rA[sStartField]);
                        var asEnd   = fnNormDate(rA[sEndField]);
                        var bsStart = fnNormDate(rB[sStartField]);
                        var bsEnd   = fnNormDate(rB[sEndField]);
                        if (asStart && asEnd && bsStart && bsEnd) {
                            console.log("[_hasDateOverlap] Comparando fila", aGrp[ii].idx, "(inicio:", asStart, ", fin:", asEnd, ") con fila", aGrp[jj].idx, "(inicio:", bsStart, ", fin:", bsEnd, ")");
                            if (asStart <= bsEnd && bsStart <= asEnd) {
                                var bLeftMatch = aLeftFields.every(function (f) {
                                    var vA = String(rA[f] || "").trim();
                                    var vB = String(rB[f] || "").trim();
                                    return vA === vB;
                                });
                                if (bLeftMatch) {
                                    var sLineA = aGrp[ii].row._excelLine;
                                    var sLineB = aGrp[jj].row._excelLine;
                                    var sRefA = sLineA ? "Excel line " + sLineA : "screen row " + (aGrp[ii].idx + 1);
                                    var sRefB = sLineB ? "Excel line " + sLineB : "screen row " + (aGrp[jj].idx + 1);
                                    console.log("[_hasDateOverlap] Date conflict detectado entre fila", aGrp[ii].idx, "(inicio:", asStart, ", fin:", asEnd, ") y fila", aGrp[jj].idx, "(inicio:", bsStart, ", fin:", bsEnd, ")");
                                    sOverlap = " Row: " + sRefA + " and " + sRefB;
                                    break;
                                }
                            }
                        }
                    }
                }
            });
            return sOverlap;
        },

        _onValueHelpRequest: function (oEvent, sFieldName, sLabel) {
            var oInput = oEvent.getSource();
            var oCtx = oInput.getBindingContext("detailModel");
            var that = this;

            // Resolve data_element from cell metadata (existing rows) or field-level fallback (new rows)
            var sDataElement = "";
            if (oCtx) {
                var sPath = oCtx.getPath();
                var iRowIdx = parseInt((sPath.match(/\/rows\/(\d+)/) || [])[1], 10);
                if (!isNaN(iRowIdx)) {
                    var oCellMeta = (this._oCellKeys || {})[iRowIdx + "_" + sFieldName];
                    if (oCellMeta && oCellMeta.data_element) {
                        sDataElement = oCellMeta.data_element;
                    }
                }
            }
            if (!sDataElement) {
                var oFieldMeta = (this._oFieldMetadata || {})[sFieldName];
                if (oFieldMeta && oFieldMeta.data_element) {
                    sDataElement = oFieldMeta.data_element;
                }
            }
            console.log("[ValueHelp] Resolucion de data_element para campo '" + sFieldName + "':", {
                sDataElement: sDataElement,
                oFieldMetadataEntry: (this._oFieldMetadata || {})[sFieldName],
                oCellKeysEntry: oCtx ? (this._oCellKeys || {})[((oCtx.getPath().match(/\/rows\/(\d+)/) || [])[1]) + "_" + sFieldName] : null
            });

            // Si el search help es del campo "Plant" (Centro), se inyecta al
            // servicio el valor del campo "DC Group" de la misma fila.
            var sDcGroupValue = "";
            var sLabelLower = (sLabel || "").toLowerCase();
            if (sLabelLower.indexOf("plant") !== -1 || sLabelLower.indexOf("centro") !== -1) {
                var aVhCols = this.getView().getModel("detailModel").getProperty("/columns") || [];
                var sDcField = "";
                aVhCols.forEach(function (oCol) {
                    var sColLbl = (oCol.label || "").toLowerCase().replace(/\s+/g, " ");
                    if (!sDcField && sColLbl.indexOf("dc group") !== -1) {
                        sDcField = oCol.name;
                    }
                });
                if (sDcField && oCtx) {
                    sDcGroupValue = (oCtx.getProperty(sDcField) || "").trim();
                }
                console.log("[ValueHelp] Campo Plant detectado. DC Group field:", sDcField, "valor:", sDcGroupValue);
            }

            var oVHModel = new JSONModel({
                allItems: [],
                items: [],
                displayedCount: 0,
                totalCount: 0,
                pageSize: 100,
                currentPage: 1,
                totalPages: 1,
                moreText: "[ 0 / 0 ]",
                canMore: false
            });
            var oDialog;
            var fnApplyValueHelpPage = function (iPage) {
                var aAllItems = oVHModel.getProperty("/allItems") || [];
                var iPageSize = oVHModel.getProperty("/pageSize") || 100;
                var iTotalPages = Math.max(Math.ceil(aAllItems.length / iPageSize), 1);
                var iCurrentPage = Math.min(Math.max(iPage || 1, 1), iTotalPages);
                var iDisplayCount = Math.min(iCurrentPage * iPageSize, aAllItems.length);
                var aPageItems = aAllItems.slice(0, iDisplayCount);

                oVHModel.setProperty("/items", aPageItems);
                oVHModel.setProperty("/displayedCount", aPageItems.length);
                oVHModel.setProperty("/totalCount", aAllItems.length);
                oVHModel.setProperty("/currentPage", iCurrentPage);
                oVHModel.setProperty("/totalPages", iTotalPages);
                oVHModel.setProperty("/moreText", "[ " + aPageItems.length + " / " + aAllItems.length + " ]");
                oVHModel.setProperty("/canMore", aPageItems.length < aAllItems.length);
                console.log("ValueHelp records displayed:", aPageItems.length, "total:", aAllItems.length);
            };
            var oSearchField = new SearchField({
                width: "100%",
                placeholder: "Search",
                search: function (oEv) {
                    var sQuery = oEv.getParameter("query") || oEv.getParameter("value") || "";
                    that._loadValueHelp(sQuery || "*", "", oVHModel, sDataElement, oDialog, fnApplyValueHelpPage, sDcGroupValue);
                }
            });
            var oValueHelpTable = new MTable({
                width: "100%",
                mode: "None",
                fixedLayout: true,
                columns: [
                    new MColumn({
                        width: "30rem",
                        header: new Label({ text: sLabel })
                    }),
                    new MColumn({
                        header: new Label({ text: "Description" })
                    })
                ],
                items: {
                    path: "/items",
                    template: new ColumnListItem({
                        type: "Active",
                        cells: [
                            new Text({ text: "{Clave}", wrapping: false }),
                            new Text({ text: "{Desc}", wrapping: false })
                        ],
                        press: function (oEv) {
                            var oRowContext = oEv.getSource().getBindingContext();
                            if (!oRowContext || !oCtx) { return; }
                            var sClave = oRowContext.getProperty("Clave");
                            oCtx.getModel().setProperty(oCtx.getPath() + "/" + sFieldName, sClave);
                            that._onFieldChange({});
                            oDialog.close();
                        }
                    })
                }
            });

            oValueHelpTable.setModel(oVHModel);

            oDialog = new Dialog({
                title: "Search Help: " + sLabel,
                contentWidth: "80rem",
                contentHeight: "42rem",
                verticalScrolling: true,
                resizable: true,
                draggable: true,
                content: [
                    new VBox({
                        width: "100%",
                        items: [
                            oSearchField,
                            oValueHelpTable,
                            new VBox({
                                width: "100%",
                                alignItems: "Center",
                                items: [
                                    new Button({
                                        text: "More",
                                        type: "Transparent",
                                        enabled: "{/canMore}",
                                        press: function () {
                                            fnApplyValueHelpPage((oVHModel.getProperty("/currentPage") || 1) + 1);
                                        }
                                    }),
                                    new Text({ text: "{/moreText}" })
                                ]
                            })
                        ]
                    })
                ],
                endButton: new Button({
                    text: "Cancel",
                    press: function () { oDialog.close(); }
                }),
                afterClose: function () { oDialog.destroy(); }
            });

            oDialog.setModel(oVHModel);

            oDialog.open();
            this._loadValueHelp("*", "", oVHModel, sDataElement, oDialog, fnApplyValueHelpPage, sDcGroupValue);
        },

        _loadValueHelp: function (sSource, sSearch, oVHModel, sDataElement, oDialog, fnApplyValueHelpPage, sDcGroup) {
            var oODataModel = this.getOwnerComponent().getModel();
            if (!oODataModel) { return; }
            var oDetailModel = this.getView().getModel("detailModel");
            var sAlloc = oDetailModel.getProperty("/productAllocationObject") || oDetailModel.getProperty("/l_key_char") || "";
            if (sAlloc.length > 300) {
                console.warn("[ValueHelp] allocationObject supera maxLength=300, se truncar\u00e1:", sAlloc);
                sAlloc = sAlloc.substring(0, 300);
            }
            var sDivision = (oDetailModel.getProperty("/division") || "").trim();
            var sServiceUrl = (oODataModel.sServiceUrl || "").replace(/\/$/, "");
            var aFilters = [
                new Filter("source",           FilterOperator.EQ, sSource),
                new Filter("allocationObject", FilterOperator.EQ, sAlloc),
                new Filter("data_element",     FilterOperator.EQ, sDataElement || "")
            ];
            if (sDivision) {
                aFilters.push(new Filter("Division", FilterOperator.EQ, sDivision));
            }
            if (sDcGroup) {
                aFilters.push(new Filter("Dc_group", FilterOperator.EQ, sDcGroup));
            }
            console.log("[ValueHelp] GET " + sServiceUrl + "/ValueHelpSet?$filter=" +
                "source eq '" + sSource + "' and allocationObject eq '" + sAlloc +
                "' and data_element eq '" + (sDataElement || "") + "'" +
                (sDivision ? " and Division eq '" + sDivision + "'" : "") +
                (sDcGroup ? " and Dc_group eq '" + sDcGroup + "'" : ""));
            BusyIndicator.show(0);
            var iStartTime = Date.now();
            // Guard against out-of-order/stale responses: only the latest request for this
            // dialog's model is allowed to update the UI (avoids an older, slower request
            // overwriting newer results with empty/partial data).
            oVHModel.__iReqSeq = (oVHModel.__iReqSeq || 0) + 1;
            var iReqSeq = oVHModel.__iReqSeq;
            oODataModel.read("/ValueHelpSet", {
                filters: aFilters,
                success: function (oData) {
                    console.log("ValueHelp OData response time ms:", Date.now() - iStartTime);
                    if (iReqSeq !== oVHModel.__iReqSeq) {
                        console.warn("[ValueHelp] Respuesta descartada: llegó una solicitud más nueva antes que esta (posible carrera).");
                        BusyIndicator.hide();
                        return;
                    }
                    var aItems = (oData && oData.results) ? oData.results : (oData ? [oData] : []);
                    console.log("ValueHelp OData records returned:", aItems.length);
                    if (aItems.length > 0) {
                        console.log("[ValueHelp] Estructura del primer registro (keys/valores):", aItems[0]);
                    }
                    oVHModel.setSizeLimit(Math.max(aItems.length, 100));
                    oVHModel.setProperty("/allItems", aItems);
                    if (fnApplyValueHelpPage) {
                        fnApplyValueHelpPage(1);
                    } else {
                        oVHModel.setProperty("/items", aItems);
                        oVHModel.setProperty("/displayedCount", aItems.length);
                        oVHModel.setProperty("/totalCount", aItems.length);
                    }
                    BusyIndicator.hide();
                },
                error: function (oErr) {
                    console.log("ValueHelp OData response time ms:", Date.now() - iStartTime);
                    if (iReqSeq !== oVHModel.__iReqSeq) {
                        BusyIndicator.hide();
                        return;
                    }
                    var sStatus = (oErr && oErr.statusCode) ? oErr.statusCode : "";
                    var sDetail = "";
                    try {
                        var oResp = JSON.parse(oErr.responseText);
                        sDetail = oResp.error.message.value || "";
                    } catch (e) {
                        sDetail = (oErr && oErr.message) ? oErr.message : "";
                    }
                    jQuery.sap.log.error("ValueHelp call failed (" + sStatus + "): " + sDetail);
                    console.error("[ValueHelp] OData error", sStatus, sDetail, oErr);
                    oVHModel.setProperty("/allItems", []);
                    oVHModel.setProperty("/items", []);
                    oVHModel.setProperty("/displayedCount", 0);
                    oVHModel.setProperty("/totalCount", 0);
                    oVHModel.setProperty("/currentPage", 1);
                    oVHModel.setProperty("/totalPages", 1);
                    oVHModel.setProperty("/moreText", "[ 0 / 0 ]");
                    oVHModel.setProperty("/canMore", false);
                    BusyIndicator.hide();
                    MessageBox.error("Error " + sStatus + " al obtener los valores de b\u00fasqueda ('" +
                        (sDataElement || "") + "'). " + sDetail);
                }
            });
        },

        // Devuelve la clave del lock a nivel tabla: un solo lock por
        // combinacion ProductAllocationObject + Division. Formato:
        // '<productAllocationObject>|<division>'. "" si no hay PAO cargado.
        _getTableLockKey: function () {
            var oModel = this.getView().getModel("detailModel");
            var sPao = (oModel.getProperty("/productAllocationObject") || "").trim();
            if (!sPao) { return ""; }
            var sDivision = (oModel.getProperty("/division") || "").trim();
            return sPao + "|" + sDivision;
        },

        // Consulta al backend si la tabla actual (ProductAllocationObject +
        // Division) esta bloqueada por otro usuario, y marca las filas del
        // modelo con _lockedByOther / _lockedByUser para que la tabla se
        // muestre en modo solo lectura. No intenta tomar el lock (eso solo
        // ocurre al entrar a modo edicion), solo informa el estado.
        // Si la consulta falla la promesa RECHAZA: sin informacion de locks
        // no es seguro continuar (no se sabe si otro usuario edita la tabla).
        _refreshLockStatus: function (sProductAllocationObject) {
            var that = this;
            var oODataModel = this.getOwnerComponent().getModel();
            var oModel = this.getView().getModel("detailModel");
            if (!oODataModel || !sProductAllocationObject) { return Promise.resolve(); }

            var sDivision = (oModel.getProperty("/division") || "").trim();
            return new Promise(function (resolve, reject) {
                oODataModel.read("/CharcLockSet", {
                    filters: [
                        new Filter("ProductAllocationObject", FilterOperator.EQ, sProductAllocationObject),
                        new Filter("Division", FilterOperator.EQ, sDivision)
                    ],
                    success: function (oData) {
                        var aLocks = (oData && oData.results) ? oData.results : [];
                        console.log("[Lock] GET CharcLockSet devolvio " + aLocks.length + " lock(s):", aLocks);
                        var oByKey = {};
                        aLocks.forEach(function (oLock) {
                            oByKey[oLock.LOCK_KEY] = oLock;
                        });
                        that._oLockStatusByKey = oByKey;
                        that._applyLockStatusToRows();
                        resolve(oByKey);
                    },
                    error: function (oErr) {
                        console.error("[Lock] No se pudo consultar CharcLockSet:", oErr);
                        reject(oErr);
                    }
                });
            });
        },

        _normalizeLockedAt: function (vLockedAt) {
            if (vLockedAt instanceof Date) { return String(vLockedAt.getTime()); }
            return (vLockedAt === undefined || vLockedAt === null) ? "" : String(vLockedAt);
        },

        // Verifica en el backend que el lock de la tabla sigue siendo el de
        // ESTA sesion. Resuelve "ok", "lost" (el lock ya no existe o su
        // LockedAt es distinto: otra sesion lo descarto y tomo uno nuevo) o
        // "unavailable" (el servicio de locks fallo).
        _verifyHeldLock: function () {
            var sKey = this._getTableLockKey();
            if (!sKey || this._aHeldLockKeys.indexOf(sKey) === -1) { return Promise.resolve("ok"); }
            return this._checkLockOwnership(sKey, (this._oHeldLockedAt || {})[sKey] || "");
        },

        // Comprueba en el backend si el lock sKey sigue siendo el que tomo
        // ESTA sesion (mismo LockedAt). El PAO y la Division se obtienen de la
        // propia clave ('<PAO>|<DIV>') para poder usarla aunque la pantalla ya
        // apunte a otra tabla. Resuelve "ok", "lost" o "unavailable".
        _checkLockOwnership: function (sKey, sHeldAt) {
            var that = this;
            var oODataModel = this.getOwnerComponent().getModel();
            var iSep = sKey.lastIndexOf("|");
            var sPao = iSep === -1 ? sKey : sKey.substring(0, iSep);
            var sDivision = iSep === -1 ? "" : sKey.substring(iSep + 1);

            return new Promise(function (resolve) {
                oODataModel.read("/CharcLockSet", {
                    filters: [
                        new Filter("ProductAllocationObject", FilterOperator.EQ, sPao),
                        new Filter("Division", FilterOperator.EQ, sDivision)
                    ],
                    success: function (oData) {
                        var oLock = ((oData && oData.results) || []).filter(function (o) { return o.LOCK_KEY === sKey; })[0];
                        var sBackendAt = oLock ? that._normalizeLockedAt(oLock.LockedAt) : "";
                        var bMine = !!oLock && (!sHeldAt || sBackendAt === sHeldAt);
                        console.log("[Lock] Verificacion al guardar - lock en backend:", !!oLock,
                            "| LockedAt sesion:", sHeldAt, "| LockedAt backend:", sBackendAt, "| es mio:", bMine);
                        resolve(bMine ? "ok" : "lost");
                    },
                    error: function (oErr) {
                        console.error("[Lock] No se pudo verificar el lock al guardar:", oErr);
                        resolve("unavailable");
                    }
                });
            });
        },

        // Aplica el mapa _oLockStatusByKey (ya cargado) a las filas actuales
        // del modelo, marcando _lockedByOther / _lockedByUser. Como el lock
        // es a nivel tabla, el mismo estado aplica a todas las filas.
        _applyLockStatusToRows: function () {
            var oModel = this.getView().getModel("detailModel");
            var aRows = oModel.getProperty("/rows") || [];
            var oByKey = this._oLockStatusByKey || {};
            var sKey = this._getTableLockKey();
            var oLock = sKey ? oByKey[sKey] : null;
            var bLockedByOther = !!(oLock && !oLock.IsLockedByMe);
            var sLockedByUser = bLockedByOther ? (oLock.LockedByName || oLock.LockedBy || "") : "";
            aRows.forEach(function (oRow) {
                oRow._lockedByOther = bLockedByOther;
                oRow._lockedByUser = sLockedByUser;
            });
            oModel.setProperty("/rows", aRows);
        },

        // Intenta tomar UN lock para toda la tabla (ProductAllocationObject +
        // Division) al entrar a modo edicion. Si la tabla ya esta bloqueada
        // por otro usuario, todas las filas quedan marcadas como solo lectura
        // (_lockedByOther = true).
        // Resuelve true solo si el lock quedo tomado (o ya era propio); el
        // llamador debe esperar este resultado antes de habilitar la edicion.
        // Resuelve false si la tabla la edita otro usuario o si CharcLockSet
        // no esta disponible: en ambos casos se muestra el mensaje y se
        // permanece en solo lectura.
        _acquireTableLock: function () {
            var that = this;
            var oModel = this.getView().getModel("detailModel");
            var oBundle = this.getView().getModel("i18n").getResourceBundle();
            var sProductAllocationObject = oModel.getProperty("/productAllocationObject");
            var sTableKey = this._getTableLockKey();

            console.log("[Lock] Entrando a edicion - lock de tabla:", sTableKey,
                "| division:", (oModel.getProperty("/division") || "").trim());
            if (!sTableKey || this._aHeldLockKeys.indexOf(sTableKey) !== -1) {
                return Promise.resolve(true);
            }

            return this._acquireLock(sTableKey, sProductAllocationObject).then(function (oResult) {
                if (oResult.ok) {
                    if (that._aHeldLockKeys.indexOf(oResult.key) === -1) {
                        that._aHeldLockKeys.push(oResult.key);
                    }
                    // Se guarda el LockedAt de ESTA sesion: al guardar se
                    // compara con el del backend para detectar si otra sesion
                    // descarto este lock y tomo uno nuevo.
                    that._oHeldLockedAt = that._oHeldLockedAt || {};
                    that._oHeldLockedAt[oResult.key] = that._normalizeLockedAt(oResult.lockedAt);
                    return true;
                }

                if (oResult.unavailable) {
                    // El servicio de locks no respondio: no se puede
                    // garantizar la exclusividad, se revierte a solo
                    // lectura y se muestra el error (no se continua).
                    oModel.setProperty("/editMode", false);
                    MessageBox.error(oBundle.getText("msgLockServiceUnavailable"), {
                        actions: [MessageBox.Action.OK],
                        emphasizedAction: MessageBox.Action.OK
                    });
                    return false;
                }

                if (oResult.sameUser) {
                    // El lock vigente es del propio usuario (sesion anterior
                    // o pestana abierta). Se ofrece descartarlo: "Discard Lock"
                    // lo libera (DELETE) y vuelve a tomar uno nuevo (POST).
                    // La promesa se resuelve cuando el usuario cierra el popup.
                    var sDiscardText = oBundle.getText("btnRemoveLock");
                    var sKeepText = oBundle.getText("btnKeepLock");
                    return new Promise(function (resolve) {
                        MessageBox.error(oBundle.getText("msgTableLockedBySameUser"), {
                            actions: [sDiscardText, sKeepText],
                            emphasizedAction: sDiscardText,
                            onClose: function (sAction) {
                                if (sAction !== sDiscardText) {
                                    resolve(false);
                                    return;
                                }
                                console.log("[Lock] Discard Lock: se libera y se vuelve a tomar el lock de " + sTableKey);
                                that._releaseLock(sTableKey).then(function () {
                                    return that._acquireTableLock();
                                }).then(resolve);
                            }
                        });
                    });
                }

                // Conflicto: la tabla completa la edita otro usuario.
                var aRows = oModel.getProperty("/rows") || [];
                aRows.forEach(function (oRow) {
                    oRow._lockedByOther = true;
                    oRow._lockedByUser = oResult.lockedByUser || "";
                });
                oModel.setProperty("/rows", aRows);
                MessageBox.error(oBundle.getText("msgTableLockedByOther", [oResult.lockedByUser || ""]), {
                    actions: [MessageBox.Action.OK],
                    emphasizedAction: MessageBox.Action.OK
                });
                return false;
            });
        },

        // Intenta tomar un lock puntual. Resuelve siempre (nunca rechaza)
        // con { ok, key, lockedByUser }.
        _acquireLock: function (sKey, sProductAllocationObject) {
            var oODataModel = this.getOwnerComponent().getModel();
            var sDivision = (this.getView().getModel("detailModel").getProperty("/division") || "").trim();
            console.log("[Lock] POST /CharcLockSet", { LOCK_KEY: sKey, ProductAllocationObject: sProductAllocationObject, Division: sDivision });
            return new Promise(function (resolve) {
                oODataModel.create("/CharcLockSet", {
                    LOCK_KEY: sKey,
                    ProductAllocationObject: sProductAllocationObject,
                    Division: sDivision
                }, {
                    success: function (oData, oResponse) {
                        console.log("[Lock] POST /CharcLockSet ejecutado - HTTP " + (oResponse && oResponse.statusCode) + " - lock tomado OK para " + sKey, oData);
                        resolve({ ok: true, key: sKey, lockedAt: oData ? oData.LockedAt : undefined });
                    },
                    error: function (oErr) {
                        var sLockedByUser = "";
                        var bSameUser = false;
                        console.warn("[Lock] POST /CharcLockSet fallo - HTTP " + (oErr && oErr.statusCode) + " para " + sKey);
                        try {
                            var oResp = JSON.parse(oErr.responseText);
                            sLockedByUser = oResp.error.message.value || "";
                            // El backend marca que el lock vigente pertenece al
                            // propio usuario con la marca [LOCK_SAME_USER] en el
                            // texto del mensaje (o error.code = LOCK_SAME_USER).
                            bSameUser = oResp.error.code === "LOCK_SAME_USER" ||
                                sLockedByUser.indexOf("[LOCK_SAME_USER]") !== -1;
                            sLockedByUser = sLockedByUser.replace("[LOCK_SAME_USER]", "").trim();
                        } catch (e) { /* ignore */ }

                        // Solo un 409 (conflicto real de lock) debe marcar la
                        // fila como bloqueada por otro usuario. Cualquier otro
                        // codigo (404 "Resource not found" si CharcLockSet aun
                        // no existe en el backend, 500, timeout, etc.) significa
                        // que el servicio de locks no esta disponible: como no
                        // se puede garantizar la exclusividad, se reporta
                        // "unavailable" y el llamador impide continuar.
                        var sStatus = (oErr && oErr.statusCode) ? String(oErr.statusCode) : "";
                        if (sStatus !== "409") {
                            console.error("[Lock] CharcLockSet no disponible (status " + sStatus + ") para " + sKey + ":", sLockedByUser || oErr);
                            resolve({ ok: false, key: sKey, unavailable: true });
                            return;
                        }

                        console.warn("[Lock] No se pudo tomar el lock de " + sKey + ":", sLockedByUser || oErr);
                        resolve({ ok: false, key: sKey, lockedByUser: sLockedByUser, sameUser: bSameUser });
                    }
                });
            });
        },

        // Libera (best-effort) un lock puntual.
        _releaseLock: function (sKey) {
            var oODataModel = this.getOwnerComponent().getModel();
            var sPath = "/CharcLockSet('" + encodeURIComponent(sKey) + "')";
            console.log("[Lock] DELETE " + sPath);
            return new Promise(function (resolve) {
                oODataModel.remove(sPath, {
                    success: function (oData, oResponse) {
                        console.log("[Lock] DELETE /CharcLockSet ejecutado - HTTP " + (oResponse && oResponse.statusCode) + " - lock liberado OK: " + sKey);
                        resolve();
                    },
                    error: function (oErr) {
                        console.warn("[Lock] No se pudo liberar el lock de " + sKey + ":", oErr);
                        resolve();
                    }
                });
            });
        },

        // Libera (best-effort) todos los locks tomados por esta sesion de
        // pantalla. Se llama al Guardar, Cancelar o salir de la pantalla.
        _releaseAllHeldLocks: function () {
            var that = this;
            var aKeys = this._aHeldLockKeys || [];
            var oHeldAt = this._oHeldLockedAt || {};
            this._oHeldLockedAt = {};
            console.log("[Lock] Liberar locks - keys tomadas:", aKeys.length, aKeys);
            // Sin locks propios se devuelve la liberacion que ya este en curso
            // (si la hay), para que quien llame pueda esperarla.
            if (aKeys.length === 0) { return this._pRelease || Promise.resolve(); }
            this._aHeldLockKeys = [];
            // Solo se borra el lock si sigue siendo de ESTA sesion: si otra
            // sesion del mismo usuario lo descarto y tomo uno nuevo, un DELETE
            // borraria el lock de esa otra sesion. Si no se puede verificar,
            // no se borra (el lock vence solo por antiguedad).
            var pRelease = Promise.all(aKeys.map(function (sKey) {
                return that._checkLockOwnership(sKey, oHeldAt[sKey] || "").then(function (sState) {
                    if (sState === "ok") { return that._releaseLock(sKey); }
                    console.log("[Lock] No se libera " + sKey + ": estado de propiedad = " + sState);
                });
            })).then(function () {
                if (that._pRelease === pRelease) { that._pRelease = null; }
            });
            this._pRelease = pRelease;
            return pRelease;
        },

        _isRocKeyValid: function (sValue) {
            if (!sValue) { return true; }
            var oRocOptionsModel = this.getView().getModel("rocOptions");
            if (!oRocOptionsModel) { return true; }
            var aItems = oRocOptionsModel.getProperty("/allItems") || [];
            return aItems.some(function (oItem) {
                return (oItem.Clave || "") === sValue;
            });
        },

        // Identify the technical field names for "Plant" and "DC Group" among the
        // dynamic columns of the table, matched by label (same approach used
        // elsewhere in this controller, e.g. _onValueHelpRequest / _hasDateOverlap).
        _getPlantAndDcGroupFields: function (aColumns) {
            var sPlantField = null, sDcGroupField = null;
            (aColumns || []).forEach(function (oCol) {
                var sLbl = (oCol.label || "").toLowerCase().trim();
                if (!sPlantField && (sLbl === "plant" || sLbl.indexOf("plant") !== -1 || sLbl.indexOf("centro") !== -1)) {
                    sPlantField = oCol.name;
                }
                if (!sDcGroupField && sLbl.replace(/\s+/g, " ").indexOf("dc group") !== -1) {
                    sDcGroupField = oCol.name;
                }
            });
            return { plantField: sPlantField, dcGroupField: sDcGroupField };
        },

        // Devuelve true solo si la columna "DC Group" existe en la tabla y esta
        // visible (el usuario puede ocultar columnas con el menu del header).
        _isDcGroupColumnVisible: function () {
            var oTable = this.byId("idDynamicTable");
            if (!oTable) { return false; }
            var bVisible = false;
            oTable.getColumns().forEach(function (oUiCol) {
                var oLbl = oUiCol.getLabel && oUiCol.getLabel();
                var sText = oLbl && oLbl.getText ? String(oLbl.getText()) : "";
                sText = sText.toLowerCase().replace(/\s+/g, " ").replace(/\s*\*\s*$/, "").trim();
                if (!bVisible && sText.indexOf("dc group") !== -1 && oUiCol.getVisible()) {
                    bVisible = true;
                }
            });
            return bVisible;
        },

        // Checks (with caching) whether a single "Plant" value exists in
        // /ValueHelpSet for a given data_element/Division/Dc_group combination.
        // IMPORTANT: the backend paginates /ValueHelpSet (observed cap: 500
        // records) when queried with source='*' (wildcard/full list), so a
        // full-list-then-check-membership approach silently misses values
        // outside the first page (e.g. alphabetically later ones). Instead,
        // exactly like the interactive search help does when the user types
        // a value, this queries with source=<the value itself> so the
        // backend filters server-side and returns only matching entries.
        // Resolves to true/false; on OData error resolves to true (does not
        // block Save/Upload with a false positive on connectivity issues).
        _fetchIsPlantValueValid: function (sDataElement, sDivision, sDcGroup, sPlantValue) {
            if (!sDataElement) {
                console.warn("[PlantValidation] data_element vacio, no se puede verificar el Plant; se acepta el valor.");
                return Promise.resolve(true);
            }
            this._oPlantValueCache = this._oPlantValueCache || {};
            var sCacheKey = sDataElement + "|" + sDivision + "|" + sDcGroup + "|" + sPlantValue.toUpperCase();
            if (this._oPlantValueCache[sCacheKey]) {
                return this._oPlantValueCache[sCacheKey];
            }

            var oODataModel = this.getOwnerComponent().getModel();
            var oDetailModel = this.getView().getModel("detailModel");
            var sAlloc = oDetailModel.getProperty("/productAllocationObject") || oDetailModel.getProperty("/l_key_char") || "";
            if (sAlloc.length > 300) { sAlloc = sAlloc.substring(0, 300); }

            var aFilters = [
                new Filter("source",           FilterOperator.EQ, sPlantValue),
                new Filter("allocationObject", FilterOperator.EQ, sAlloc),
                new Filter("data_element",     FilterOperator.EQ, sDataElement || "")
            ];
            if (sDivision) { aFilters.push(new Filter("Division", FilterOperator.EQ, sDivision)); }
            if (sDcGroup)  { aFilters.push(new Filter("Dc_group", FilterOperator.EQ, sDcGroup)); }

            console.log("[PlantValidation] GET /ValueHelpSet?$filter=source eq '" + sPlantValue +
                "' and allocationObject eq '" + sAlloc + "' and data_element eq '" + (sDataElement || "") + "'" +
                (sDivision ? " and Division eq '" + sDivision + "'" : "") +
                (sDcGroup ? " and Dc_group eq '" + sDcGroup + "'" : ""));

            var sPlantUpper = sPlantValue.toUpperCase();
            var oPromise = new Promise(function (resolve) {
                oODataModel.read("/ValueHelpSet", {
                    filters: aFilters,
                    success: function (oData) {
                        var aItems = (oData && oData.results) ? oData.results : [];
                        var bValid = aItems.some(function (oIt) {
                            return String(oIt.Clave || "").trim().toUpperCase() === sPlantUpper;
                        });
                        console.log("[PlantValidation] Registros devueltos:", aItems.length, "| valido:", bValid);
                        resolve(bValid);
                    },
                    error: function (oErr) {
                        console.error("[PlantValidation] Error consultando ValueHelpSet, no se bloquea Save/Upload:", oErr);
                        resolve(true);
                    }
                });
            });
            this._oPlantValueCache[sCacheKey] = oPromise;
            return oPromise;
        },

        // Validates the "Plant" value of every row in aRowEntries against the
        // search help list for that row's "DC Group" (and current screen Division).
        // aRowEntries items: { rowData: <row object>, rowIndex: <index en /rows o -1> }.
        // Returns a Promise resolving to the array of row objects whose Plant
        // value is NOT present in the corresponding search help list.
        _validatePlantValues: function (aRowEntries, aColumns) {
            var that = this;
            var oFields = this._getPlantAndDcGroupFields(aColumns);
            var sPlantField = oFields.plantField;
            // La validacion Plant-pertenece-a-DC_GROUP solo aplica cuando la
            // columna DC Group esta visible; si no, se valida contra la lista
            // general del search help (sin filtro Dc_group).
            var sDcGroupField = this._isDcGroupColumnVisible() ? oFields.dcGroupField : null;

            if (!sPlantField) { return Promise.resolve([]); }

            var sDivision = (this.getView().getModel("detailModel").getProperty("/division") || "").trim();

            var oRowsByCheckKey = {};
            (aRowEntries || []).forEach(function (oEntry) {
                var oRowData = oEntry.rowData || oEntry;
                var sPlantValue = (oRowData[sPlantField] || "").toString().trim();
                if (!sPlantValue) { return; }
                // "#" es un valor especial regido por la regla propia
                // (requiere DC Group con valor), no por la lista del search help.
                if (sPlantValue === "#") { return; }

                // Misma resolucion que _onValueHelpRequest: data_element del
                // metadata de la celda (filas existentes) y, si no hay, el
                // metadata del campo.
                var sRowDataElement = "";
                var iRowIdx = oEntry.rowIndex;
                if (iRowIdx !== undefined && iRowIdx !== null && iRowIdx >= 0) {
                    var oCellMeta = (that._oCellKeys || {})[iRowIdx + "_" + sPlantField];
                    if (oCellMeta && oCellMeta.data_element) {
                        sRowDataElement = oCellMeta.data_element;
                    }
                }
                if (!sRowDataElement) {
                    var oFieldMeta = (that._oFieldMetadata || {})[sPlantField];
                    sRowDataElement = (oFieldMeta && oFieldMeta.data_element) || "";
                }

                var sDcGroupValue = sDcGroupField ? (oRowData[sDcGroupField] || "").toString().trim() : "";
                var sCheckKey = sRowDataElement + "|" + sDcGroupValue + "|" + sPlantValue.toUpperCase();
                if (!oRowsByCheckKey[sCheckKey]) {
                    oRowsByCheckKey[sCheckKey] = {
                        dataElement: sRowDataElement,
                        dcGroup: sDcGroupValue,
                        plantValue: sPlantValue,
                        rows: []
                    };
                }
                oRowsByCheckKey[sCheckKey].rows.push(oRowData);
            });

            var aCheckKeys = Object.keys(oRowsByCheckKey);
            if (aCheckKeys.length === 0) { return Promise.resolve([]); }

            return Promise.all(aCheckKeys.map(function (sCheckKey) {
                var oEntry = oRowsByCheckKey[sCheckKey];
                return that._fetchIsPlantValueValid(oEntry.dataElement, sDivision, oEntry.dcGroup, oEntry.plantValue)
                    .then(function (bValid) {
                        return { checkKey: sCheckKey, valid: bValid };
                    });
            })).then(function (aResults) {
                var aInvalidRows = [];
                aResults.forEach(function (oResult) {
                    if (!oResult.valid) {
                        aInvalidRows = aInvalidRows.concat(oRowsByCheckKey[oResult.checkKey].rows);
                    }
                });
                return aInvalidRows;
            });
        },

        _onRocChange: function (oEvent, sFieldName) {
            var oBundle = this.getView().getModel("i18n").getResourceBundle();
            var oCombo = oEvent.getSource();
            var oCtx = oCombo.getBindingContext("detailModel");
            var sValue = (oCombo.getValue() || "").trim();

            if (oCtx) {
                oCtx.getModel().setProperty(oCtx.getPath() + "/" + sFieldName, sValue);
            }

            if (sValue && !this._isRocKeyValid(sValue)) {
                MessageBox.error(oBundle.getText("msgRocNotExist"));
            }

            this._onFieldChange(oEvent);
        },

        _onFieldChange: function (oEvent) {
            jQuery.sap.log.info("Detail._onFieldChange triggered");

            // Al terminar de editar (evento "change": blur/Enter, no en cada
            // tecla de "liveChange"), elimina espacios al inicio/fin del valor
            // del campo editado. Se resuelve el path de forma generica a partir
            // del binding "value" del control + su contexto de fila, para que
            // aplique a cualquier campo editable (filas nuevas o existentes)
            // que use este handler, sin acoplarse a un nombre de campo fijo.
            if (oEvent.getId() === "change") {
                var oSource = oEvent.getSource();
                var oValueBinding = oSource.getBinding && oSource.getBinding("value");
                var oRowCtx = oSource.getBindingContext && oSource.getBindingContext("detailModel");
                if (oValueBinding && oRowCtx) {
                    var sFullPath = oRowCtx.getPath() + "/" + oValueBinding.getPath();
                    var vCurrent = oRowCtx.getModel().getProperty(sFullPath);
                    if (typeof vCurrent === "string") {
                        var sTrimmed = vCurrent.trim();
                        if (sTrimmed !== vCurrent) {
                            oRowCtx.getModel().setProperty(sFullPath, sTrimmed);
                        }
                    }
                }
            }

            var oModel = this.getView().getModel("detailModel");
            var aRows = oModel.getProperty("/rows");
            var that = this;
            if (aRows) {
                aRows.forEach(function (oRow) {
                    Object.keys(oRow).forEach(function (sKey) {
                        if (sKey.indexOf("_err_") === 0) {
                            if (that._sRocField && sKey === "_err_" + that._sRocField &&
                                oRow[that._sRocField] && !that._isRocKeyValid(oRow[that._sRocField])) {
                                return;
                            }
                            oRow[sKey] = false;
                        }
                    });
                });
                oModel.setProperty("/rows", aRows);
            }
            oModel.setProperty("/messageVisible", false);
            var bHasChanges = this._detectChanges(aRows);
            jQuery.sap.log.info("Detail._onFieldChange: hasChanges=" + bHasChanges);
            oModel.setProperty("/hasChanges", bHasChanges);
        },

        onMessageClose: function () {
            this.getView().getModel("detailModel").setProperty("/messageVisible", false);
        },

        _getSapLang: function () {
            var sLang = (sap.ui.getCore().getConfiguration().getLanguage() || "").toLowerCase().substring(0, 2);
            return sLang === "en" ? "en" : "es";
        },

        _detectChanges: function (aRows) {
            if (!this._oOriginalData || !aRows) {
                return false;
            }

            if (this._hasDeletedRows) {
                return true;
            }

            for (var i = 0; i < aRows.length; i++) {
                var oRow = aRows[i];
                if (oRow._isNew) {
                    return true;
                }
                var oOriginal = this._oOriginalData[i];
                if (!oOriginal) { continue; }

                for (var j = 0; j < EDITABLE_FIELDS.length; j++) {
                    var sField = EDITABLE_FIELDS[j];
                    if (oRow[sField] !== oOriginal[sField]) {
                        return true;
                    }
                }
            }
            return false;
        },

        _getChangedRows: function () {
            var oModel = this.getView().getModel("detailModel");
            var aRows = oModel.getProperty("/rows");
            var aChangedRows = [];

            if (!this._oOriginalData || !aRows) {
                return aChangedRows;
            }

            for (var i = 0; i < aRows.length; i++) {
                var oRow = aRows[i];
                var oOriginal = this._oOriginalData[i];
                if (!oOriginal) { continue; }

                var aChangedFields = [];
                for (var j = 0; j < EDITABLE_FIELDS.length; j++) {
                    var sField = EDITABLE_FIELDS[j];
                    if (oRow[sField] !== oOriginal[sField]) {
                        aChangedFields.push({
                            name: sField,
                            newValue: oRow[sField],
                            oldValue: oOriginal[sField]
                        });
                    }
                }

                if (oRow._isNew || aChangedFields.length > 0) {
                    aChangedRows.push({
                        rowIndex: i,
                        rowData: oRow,
                        originalData: oOriginal,
                        changedFields: aChangedFields
                    });
                }
            }

            return aChangedRows;
        },

        onCancel: function () {
            var that = this;
            this._showUnsavedPopup(function () {
                var oModel = that.getView().getModel("detailModel");
                oModel.setProperty("/hasChanges", false);
                oModel.setProperty("/editMode", false);
                // Cancelar descarta los cambios y libera de inmediato todos
                // los locks tomados por esta pantalla (liberacion explicita,
                // sin esperar expiracion por tiempo).
                that._releaseAllHeldLocks();
                var sQuotaId = oModel.getProperty("/productAllocationObject");
                var sFilterValue = (oModel.getProperty("/allocationObjectFilter") || "").trim();
                that._executeGoFilter(sQuotaId, sFilterValue);
            });
        },

        onSave: function () {
            // Un solo guardado a la vez: los clics adicionales mientras hay un
            // guardado en curso se ignoran sin mostrar ningun mensaje.
            if (this._bSaving) {
                return;
            }

            var oModel = this.getView().getModel("detailModel");
            var oBundle = this.getView().getModel("i18n").getResourceBundle();
            var aChangedRows = this._getChangedRows();

            if (aChangedRows.length === 0 && this._aDeletedRows.length === 0) {
                MessageToast.show(oBundle.getText("msgNoChanges"));
                return;
            }

            var that = this;
            this._bSaving = true;
            // Antes de guardar se confirma que el lock sigue siendo de esta
            // sesion: si otra sesion lo descarto (Discard Lock), no se guarda
            // y la tabla vuelve a solo lectura.
            this._verifyHeldLock().then(function (sState) {
                if (sState === "ok") {
                    that._saveAfterLockCheck(aChangedRows);
                    return;
                }
                that._bSaving = false;
                if (sState === "unavailable") {
                    MessageBox.error(oBundle.getText("msgLockServiceUnavailable"), {
                        actions: [MessageBox.Action.OK],
                        emphasizedAction: MessageBox.Action.OK
                    });
                    return;
                }
                MessageBox.error(oBundle.getText("msgLockDiscardedElsewhere"), {
                    actions: [MessageBox.Action.OK],
                    emphasizedAction: MessageBox.Action.OK,
                    onClose: function () {
                        // El lock ya no es de esta sesion: solo se limpia el
                        // estado local. NO se llama a _releaseAllHeldLocks
                        // porque su DELETE borraria el lock nuevo de la otra
                        // sesion (mismo usuario).
                        that._aHeldLockKeys = [];
                        that._oHeldLockedAt = {};
                        oModel.setProperty("/hasChanges", false);
                        oModel.setProperty("/editMode", false);
                        var sQuotaId = oModel.getProperty("/productAllocationObject");
                        var sFilterValue = (oModel.getProperty("/allocationObjectFilter") || "").trim();
                        that._executeGoFilter(sQuotaId, sFilterValue);
                    }
                });
            }).catch(function (oErr) {
                that._bSaving = false;
                throw oErr;
            });
        },

        _saveAfterLockCheck: function (aChangedRows) {
            var oModel = this.getView().getModel("detailModel");
            var that = this;
            // _onSaveAfterPlantCheck es sincrono hasta el POST: si termina sin
            // haber lanzado el POST (validaciones fallidas), se libera el guardado.
            var fnRunPlantCheck = function (aInvalidPlantRows) {
                that._bSavePosting = false;
                try {
                    that._onSaveAfterPlantCheck(aChangedRows, aInvalidPlantRows);
                } finally {
                    if (!that._bSavePosting) {
                        that._bSaving = false;
                    }
                }
            };
            // La validacion de Plant contra el search help no se ejecuta si el
            // guardado incluye filas eliminadas (boton DELETE, sea una fila ya
            // existente o una recien agregada): borrar una fila no debe
            // bloquearse ni condicionarse por el valor de Plant de las demas filas.
            if (this._hasDeletedRows) {
                fnRunPlantCheck([]);
                return;
            }
            var aColumnsForPlantCheck = oModel.getProperty("/columns") || [];
            var aRowDataForPlantCheck = aChangedRows.map(function (oCr) {
                return { rowData: oCr.rowData, rowIndex: oCr.rowIndex };
            });
            this._validatePlantValues(aRowDataForPlantCheck, aColumnsForPlantCheck).then(fnRunPlantCheck).catch(function (oErr) {
                that._bSaving = false;
                throw oErr;
            });
        },

        _onSaveAfterPlantCheck: function (aChangedRows, aInvalidPlantRows) {
            var oModel = this.getView().getModel("detailModel");
            var oBundle = this.getView().getModel("i18n").getResourceBundle();
            var aRows = oModel.getProperty("/rows") || [];
            var aColumns = oModel.getProperty("/columns") || [];
            var bDateError = false;
            var bRequiredError = false;
            var bEndDatePastError = false;
            var bEndDateConsumedFutureError = false;
            var bQuotaConsumedError = false;
            var bRocError = false;
            var bPlantValueError = (aInvalidPlantRows || []).length > 0;
            var oPlantDcFields = this._getPlantAndDcGroupFields(aColumns);
            var sPlantFieldForCheck = oPlantDcFields.plantField;
            var sDcGroupFieldForCheck = oPlantDcFields.dcGroupField;
            var oController = this;

            var aNonRequired = [
                "PRODALLOCCHARCVALUECOMBNCMNT",
                "PRODALLOCATIONACTIVATIONSTATUS",
                "PRODALLOCCHARCCONSTRAINTSTATUS",
                "PRODUCTALLOCATIONOBJECT",
                "PRODUCTALLOCATIONOBJECTUUID",
                "VAR_CHAR",
                "KEY_CHAR"
            ];

            aRows.forEach(function (oRow) {
                aColumns.forEach(function (oCol) {
                    oRow["_err_" + oCol.name] = false;
                });
                oRow._overlapError = false;
            });

            if (bPlantValueError && sPlantFieldForCheck) {
                aInvalidPlantRows.forEach(function (oRowData) {
                    oRowData["_err_" + sPlantFieldForCheck] = true;
                });
            }

            // El valor "#" en "Plant" solo es valido cuando el campo "DC Group"
            // de la misma linea tiene un valor.
            var bPlantHashError = false;
            if (sPlantFieldForCheck) {
                aChangedRows.forEach(function (oChangedRow) {
                    var oRowData = oChangedRow.rowData;
                    var sPlantVal = (oRowData[sPlantFieldForCheck] || "").toString().trim();
                    var sDcVal = sDcGroupFieldForCheck ?
                        (oRowData[sDcGroupFieldForCheck] || "").toString().trim() : "";
                    if (sPlantVal === "#" && !sDcVal) {
                        oRowData["_err_" + sPlantFieldForCheck] = true;
                        bPlantHashError = true;
                    }
                });
            }

            var fnNormDate = function (s) {
                if (!s) { return ""; }
                var str = String(s).trim();
                if (/^\d{8}$/.test(str)) {
                    return str.substring(0, 4) + "-" + str.substring(4, 6) + "-" + str.substring(6, 8);
                }
                return str;
            };

            var sStartField = null, sEndField = null, sQuotaQtyField = null, sConsumedQtyField = null, sRocField = null;
            aColumns.forEach(function (oCol) {
                var u = oCol.name.toUpperCase();
                var sLabelUpper = (oCol.label || "").toUpperCase().trim();
                if (u === "PRODALLOCPERDSTARTUTCDATE") { sStartField = oCol.name; }
                if (u === "PRODALLOCPERIODENDUTCDATE")  { sEndField   = oCol.name; }
                if (sLabelUpper === "QUOTA QTY") { sQuotaQtyField = oCol.name; }
                if (sLabelUpper === "CNSMD QTY") { sConsumedQtyField = oCol.name; }
                if (sLabelUpper === "ROC") { sRocField = oCol.name; }
            });

            var oTodayForCheck = new Date();
            var sTodayNorm = oTodayForCheck.getFullYear() + "-" +
                ("0" + (oTodayForCheck.getMonth() + 1)).slice(-2) + "-" +
                ("0" + oTodayForCheck.getDate()).slice(-2);

            aChangedRows.forEach(function (oChangedRow) {
                var oRowData = oChangedRow.rowData;
                var oOriginal = oChangedRow.originalData || {};

                if (oRowData._isNew) {
                    aColumns.forEach(function (oCol) {
                        var sFieldName = oCol.name;
                        var sFieldUpper = sFieldName.toUpperCase();
                        var sColLabelUpper = (oCol.label || "").toUpperCase().trim();
                        if (oController._isProdDescColumn(oCol)) { return; }
                        if (aNonRequired.indexOf(sFieldUpper) !== -1) { return; }
                        if (sColLabelUpper === "AVBL QTY" || sColLabelUpper === "CNSMD QTY") { return; }
                        var sValue = (oRowData[sFieldName] || "").toString().trim();
                        if (!sValue) {
                            oRowData["_err_" + sFieldName] = true;
                            bRequiredError = true;
                        }
                    });
                } else {
                    aColumns.forEach(function (oCol) {
                        var sFieldName = oCol.name;
                        var sFieldUpper = sFieldName.toUpperCase();
                        if (EDITABLE_FIELDS.indexOf(sFieldUpper) === -1) { return; }
                        if (aNonRequired.indexOf(sFieldUpper) !== -1) { return; }
                        var sValue = (oRowData[sFieldName] || "").toString().trim();
                        if (!sValue) {
                            oRowData["_err_" + sFieldName] = true;
                            bRequiredError = true;
                        }
                    });
                }

                var sStart = sStartField ? fnNormDate(oRowData[sStartField]) : "";
                var sEnd   = sEndField   ? fnNormDate(oRowData[sEndField])   : "";
                if (sStart && sEnd && sEnd < sStart) {
                    if (sStartField) { oRowData["_err_" + sStartField] = true; }
                    if (sEndField)   { oRowData["_err_" + sEndField]   = true; }
                    bDateError = true;
                }

                if (sEndField) {
                    var sEndValue = (oRowData[sEndField] || "").toString().trim();
                    if (!sEndValue) {
                        oRowData["_err_" + sEndField] = true;
                        bRequiredError = true;
                    } else if (sEnd) {
                        var fConsumedQtyForEnd = sConsumedQtyField ?
                            parseFloat(String(oRowData[sConsumedQtyField] || "0").replace(/,/g, "")) : 0;
                        if (!isNaN(fConsumedQtyForEnd) && fConsumedQtyForEnd > 0) {
                            var sEndOrig = (oOriginal && sEndField) ? fnNormDate(oOriginal[sEndField]) : "";
                            if (sEndOrig && sEnd < sEndOrig) {
                                oRowData["_err_" + sEndField] = true;
                                bEndDateConsumedFutureError = true;
                            }
                        } else if (sEnd < sTodayNorm) {
                            oRowData["_err_" + sEndField] = true;
                            bEndDatePastError = true;
                        }
                    }
                }

                if (sQuotaQtyField && sConsumedQtyField) {
                    var fQuotaQty = parseFloat(String(oRowData[sQuotaQtyField] || "0").replace(/,/g, ""));
                    var fConsumedQty = parseFloat(String(oRowData[sConsumedQtyField] || "0").replace(/,/g, ""));
                    if (!isNaN(fQuotaQty) && !isNaN(fConsumedQty) && fQuotaQty < fConsumedQty) {
                        oRowData["_err_" + sQuotaQtyField] = true;
                        bQuotaConsumedError = true;
                    }
                }

                if (sRocField) {
                    var sRocValue = (oRowData[sRocField] || "").toString().trim();
                    if (sRocValue && !oController._isRocKeyValid(sRocValue)) {
                        oRowData["_err_" + sRocField] = true;
                        bRocError = true;
                    }
                }
            });

            oModel.setProperty("/rows", aRows);

            if (bRocError) {
                MessageBox.error(oBundle.getText("msgRocNotExist"));
                return;
            }

            if (bPlantValueError) {
                MessageBox.error(oBundle.getText("msgPlantNotInSearchHelp"));
                return;
            }

            if (bPlantHashError) {
                MessageBox.error(oBundle.getText("msgPlantHashRequiresDcGroup"));
                return;
            }

            if (bRequiredError) {
                return;
            }

            if (bEndDatePastError) {
                MessageBox.error(oBundle.getText("msgEndDatePastError"));
                oModel.setProperty("/hasChanges", false);
                return;
            }

            if (bEndDateConsumedFutureError) {
                MessageBox.error(oBundle.getText("msgEndDateConsumedFutureError"));
                oModel.setProperty("/hasChanges", false);
                return;
            }

            if (bDateError) {
                MessageBox.error(oBundle.getText("msgDateRangeError"));
                oModel.setProperty("/hasChanges", false);
                return;
            }

            if (bQuotaConsumedError) {
                MessageBox.error("Quota Qty must be greater than or equal to Cnsmd QTy.");
                oModel.setProperty("/hasChanges", false);
                return;
            }

            // --- Date overlap validation across all rows with same key fields ---
            // Key fields for the overlap (non-identical dates) case = only
            // Material Number and Plant, regardless of other characteristics
            // (e.g. Storage Location) the table may have. Matched by label since
            // the technical field name does not necessarily equal "MATNR"/"WERKS".
            var aKeyFields = aColumns.filter(function (c) {
                var lbl = (c.label || "").toLowerCase();
                return lbl.indexOf("material") !== -1 ||
                    lbl.indexOf("plant") !== -1 ||
                    lbl.indexOf("centro") !== -1;
            }).map(function (c) { return c.name; });
            console.log("[DateConflict] Columnas usadas como key fields (Material/Plant):", aKeyFields);

            // Dynamic fields to the left of "Status", excluding "Allocation Object".
            // Used only when the two compared rows have IDENTICAL dates: in that case
            // a conflict is only raised if ALL these fields match exactly (trimmed).
            var iCsIdxLeft = -1;
            aColumns.forEach(function (oCol, iIdx) {
                if (oCol.name.toUpperCase().indexOf("STATUS") !== -1 && iCsIdxLeft === -1) { iCsIdxLeft = iIdx; }
            });
            var aLeftFields = (iCsIdxLeft >= 0 ? aColumns.slice(0, iCsIdxLeft) : aColumns.slice())
                .filter(function (c) {
                    var u = c.name.toUpperCase();
                    var lbl = (c.label || "").toLowerCase();
                    return u.indexOf("PRODUCTALLOCATIONOBJECT") === -1 &&
                        lbl.indexOf("allocation object") === -1 &&
                        u.slice(-4) !== "DESC";
                }).map(function (c) { return c.name; });
            console.log("[DateConflict] Campos a la izquierda de Status (sin Allocation Object):", aLeftFields);

            var oGroups = {};
            aRows.forEach(function (oRow, iIdx) {
                var sGroupKey = aKeyFields.map(function (f) { return oRow[f] || ""; }).join("|");
                if (!oGroups[sGroupKey]) { oGroups[sGroupKey] = []; }
                oGroups[sGroupKey].push({ idx: iIdx, row: oRow });
            });

            var bOverlapError = false;
            Object.keys(oGroups).forEach(function (sGK) {
                var aGrp = oGroups[sGK];
                if (aGrp.length < 2) { return; }
                for (var ii = 0; ii < aGrp.length; ii++) {
                    for (var jj = ii + 1; jj < aGrp.length; jj++) {
                        var rA = aGrp[ii].row, rB = aGrp[jj].row;
                        var asStart = sStartField ? fnNormDate(rA[sStartField]) : "";
                        var asEnd   = sEndField   ? fnNormDate(rA[sEndField])   : "";
                        var bsStart = sStartField ? fnNormDate(rB[sStartField]) : "";
                        var bsEnd   = sEndField   ? fnNormDate(rB[sEndField])   : "";
                        if (!asStart || !asEnd || !bsStart || !bsEnd) { continue; }

                        console.log("[DateConflict] Comparando fila", aGrp[ii].idx, "(inicio:", asStart, ", fin:", asEnd, ") con fila", aGrp[jj].idx, "(inicio:", bsStart, ", fin:", bsEnd, ")");

                        var bConflict = false;

                        if (asStart <= bsEnd && bsStart <= asEnd) {
                            console.log("[DateConflict] Fechas se traslapan, comparando aLeftFields entre fila", aGrp[ii].idx, "y fila", aGrp[jj].idx, ":");
                            bConflict = aLeftFields.every(function (f) {
                                var vA = String(rA[f] || "").trim();
                                var vB = String(rB[f] || "").trim();
                                console.log("  [DateConflict] Campo", f, "-> fila", aGrp[ii].idx, ":", JSON.stringify(vA), "| fila", aGrp[jj].idx, ":", JSON.stringify(vB), "| coincide:", vA === vB);
                                return vA === vB;
                            });
                        }

                        if (bConflict) {
                            console.log("[DateConflict] Date conflict detectado entre fila", aGrp[ii].idx, "y fila", aGrp[jj].idx);
                            aRows[aGrp[ii].idx]._overlapError = true;
                            aRows[aGrp[jj].idx]._overlapError = true;
                            bOverlapError = true;
                        }
                    }
                }
            });

            if (bOverlapError) {
                oModel.setProperty("/rows", aRows);
                MessageBox.error(oBundle.getText("msgDateOverlapError"));
                oModel.setProperty("/hasChanges", false);
                return;
            }

            var sFecIni = oModel.getProperty("/fec_ini");

            var oColLabels = {};
            aColumns.forEach(function (c) { oColLabels[c.name] = c.label || c.name; });

            var aSentRowsInfo = aChangedRows.map(function (oRow) {
                var sReason = oRow.rowData._isNew ? "nueva" : "modificada";
                var aChangedCols = [];
                if (!oRow.rowData._isNew && oRow.changedFields) {
                    aChangedCols = oRow.changedFields.map(function (cf) {
                        return oColLabels[cf.name] || cf.name;
                    });
                }
                return { rowIndex: oRow.rowIndex, reason: sReason, columns: aChangedCols };
            }).concat(this._aDeletedRows.map(function (oDel) {
                return { rowIndex: oDel.rowIndex, reason: "eliminada", columns: [] };
            }));
            // console.log("[onSave] Líneas enviadas al OData y razón:", aSentRowsInfo);

            oModel.setProperty("/busy", true);
            MessageToast.show(oBundle.getText("msgSaving"));

            var that = this;
            var aPayloadItems = this._buildPayloadArray(aChangedRows, sFecIni);

            this._bSavePosting = true;
            this._executePost(aPayloadItems)
                .then(function (oSapMsg) {
                    that._bSaving = false;
                    if (oSapMsg && oSapMsg.text) {
                        var sType = "Information";
                        var sSev = (oSapMsg.severity || "").toLowerCase();
                        if (sSev === "success") { sType = "Success"; }
                        else if (sSev === "warning" || sSev === "w") { sType = "Warning"; }
                        else if (sSev === "error" || sSev === "e") { sType = "Error"; }
                        oModel.setProperty("/messageText", oSapMsg.text);
                        oModel.setProperty("/messageType", sType);
                        oModel.setProperty("/messageVisible", true);
                        if (sType === "Error") {
                            that._restoreDeletedRowsAfterSaveError();
                            oModel.setProperty("/busy", false);
                            oModel.setProperty("/hasChanges", false);
                            return;
                        }
                    } else {
                        oModel.setProperty("/messageText", oBundle.getText("msgSaveSuccess"));
                        oModel.setProperty("/messageType", "Success");
                        oModel.setProperty("/messageVisible", true);
                    }
                    that._hasDeletedRows = false;
                    that._aDeletedRows = [];
                    oModel.setProperty("/cancelForceEnabled", true);
                    // Se deshabilita SAVE de inmediato: los cambios ya se guardaron
                    // y la recarga puede tardar.
                    oModel.setProperty("/hasChanges", false);
                    var sObj = oModel.getProperty("/productAllocationObject");
                    oModel.setProperty("/busy", true);
                    that._loadDynamicFields(sObj);
                })
                .catch(function (oError) {
                    that._bSaving = false;
                    that._restoreDeletedRowsAfterSaveError();
                    oModel.setProperty("/busy", false);
                    oModel.setProperty("/hasChanges", false);
                    var sMsg = oBundle.getText("msgSaveError");
                    try {
                        var oResp = JSON.parse(oError.responseText);
                        sMsg = oResp.error.message.value || sMsg;
                    } catch (e) {}
                    MessageBox.error(sMsg);
                });
        },

        _restoreDeletedRowsAfterSaveError: function () {
            if (!this._aDeletedRows || this._aDeletedRows.length === 0) { return; }

            var oModel = this.getView().getModel("detailModel");
            var aRows = oModel.getProperty("/rows") || [];
            var aDeletedRows = this._aDeletedRows.slice().sort(function (a, b) {
                return a.rowIndex - b.rowIndex;
            });

            var that = this;
            aDeletedRows.forEach(function (oDeletedEntry) {
                var iIndex = Math.min(oDeletedEntry.rowIndex, aRows.length);
                var oRowCopy = JSON.parse(JSON.stringify(oDeletedEntry.rowData));
                aRows.splice(iIndex, 0, oRowCopy);
                if (that._oOriginalData) {
                    var oOrigCopy = JSON.parse(JSON.stringify(oDeletedEntry.rowData));
                    that._oOriginalData.splice(Math.min(iIndex, that._oOriginalData.length), 0, oOrigCopy);
                }
            });

            this._aDeletedRows = [];
            this._hasDeletedRows = false;
            oModel.setProperty("/rows", aRows);
            oModel.setProperty("/rowCount", Math.min(aRows.length, 15));
            oModel.setProperty("/hasChanges", this._getChangedRows().length > 0);
        },

        _buildPayloadArray: function (aChangedRows, sFecIni) {
            var that = this;
            var oModel = this.getView().getModel("detailModel");
            var aColumns = oModel.getProperty("/columns") || [];
            var oFieldsMap = {};

            aColumns.forEach(function (oCol) {
                var sFieldName = oCol.name;
                var oFieldMeta = that._oFieldMetadata[sFieldName] || {};

                oFieldsMap[sFieldName] = {
                    name: sFieldName,
                    tablename: oFieldMeta.tabname || "PAL",
                    description: oCol.label || "",
                    position: oFieldMeta.position || "",
                    key: "",
                    type: "C",
                    length: "",
                    fec_ini: that._toODataDate(sFecIni) || "",
                    fec_fin: "",
                    DataSetAsoc: []
                };
            });

            // --- Determine ind_ope='Q' for rows sharing material+centro+startDate+endDate ---
            var sMaterialField = null, sCentroField = null;
            aColumns.forEach(function (oCol) {
                var lbl = (oCol.label || "").toLowerCase();
                if (!sMaterialField && lbl.indexOf("material") !== -1) { sMaterialField = oCol.name; }
                if (!sCentroField  && (lbl.indexOf("centro") !== -1 || lbl.indexOf("plant") !== -1)) { sCentroField = oCol.name; }
            });
            var sStartField = "PRODALLOCPERDSTARTUTCDATE";
            var sEndField   = "PRODALLOCPERIODENDUTCDATE";

            var aAllRows = oModel.getProperty("/rows") || [];
            var oGroupCount = {};
            aAllRows.forEach(function (oRow) {
                var sGK = (sMaterialField ? (oRow[sMaterialField] || "") : "") + "|" +
                          (sCentroField   ? (oRow[sCentroField]   || "") : "") + "|" +
                          (oRow[sStartField] || "") + "|" + (oRow[sEndField] || "");
                oGroupCount[sGK] = (oGroupCount[sGK] || 0) + 1;
            });
            var oQRows = {};
            aChangedRows.forEach(function (oChangedRow) {
                var d = oChangedRow.rowData;
                var sGK = (sMaterialField ? (d[sMaterialField] || "") : "") + "|" +
                          (sCentroField   ? (d[sCentroField]   || "") : "") + "|" +
                          (d[sStartField] || "") + "|" + (d[sEndField] || "");
                var bDatesModified = d["_isNew"] ||
                    (d[sStartField + "_old"] != null && d[sStartField + "_old"] !== d[sStartField]) ||
                    (d[sEndField   + "_old"] != null && d[sEndField   + "_old"] !== d[sEndField]);
                if (oGroupCount[sGK] > 1 && bDatesModified) { oQRows[oChangedRow.rowIndex] = true; }
            });
            // -----------------------------------------------------------------------

            aChangedRows.forEach(function (oChangedRow) {
                var iRowIndex = oChangedRow.rowIndex;
                var oRowData = oChangedRow.rowData;

                aColumns.forEach(function (oCol) {
                    var sFieldName = oCol.name;

                    var sCellKey = iRowIndex + "_" + sFieldName;
                    var oCellMeta = that._oCellKeys[sCellKey] || {};

                    var sCurrentValue = oRowData[sFieldName] || "";
                    var sOldRaw = oRowData[sFieldName + "_old"];
                    var sOldValue = oRowData["_isNew"] ? "" : (sOldRaw != null ? String(sOldRaw) : sCurrentValue);
                    if (sFieldName.toUpperCase() === "PRODALLOCATIONACTIVATIONSTATUS") {
                        var oStatusEn = { "activos": "Active", "inactivos": "Inactive", "active": "Active", "inactive": "Inactive" };
                        sCurrentValue = oStatusEn[sCurrentValue.toLowerCase()] || sCurrentValue;
                        sOldValue    = oStatusEn[sOldValue.toLowerCase()]    || sOldValue;
                    }

                    var sUpperName = sFieldName.toUpperCase();
                    if (sUpperName === "PRODALLOCPERDSTARTUTCDATE" || sUpperName === "PRODALLOCPERIODENDUTCDATE") {
                        sCurrentValue = that._normalizeDateValue(sCurrentValue, oRowData, sFieldName);
                        sOldValue = that._normalizeDateValue(sOldValue, oRowData, sFieldName);
                    }

                    if (sUpperName === "VAR_CHAR") {
                        var sBackedUpAlloc = oRowData.PRODUCTALLOCATIONOBJECT || oCellMeta.productallocationobject || oRowData.productallocationobject || "";
                        if (sCurrentValue === "-" && sBackedUpAlloc) { sCurrentValue = sBackedUpAlloc; }
                        if (sOldValue === "-" && sBackedUpAlloc) { sOldValue = sBackedUpAlloc; }
                    }

                    var oDataItem = {
                        key: oCellMeta.key || "",
                        tabname: oCellMeta.tabname || "PAL",
                        name: sFieldName,
                        Value: sCurrentValue,
                        Value_old: sOldValue,
                        position: String(iRowIndex + 1),
                        prodallocationtimeseriesuuid: oCellMeta.prodallocationtimeseriesuuid || oRowData.prodallocationtimeseriesuuid || "",
                        productallocationobject: oCellMeta.productallocationobject || oRowData.productallocationobject || "",
                        CHARCVALUECOMBINATIONUUID: oCellMeta.CHARCVALUECOMBINATIONUUID || oRowData.CHARCVALUECOMBINATIONUUID || "",
                        PRODALLOCPERDSTARTUTCDATETIME: oCellMeta.PRODALLOCPERDSTARTUTCDATETIME || oRowData.PRODALLOCPERDSTARTUTCDATETIME || "",
                        PRODALLOCPERIODENDUTCDATETIME: oCellMeta.PRODALLOCPERIODENDUTCDATETIME || oRowData.PRODALLOCPERIODENDUTCDATETIME || "",
                        productallocationsequence: oCellMeta.productallocationsequence || oRowData.productallocationsequence || "",
                        fec_ini: that._toODataDate(sFecIni) || "",
                        ind_ope: oQRows[iRowIndex] ? "Q" : (oCellMeta.ind_ope || "")
                    };

                    oFieldsMap[sFieldName].DataSetAsoc.push(oDataItem);
                });
            });

            this._aDeletedRows.forEach(function (oDeletedEntry, iDelIdx) {
                var iRowIndex = oDeletedEntry.rowIndex;
                var oRowData = oDeletedEntry.rowData;
                // La "position" debe ser unica dentro del payload para no
                // colisionar con la de una fila actual (modificada/nueva)
                // que haya quedado con el mismo indice tras el splice de
                // la fila eliminada (por ejemplo: copiar una fila y luego
                // eliminar el original hace que la copia recorra al indice
                // que tenia el original). Se usa un offset fuera del rango
                // de filas actuales para garantizar unicidad.
                var iDelPosition = aAllRows.length + iDelIdx + 1;

                aColumns.forEach(function (oCol) {
                    var sFieldName = oCol.name;

                    var sCellKey = iRowIndex + "_" + sFieldName;
                    var oCellMeta = that._oCellKeys[sCellKey] || {};

                    var sDelOldValue = oRowData[sFieldName + "_old"] || oRowData[sFieldName] || "";
                    if (sFieldName.toUpperCase() === "PRODALLOCATIONACTIVATIONSTATUS") {
                        var oStatusEnDel = { "activos": "Active", "inactivos": "Inactive", "active": "Active", "inactive": "Inactive" };
                        sDelOldValue = oStatusEnDel[sDelOldValue.toLowerCase()] || sDelOldValue;
                    }

                    var sDelUpperName = sFieldName.toUpperCase();
                    if (sDelUpperName === "PRODALLOCPERDSTARTUTCDATE" || sDelUpperName === "PRODALLOCPERIODENDUTCDATE") {
                        sDelOldValue = that._normalizeDateValue(sDelOldValue, oRowData, sFieldName);
                    }
                    if (sDelUpperName === "VAR_CHAR" && sDelOldValue === "-") {
                        var sDelBackedUpAlloc = oRowData.PRODUCTALLOCATIONOBJECT || oCellMeta.productallocationobject || oRowData.productallocationobject || "";
                        if (sDelBackedUpAlloc) { sDelOldValue = sDelBackedUpAlloc; }
                    }
                    var oDataItem = {
                        key: oCellMeta.key || "",
                        tabname: oCellMeta.tabname || "PAL",
                        name: sFieldName,
                        Value: "",
                        Value_old: sDelOldValue,
                        position: String(iDelPosition),
                        prodallocationtimeseriesuuid: oCellMeta.prodallocationtimeseriesuuid || oRowData.prodallocationtimeseriesuuid || "",
                        productallocationobject: oCellMeta.productallocationobject || oRowData.productallocationobject || "",
                        CHARCVALUECOMBINATIONUUID: oCellMeta.CHARCVALUECOMBINATIONUUID || oRowData.CHARCVALUECOMBINATIONUUID || "",
                        PRODALLOCPERDSTARTUTCDATETIME: oCellMeta.PRODALLOCPERDSTARTUTCDATETIME || oRowData.PRODALLOCPERDSTARTUTCDATETIME || "",
                        PRODALLOCPERIODENDUTCDATETIME: oCellMeta.PRODALLOCPERIODENDUTCDATETIME || oRowData.PRODALLOCPERIODENDUTCDATETIME || "",
                        productallocationsequence: oCellMeta.productallocationsequence || oRowData.productallocationsequence || "",
                        fec_ini: that._toODataDate(sFecIni) || "",
                        ind_ope: oCellMeta.ind_ope || ""
                    };

                    if (oFieldsMap[sFieldName]) {
                        oFieldsMap[sFieldName].DataSetAsoc.push(oDataItem);
                    }
                });
            });

            var aPayload = [];
            for (var sKey in oFieldsMap) {
                if (oFieldsMap.hasOwnProperty(sKey) && oFieldsMap[sKey].DataSetAsoc.length > 0) {
                    aPayload.push(oFieldsMap[sKey]);
                }
            }

            return aPayload;
        },

        _executePost: function (aPayload) {
            // console.log("[DynamicTable] _executePost llamado con " + (aPayload ? aPayload.length : 0) + " FieldSet(s)");

            var oODataModel = this.getOwnerComponent().getModel();

            var sDivision = (this.getView().getModel("detailModel").getProperty("/division") || "").trim();

            var oData = {
                name: "",
                tablename: "PAL",
                Division: sDivision,
                DataSetAsoc: []
            };

            aPayload.forEach(function (oFieldSet) {
                var aDataItems = oFieldSet.DataSetAsoc || [];
                aDataItems.forEach(function (oItem) {
                    oData.DataSetAsoc.push(oItem);
                });
            });

            // console.log("[DynamicTable] Ejecutando POST /DynamicFieldSet");
            // console.log("[DynamicTable] Total DataSetAsoc items: " + (oData.DataSetAsoc ? oData.DataSetAsoc.length : 0));
            // try {
            //     console.log("[DynamicTable] Payload enviado al servicio ODATA /DynamicFieldSet:\n" + JSON.stringify(oData, null, 2));
            // } catch (e) {
            //     console.log("[DynamicTable] No se pudo serializar payload a JSON", e);
            // }
            if (typeof window !== "undefined") {
                window._lastZqPayload = oData;
                window._lastODataPayload = oData;
                // console.log("[DynamicTable] Payload ODATA accesible en window._lastODataPayload");
            }

            return new Promise(function (resolve, reject) {
                oODataModel.create("/DynamicFieldSet", oData, {
                    success: function (oData, oResponse) {
                        var oSapMsg = null;
                        try {
                            var sHeader = oResponse && oResponse.headers && oResponse.headers["sap-message"];
                            if (sHeader) {
                                var oParsed = JSON.parse(sHeader);
                                oSapMsg = { text: oParsed.message || "", severity: oParsed.severity || "" };
                            }
                        } catch (e) {}
                        resolve(oSapMsg);
                    },
                    error: function (oError) {
                        reject(oError);
                    }
                });
            });
        }

    });
});
