sap.ui.define([
    "sap/ui/core/mvc/Controller",
    "sap/ui/export/library",
    "sap/ui/export/Spreadsheet",
    "sap/m/MessageBox"
],
    function (Controller, exportLibrary, Spreadsheet, MessageBox) {
        "use strict";

        return Controller.extend("bcbsmn.com.coupeinvrpt.controller.Main", {
            onInit: function () {
                var oModel = this.getOwnerComponent().getModel();
                oModel.setSizeLimit(999999);

                var oList = this.byId("Table");
                this._oList = oList;

                this.oBusyDialog = new sap.m.BusyDialog();

            },
            onSearch: function (oEvent) {

                /** Check if date is entered */
                var oDate = this.getView().byId("fcDate");
                if (oDate.mProperties.value === "") {
                    MessageBox.show("Fill in all required entry fields", {
                        icon: sap.m.MessageBox.Icon.ERROR,
                        title: "Error"
                    });
                    return;
                }

                /** open busy indicator */
                this.oBusyDialog.open();

                /** get filter values */
                var aFilters = this._getFilterValues();

                /** get data and bind to table */
                var oTable = this.getView().byId("Table");
                oTable.bindRows({
                    path: "/InvoiceDetailsSet", filters: aFilters,
                });
                oTable.getBinding("rows").refresh();

                /** update record count */
                this._updateListItemCount();

                /** close busy indicator */
                this.oBusyDialog.close();
            },
            onClear: function () {
                this.oBusyDialog.open();
                /** clear filter fields */
                this.getView().byId("fcDate").setValue(null);
                this.getView().byId("fcPlan").setSelectedKeys(null);
                this.getView().byId("fcClientnumber").setSelectedKeys(null);
                this.getView().byId("fcProductcode").setSelectedKeys(null);

                /** reload data without any filters */
                var aCurrentFilterValues = [];
                this._oList.bindRows({
                    path: "/InvoiceDetailsSet", filters: aCurrentFilterValues
                });
                this._oList.getBinding("rows").refresh();

                this._updateListItemCount();

                /** Close Busy Dialog */
                this.oBusyDialog.close();
            },
            onExcelDownload: function () {
                var EdmType = exportLibrary.EdmType;
                var oDataBinding = this.byId("Table").getBinding("rows");
                var sServicePath = "/sap.app/dataSources/mainService/uri";
                var sServiceUrl = this.getOwnerComponent().getManifestEntry(sServicePath);

                var aCols = []; var oName;
                aCols = this._DetailReportExcel();
                oName = "Coupe Blue Partner Detail Report";

                const currentdate = new Date();

                var oFilename = oName + "_" +
                    ("0" + (currentdate.getMonth() + 1)).slice(-2) +
                    ("0" + currentdate.getDate()).slice(-2) +
                    currentdate.getFullYear() + "_" +
                    currentdate.getHours() +
                    currentdate.getMinutes() +
                    currentdate.getSeconds() + ".xlsx";

                var mSettings = {
                    workbook: {
                        columns: aCols,
                        context: { sheetName: "Sheet 1" },
                    },
                    dataSource: {
                        type: "OData",
                        useBatch: false,
                        serviceUrl: sServiceUrl,
                        headers: oDataBinding.getModel().getHeaders(),
                        dataUrl: oDataBinding.getDownloadUrl(),
                        count: oDataBinding.getLength(),
                        sizeLimit: 100000,
                    },
                    fileName: oFilename,
                    worker: false,
                };
                var oSheet = new Spreadsheet(mSettings);
                oSheet
                    .build()
                    .then(function () {
                        MessageToast.show("Spreadsheet export has finished");
                    })
                    .finally(function () {
                        oSheet.destroy();
                    });

            },
            _getFilterValues: function (oEvent) {
                var aFilterValues = [];
                var ToDate;

                /* Validity Date */
                var oDate = this.getView().byId("fcDate");
                if (oDate.mProperties.value !== "") {
                    const myArray = oDate.mProperties.value.split("-");
                    if (myArray[0].replace(/\s/g, '') === myArray[1].replace(/\s/g, '')) {
                        ToDate = oDate.mProperties.dateValue;
                    } else {
                        ToDate = oDate.mProperties.secondDateValue;
                    }
                    aFilterValues.push(new sap.ui.model.Filter("InvoiceDate", "BT", oDate.mProperties.dateValue,
                        ToDate));
                }

                /** get Plan number */
                var oPlan = this.byId("fcPlan").getSelectedKeys();
                oPlan.forEach(cc => aFilterValues.push(new sap.ui.model.Filter("PlanNumber", "EQ", cc)));

                /** get Product code*/
                var oProduct = this.byId("fcProductcode").getSelectedKeys();
                oProduct.forEach(cc => aFilterValues.push(new sap.ui.model.Filter("ProductCode", "EQ", cc)));

                /** get Client number*/
                var oClient = this.byId("fcClientnumber").getSelectedKeys();
                oClient.forEach(cc => aFilterValues.push(new sap.ui.model.Filter("ClientNumber", "EQ", cc)));

                return aFilterValues;
            },
            _updateListItemCount: function () {
                var that = this;

                /** update total record count */
                var oBinding = this.getView().byId("Table").getBinding("rows");
                oBinding.attachChange(function (sReason) {
                    that.getView().byId("tTabHeader").setText("Results (" + oBinding.getLength() + ")");
                });
            },
            _DetailReportExcel: function () {
                var EdmType = exportLibrary.EdmType;

                var aCols = [{
                    label: "Plan Number",
                    property: "PlanNumber",

                },

                {
                    label: "Plan Name",
                    property: "PlanName",

                },
                {
                    label: "Invoice Number",
                    property: "Belnr",

                },

                {
                    label: "Invoice Date",
                    property: "InvoiceDate",
                    type: EdmType.Date
                },
                {
                    label: "Coverage Month",
                    property: "CoverageMonth",

                },
                {
                    label: "Client Number",
                    property: "ClientNumber",

                },
                {
                    label: "Client Name",
                    property: "ClientName",

                },
                {
                    label: "Product Code",
                    property: "ProductCode",

                },
                {
                    label: "Product Name",
                    property: "ProductName",

                },
                {
                    label: "Profit Center",
                    property: "Prctr",

                },
                {
                    label: "Effective Date",
                    property: "EffectiveDate",
                    type: EdmType.Date
                },
                {
                    label: "Subscriber Count",
                    property: "SubCount",

                },
                {
                    label: "Rate",
                    property: "Rate",
                    type: EdmType.Number,
                    scale: 2,
                    delimiter: true,
                },
                {
                    label: "Amount",
                    property: "Amount",
                    type: EdmType.Number,
                    scale: 2,
                    delimiter: true,
                },
                {
                    label: "Retro Activity",
                    property: "RetroInd",

                },
                {
                    label: "Fiscal Year",
                    property: "Gjahr",

                },

                ];

                return aCols;
            }
        });
    });
