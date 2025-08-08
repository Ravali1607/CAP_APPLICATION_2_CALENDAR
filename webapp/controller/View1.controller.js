sap.ui.define([
    "sap/ui/core/mvc/Controller",
    "sap/ui/export/Spreadsheet",
    "sap/m/MessageToast",
    "sap/m/MessageBox"

], (Controller, Spreadsheet, MessageToast, MessageBox) => {
    "use strict";
    var that;
    return Controller.extend("application2calendar.controller.View1", {
        onInit() {
            that = this;
            var jQueryScript = document.createElement('script');

            jQueryScript.setAttribute('src', 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.17.2/xlsx.full.min.js');

            document.head.appendChild(jQueryScript);
        },

        onDate: function (date) {
            if (date) {
                var oDate = new Date((date - 25569) * 86400 * 1000);
                var oDateFormat = sap.ui.core.format.DateFormat.getDateInstance({ pattern: "dd-MM-yyyy" });
                return oDateFormat.format(new Date(oDate));
            }
        },

        onDownload: function () {
            var oModel = this.getView().getModel("oModel");
            var rows = oModel.getData();

            // ---- Get headers from table ----
            var oTable = this.getView().byId("table1");
            var aColumns = oTable.getColumns();
            var aHeaders = aColumns.map(col => col.getHeader().getText());

            // ---- Download empty header sheet ----
            if (!Array.isArray(rows) || rows.length === 0) {
                // const worksheet = XLSX.utils.aoa_to_sheet([aHeaders]);  // only headers
                // const workbook = XLSX.utils.book_new();
                // XLSX.utils.book_append_sheet(workbook, worksheet, "Calendar");
                // XLSX.writeFile(workbook, "Calendar.xlsx");
                // return;
                sap.m.MessageToast.show("No data available to download");
                return;
            }
        
            // ---- Prepare worksheet ----
            const worksheet = XLSX.utils.json_to_sheet(rows, { skipHeader: true });
            XLSX.utils.sheet_add_aoa(worksheet, [aHeaders], { origin: "A1" });
        
            const workbook = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(workbook, worksheet, "Calendar");
        
            XLSX.writeFile(workbook, "Calendar.xlsx");
        },

        onUpload: function () {
            if (that.upload) {
                that.upload.destroy();  // destroy old instance
            }
            that.upload = sap.ui.xmlfragment("application2calendar.fragment.upload", that);
            sap.ui.getCore().byId("fileUploader").setValue("");
            that.upload.open();
        },        

        fileUpload: function (oEvent) {
            var files = oEvent.getParameter("files");
            if (files.length > 0 && files) {
                var file = files[0];
                var reader = new FileReader();
                var tableData = [];
                reader.onload = function (e) {
                    var data = e.target.result;
                    var workbook = XLSX.read(data, {
                        type: "array"
                    });
                    workbook.SheetNames.forEach(sheetName => {
                        var xl_row_data = XLSX.utils.sheet_to_row_object_array(workbook.Sheets[sheetName]);
                        tableData = [...tableData, ...xl_row_data]
                    });
                    that.uploadedData = tableData
                    MessageToast.show("File data fetched succesfullly, click upload to save");
                }
                reader.onerror = function (ex) {
                    console.log(ex);
                    MessageToast.show("Error while reading a file")
                }
                reader.readAsArrayBuffer(file);
            } else {
                MessageToast.show("Please select a file");
            }
        },

        uploadExcel: function () {
            if (!this.uploadedData || this.uploadedData.length === 0) {
                sap.m.MessageToast.show("No data to upload. Please select a file first.");
                return;
            }

            // ---- Get existing data ----
            var oModel = this.getView().getModel("oModel");
            var existingData = oModel.getData();
            if (!Array.isArray(existingData)) {
                existingData = [];
            }

            this.uploadedData.forEach(item => {
                item.PERIODEND = Math.floor(item.PERIODEND);
                let start = this.parseExcelDate(item.PERIODSTART);
                let end = this.parseExcelDate(item.PERIODEND);
                let adjusted = this.adjustDays(start,end);
                item.PERIODSTART = this.toExcelSerial(adjusted.startDate);
                item.PERIODEND = this.toExcelSerial(adjusted.endDate);
            });

            // ---- Remove duplicates ----
            let uniqueNewData = [];
            for (var i = 0; i < this.uploadedData.length; i++) {
                var newItem = this.uploadedData[i];
                var isDuplicate = false;
                for (var j = 0; j < existingData.length; j++) {
                    if (
                        existingData[j].LEVEL === newItem.LEVEL &&
                        existingData[j].PERIODSTART === newItem.PERIODSTART &&
                        existingData[j].PERIODEND === newItem.PERIODEND
                    ) {
                        isDuplicate = true;
                        break;
                    }
                }
                if (!isDuplicate) {
                    uniqueNewData.push(newItem);
                }
            }

            if (uniqueNewData.length === 0) {
                sap.m.MessageToast.show("All rows in the new file are duplicates. Nothing to upload.");
                return;
            }

            // ---- Check continuity only if old data exists ----
            if (existingData.length > 0) {
                // Find last end date in old data
                var lastEndDate = new Date(existingData[existingData.length - 1].PERIODEND);

                // Find first start date in new data
                var newStartDate = new Date(uniqueNewData[0].PERIODSTART);

                // Continuity: Next start date must match last end date + 1
                var expectedStart = new Date(lastEndDate);
                // console.log(new Date((lastEndDate - 25569) * 86400 * 1000));
                // console.log(new Date((newStartDate - 25569) * 86400 * 1000));
                // console.log(new Date((expectedStart - 25569) * 86400 * 1000));
                if (newStartDate.getTime() !== expectedStart.getTime() + 1) {
                    that.upload.close();
                    MessageBox.error("Data continuity error!");
                    return;                    
                }
            }
            // ---- Merge & Save ----
            var finalData = existingData.concat(uniqueNewData);
            
            // ---- check continuity across all rows ----
            var continuityCheck = that.checkContinuity(finalData)
            if(continuityCheck){
                that.upload.close();
                MessageBox.error(continuityCheck);
                return;
            }

            // ---- Update model ----
            this.finalData = this.onSort(finalData);
            oModel.setData(this.finalData);
            oModel.refresh(true);

            that.upload.close();
            sap.m.MessageToast.show("Data uploaded successfully (duplicates removed & continuity checked).");
        },


        onSort: function (aData) {
            const order = { "W": 1, "M": 2, "Q": 3 };
            aData.sort((a, b) => {
                return (order[(a.LEVEL)]) - (order[(b.LEVEL)]);
            });
            return aData;
        },

        checkContinuity: function (data) {
            // Parse Excel/string dates to JS Date
            data.forEach(d => {
                d._start = this.parseExcelDate(d.PERIODSTART)
                d._end = this.parseExcelDate(d.PERIODEND)
            });
            
            // Group by LEVEL
            var groups = {}; 
            for (var i = 0; i < data.length; i++) {
                var item = data[i];
                var level = item.LEVEL;

                if (!groups[level]) {
                    groups[level] = [];
                }
                groups[level].push(item);
            }
           
            // Check continuity per LEVEL
            for (let level in groups) {
                let array = groups[level];
                array.sort((a, b) => a._start - b._start); // sort by start date
        
                
                for (let i = 0; i < array.length; i++) {
                    let expected = new Date(array[i]._end);
                    expected.setDate(expected.getDate() + 1);
                    if(array.length -1 == i){
                        break;
                    }
                    if (array[i + 1]._start.getTime() !== expected.getTime()) {
                        return `Continuity error in LEVEL ${level}: Expected ${this.formatJSDate(expected)} but found ${this.onDate(array[i + 1].PERIODSTART)}`;
                    }
                }
            }
            // return null; // No errors
        },

        formatJSDate: function (oDate) {
            var oDateFormat = sap.ui.core.format.DateFormat.getDateInstance({ pattern: "dd-MM-yyyy" });
            return oDateFormat.format(oDate);
        },
        
        parseExcelDate: function(date){
            return  new Date((date - 25569) * 86400 * 1000);
        },

        toExcelSerial: function(jsDate) {
            const dateUTC = new Date(Date.UTC(1899, 11, 30)); 
            return Math.floor((jsDate - dateUTC) / (1000 * 60 * 60 * 24));
        },

        onCancel:function(){
            that.upload.close();
        },

        adjustDays: function(start, end) {
            // Adjust START date to Wednesday
            let startDate = new Date(start);
            while (startDate.getDay() !== 3) { // 3 = Wednesday
                startDate.setDate(startDate.getDate() + 1);
            }
        
            // Adjust END date to Tuesday
            let endDate = new Date(end);
            while (endDate.getDay() !== 2) { // 2 = Tuesday
                endDate.setDate(endDate.getDate() + 1);
            }
        
            return { startDate, endDate };
        }
        
    });
});


// adjustDays: function(start,end,level){
        //     let startDate = new Date(start);
        //     let dayDiff = 3 - startDate.getDay();
        //     if(dayDiff < 0){
        //         dayDiff +=7;
        //     }
        //     startDate.setDate(startDate.getDate() + dayDiff);

        //     let endDate = new Date(end);
        //     let endDayDiff = 2 - endDate.getDay();
        //         if(endDayDiff < 0){
        //             endDayDiff +=7;
        //         }
        //     if(level === 'W'){
        //         let endDayDiff = 2 - endDate.getDay();
        //         if(endDayDiff < 0){
        //             endDayDiff +=7;
        //         }
        //         endDate.setDate(endDate.getDate() + endDayDiff);
        //     }else if(level === 'M'){
        //         endDate.setMonth(startDate.getMonth() +1);
        //         let endDayDiff = 2 - endDate.getDay();
        //         if(endDayDiff < 0){
        //             endDayDiff +=7;
        //         }
        //         endDate.setDate(endDate.getDate() + endDayDiff);
        //         // while(endDate.getDay() != 2){
        //         //     endDate.setDate(endDate.getDate() +1);
        //         // }
        //     }else if(level === 'Q'){
        //         endDate.setMonth(startDate.getMonth() + 3);
        //         endDate.setDate(endDate.getDate() + endDayDiff);
        //         // while (endDate.getDay() !== 2) {
        //         //     endDate.setDate(endDate.getDate() + 1); 
        //         // }
        //     }
        //     return {startDate, endDate};
        // },