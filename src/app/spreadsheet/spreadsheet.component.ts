import { Component, AfterViewInit } from '@angular/core';
import * as GC from '@mescius/spread-sheets';
import { SpreadSheetsModule } from '@mescius/spread-sheets-angular';
import * as ExcelIO from '@mescius/spread-excelio';
import '@mescius/spread-sheets-charts';

@Component({
  selector: 'app-spreadsheet',
  standalone: true,
  imports: [SpreadSheetsModule],
  templateUrl: './spreadsheet.component.html',
  styleUrls: ['./spreadsheet.component.scss'],
})
export class SpreadsheetComponent implements AfterViewInit {
  hostStyle = {
    width: '100%',
    height: '95vh',
  };

  spread!: GC.Spread.Sheets.Workbook;

  ngAfterViewInit(): void {
    this.fileimportexport();
  }

  workbookInit(event: any): void {
    this.spread = event.spread;
    this.createColumnsAndData();
  }

  // ------------------------
  // Create Columns + Dummy Data
  // ------------------------
  createColumnsAndData() {
    const sheet = this.spread.getActiveSheet();
    sheet.name('Employee Salary Sheet');
    sheet.setColumnCount(20);
    sheet.setRowCount(30);

    

    const headers = [
      'ID',
      'Name',
      'Department',
      'Basic',
      'Deductions',
      'Bonus',
      'Net Salary',
    ];

    // Header styling
    for (let i = 0; i < headers.length; i++) {
      sheet.setValue(0, i, headers[i]);
      
    } 

    // Dummy Data
    const data = [
      [1, 'Alice', 'HR', 40000, 2000, 3000],
      [2, 'Bob', 'IT', 55000, 5000, 7000],
      [3, 'Charlie', 'Finance', 48000, 2500, 4000],
      [4, 'David', 'Operations', 38000, 1500, 2500],
      [5, 'Eva', 'Marketing', 42000, 2200, 2800],
    ];

    // Fill dummy data (excluding Net Salary)
    for (let r = 0; r < data.length; r++) {
      for (let c = 0; c < data[r].length; c++) {
        sheet.setValue(r + 1, c, data[r][c]);
      }
    }

    //  Create table (with automatic formula for Net Salary)
    const table = sheet.tables.add(
      'EmployeeTable',
      0,
      0,
      data.length + 1,
      headers.length
    );
    table.filterButtonVisible(true);

    //   Formula for Net Salary column (auto applies to new rows)
    table.setColumnDataFormula(6, '=[@Basic]-[@Deductions]+[@Bonus]');

    //   Optional style for Net Salary column
    const netStyle = new GC.Spread.Sheets.Style();
    netStyle.backColor = '#d0eaff';
    netStyle.foreColor = 'blue';
    sheet.setStyle(0, 6, netStyle);

    // Auto fit columns
    for (let i = 0; i < headers.length; i++) {
      sheet.autoFitColumn(i);
    }

    //   Protect only the Net Salary column
    sheet.getRange(-1, -1, -1, -1).locked(false); // unlock all first
    sheet.getRange(1, 6, data.length + 10, 1).locked(true); // lock Net Salary column

    sheet.options.protectionOptions = {
      allowEditObjects: false,
      allowResizeRows: true,
      allowResizeColumns: true,
      allowFilter: true,
      allowInsertColumns: true,
      allowInsertRows: true,
      allowSort: true,
  
    };
    sheet.options.isProtected = true;

    //   Add chart
    this.addchart(sheet);
  }

  // ------------------------
  // Import / Export Functions
  // ------------------------
  fileimportexport() {
    const fileInput = document.getElementById(
      'selectedFile'
    ) as HTMLInputElement;
    const fileType = document.getElementById(
      'exportFileType'
    ) as HTMLSelectElement;
    const exportBtn = document.getElementById('exportBtn') as HTMLButtonElement;

    // Import
    fileInput.addEventListener('change', (e: any) => {
      const file = e.target.files[0];
      if (!file || !this.spread) return;

      const fileName = file.name.toLowerCase();
      const excelIO = new ExcelIO.IO();
      const reader = new FileReader();

      if (fileName.endsWith('.xlsx')) {
        reader.onload = (e: any) => {
          excelIO.open(
            e.target.result,
            (json: any) => this.spread.fromJSON(json),
            (error: any) => alert('Import error: ' + error)
          );
        };
        reader.readAsArrayBuffer(file);
      } else if (fileName.endsWith('.ssjson')) {
        reader.onload = (e: any) => {
          const json = JSON.parse(e.target.result);
          this.spread.fromJSON(json);
        };
        reader.readAsText(file);
      } else {
        alert('Unsupported file type. Please select .xlsx or .ssjson.');
      }
    });

    // Export
    exportBtn.addEventListener('click', () => {
      if (!this.spread) return;
      const type = fileType.value;
      const excelIO = new ExcelIO.IO();

      if (type === 'xlsx') {
        excelIO.save(
          this.spread.toJSON(),
          (blob: Blob) => this.triggerDownload('export.xlsx', blob),
          (error: any) => alert('Export error: ' + error)
        );
      } else if (type === 'ssjson') {
        const json = JSON.stringify(this.spread.toJSON());
        const blob = new Blob([json], { type: 'application/json' });
        this.triggerDownload('export.ssjson', blob);
      }
    });
  }

  // ------------------------
  // Helper for File Download
  // ------------------------
  triggerDownload(fileName: string, blob: Blob) {
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = fileName;
    link.click();
  }

  // ------------------------
  // Add Chart
  // ------------------------
  addchart(sheet: GC.Spread.Sheets.Worksheet) {
    const dataRange = 'B1:B6,G1:G6'; // Name & Net Salary
    const chart = sheet.charts.add(
      'NetSalaryChart',
      GC.Spread.Sheets.Charts.ChartType.columnClustered,
      200,
      200,
      600,
      400,
      dataRange,
      GC.Spread.Sheets.Charts.RowCol.columns
    );

    chart.title({ text: 'Employee Net Salary Chart' });
    chart.legend({ visible: true });
  }
}
