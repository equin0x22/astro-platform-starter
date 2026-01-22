#!/usr/bin/env node

import * as XLSX from 'xlsx';
import * as fs from 'fs';
import * as path from 'path';

interface CommandLineArgs {
  filePath: string;
  sheets?: string[];
}

function parseArguments(): CommandLineArgs {
  const args = process.argv.slice(2);

  if (args.length < 1) {
    console.error('Usage: ts-node excel-automation.ts <excel-file-path> [sheet1 sheet2 ...]');
    console.error('Example: ts-node excel-automation.ts data.xlsx Sheet1 Sheet2');
    process.exit(1);
  }

  const filePath = args[0];
  const sheets = args.slice(1);

  if (!fs.existsSync(filePath)) {
    console.error(`File not found: ${filePath}`);
    process.exit(1);
  }

  return {
    filePath,
    sheets: sheets.length > 0 ? sheets : undefined
  };
}

function isNumericValue(cell: any): boolean {
  // Check if cell is a number and not a formula
  return typeof cell.v === 'number' && !cell.f;
}

function processWorkbook(workbook: XLSX.WorkBook, targetSheets?: string[]): void {
  const sheetsToProcess = targetSheets || workbook.SheetNames;

  sheetsToProcess.forEach(sheetName => {
    const worksheet = workbook.Sheets[sheetName];

    if (!worksheet) {
      console.warn(`Sheet "${sheetName}" not found in workbook`);
      return;
    }

    console.log(`Processing sheet: ${sheetName}`);

    // Get the range of the worksheet
    const range = XLSX.utils.decode_range(worksheet['!ref'] || 'A1');

    // Iterate through rows
    for (let row = range.s.r; row <= range.e.r; row++) {
      // Column I is index 8 (0-based), Column G is index 6
      const colI = XLSX.utils.encode_cell({ r: row, c: 8 });
      const colG = XLSX.utils.encode_cell({ r: row, c: 6 });

      const cellI = worksheet[colI];

      // Check if cell I has a numeric value (not formula or text)
      if (cellI && isNumericValue(cellI)) {
        // Copy the value to column G
        worksheet[colG] = {
          v: cellI.v,
          t: 'n' // number type
        };
        console.log(`Copied value ${cellI.v} from ${colI} to ${colG}`);
      }
    }
  });
}

function main() {
  const args = parseArguments();

  try {
    // Read the Excel file
    const workbook = XLSX.readFile(args.filePath);
    console.log(`Loaded workbook: ${args.filePath}`);
    console.log(`Available sheets: ${workbook.SheetNames.join(', ')}`);

    // Process the workbook
    processWorkbook(workbook, args.sheets);

    // Write back to the file
    XLSX.writeFile(workbook, args.filePath);
    console.log(`Updated file saved: ${args.filePath}`);

  } catch (error) {
    console.error('Error processing Excel file:', error);
    process.exit(1);
  }
}

if (require.main === module) {
  main();
}