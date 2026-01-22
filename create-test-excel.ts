#!/usr/bin/env node

import * as XLSX from 'xlsx';

function createTestWorkbook() {
  const workbook = XLSX.utils.book_new();

  // Create test data
  const data = [
    ['Column A', 'Column B', 'Column C', 'Column D', 'Column E', 'Column F', 'Column G', 'Column H', 'Column I'],
    ['Row 1', '', '', '', '', '', '', '', 0.15], // 15% as number
    ['Row 2', '', '', '', '', '', '', '', '=A2*0.2'], // formula
    ['Row 3', '', '', '', '', '', '', '', 'text'], // text
    ['Row 4', '', '', '', '', '', '', '', 0.25], // 25% as number
    ['Row 5', '', '', '', '', '', '', '', '=B5*0.3'], // formula
    ['Row 6', '', '', '', '', '', '', '', 0.10], // 10% as number
    ['Row 7', '', '', '', '', '', '', '', 'another text'], // text
  ];

  const worksheet = XLSX.utils.aoa_to_sheet(data);
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Sheet1');

  // Add another sheet with different data
  const data2 = [
    ['Column A', 'Column B', 'Column C', 'Column D', 'Column E', 'Column F', 'Column G', 'Column H', 'Column I'],
    ['Row 1', '', '', '', '', '', '', '', 0.05], // 5% as number
    ['Row 2', '', '', '', '', '', '', '', '=A2*0.1'], // formula
    ['Row 3', '', '', '', '', '', '', '', 0.30], // 30% as number
  ];

  const worksheet2 = XLSX.utils.aoa_to_sheet(data2);
  XLSX.utils.book_append_sheet(workbook, worksheet2, 'Sheet2');

  XLSX.writeFile(workbook, 'test-data.xlsx');
  console.log('Created test-data.xlsx with sample data');
}

createTestWorkbook();