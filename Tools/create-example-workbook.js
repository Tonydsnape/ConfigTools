'use strict';

const path = require('node:path');
const ExcelJS = require('exceljs');

const maxInt64 = '9223372036854775807';

async function main() {
  const workbook = new ExcelJS.Workbook();
  const base = workbook.addWorksheet('Base');
  base.addRows([
    ['Name', 'ExampleBase', 'Type', 'base'],
    ['Key', 1],
    ['KeyName', 'Target', 'ValueType', 'Value'],
    ['Count', 'sc', 'int', 42],
    ['MaxId', 'sc', 'long', maxInt64],
    ['Scale', 'c', 'float', 1.25],
    ['Ratio', 's', 'double', 0.123456789012345],
    ['Label', 'c', 'string', 'Demo'],
    ['Note', 'sc', 'string?', null],
    ['Enabled', 'sc', 'bool', true],
    ['Options', 's', 'json', '{ mode: "auto", limits: [1, 2], }']
  ]);
  base.columns = [16, 18, 14, 38].map((width) => ({ width }));

  const normal = workbook.addWorksheet('Normal');
  normal.addRows([
    ['Name', 'ExampleNormal', 'Type', 'normal'],
    ['Key', 3, 'Required', false],
    [],
    ['sc', 'sc', 'sc', 'c', 's', 'c', 'sc', 'sc', 'sc'],
    ['Group', 'Id', 'Version', 'Scale', 'Ratio', 'Note', 'Label', 'Enabled', 'Values'],
    ['string', 'int', 'long', 'float', 'double', 'string?', 'string', 'bool', 'json'],
    ['alpha', 101, maxInt64, 1.25, 0.123456789012345, null, 'Demo', true, '[1, 2,]'],
    ['alpha', 101, '2', 0.5, 0.75, 'Optional text', 'Second', false, '[]']
  ]);
  normal.columns = [15, 20, 24, 16, 24, 18, 14, 14, 16].map((width) => ({ width }));

  const output = path.resolve(__dirname, '..', 'ConfigExamples.xlsx');
  await workbook.xlsx.writeFile(output);
  console.log(`Created ${output}`);
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
