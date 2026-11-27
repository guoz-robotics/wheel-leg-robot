import fs from 'node:fs/promises';
import {FileBlob, SpreadsheetFile} from '@oai/artifact-tool';
const target = 'C:/Users/张果/Desktop/轮腿机器人/outputs/selection/选型.xlsx';
const dir = 'C:/Users/张果/Desktop/轮腿机器人/outputs/selection/mcu_update';
await fs.mkdir(dir, {recursive:true});
const mode = process.argv[2] ?? 'inspect';
const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(target));
const sheet = workbook.worksheets.getItem('器件选型');
const values = sheet.getRange('A6:J80').values;
const index = values.findIndex(row => row[2] === '驱动MCU');
if (index < 0) throw new Error('Cannot find driver MCU row');
const row = index + 6;
console.log(JSON.stringify({row, cells:sheet.getRange(`A${row}:J${row}`).values, summaries:sheet.getRange('A3:F3').values, formulas:sheet.getRange('A3:F3').formulas}));
if(mode === 'edit') {
  await fs.copyFile(target, `${dir}/original.bin`);
  sheet.getRange(`F${row}:H${row}`).values = [['STM32G431C8T6','已确定','170 MHz；64 KB Flash；32 KB RAM；LQFP48；每板控制1台电机']];
  sheet.getRange(`J${row}`).values = [['用户确定；ST手册']];
  workbook.recalculate();
  console.log((await workbook.inspect({kind:'table',range:`器件选型!F${row}:J${row}`,include:'values,formulas',tableMaxRows:1,tableMaxCols:5,maxChars:1600})).ndjson);
  console.log((await workbook.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#NUM!',options:{useRegex:true,maxResults:10},maxChars:1200})).ndjson);
}
const preview=await workbook.render({sheetName:'器件选型',range:`C${row-1}:J${row+1}`,scale:1.5,format:'png'});
await fs.writeFile(`${dir}/${mode}.png`,new Uint8Array(await preview.arrayBuffer()));
if(mode==='edit') {
  const output=await SpreadsheetFile.exportXlsx(workbook);
  await output.save(`${dir}/candidate.xlsx`);
}
