const fs=require('fs');const pdfjsLib=require('pdfjs-dist/legacy/build/pdf.js');const ExcelJS=require('exceljs');const RK=require('../src/core.js');
(async()=>{const pages=await RK.extractPages(pdfjsLib,new Uint8Array(fs.readFileSync(process.argv[2])));const res=RK.parseBNI(pages);
for(const rt of ['ALL','SME','BB','CONVERT']){const wb=RK.buildWorkbook(ExcelJS,res,{resultType:rt});await wb.xlsx.writeFile('test/out_'+rt+'.xlsx');console.log(rt,wb.worksheets.map(w=>w.name).join(','));}})();
