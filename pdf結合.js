async function mergePdfBlobs(pdfBlobs, outName) {
  //eval関数で外部JSを取得させると導入できる
  eval(UrlFetchApp.fetch("https://unpkg.com/pdf-lib/dist/pdf-lib.js").getContentText());

  //setTimeoutをUtilities.sleepに置き換えてしまう
  setTimeout = (func, sleep) => (Utilities.sleep(sleep),func())

  const merged = await PDFLib.PDFDocument.create();
  for (const blob of pdfBlobs) {
    const src = await PDFLib.PDFDocument.load(new Uint8Array(blob.getBytes()));
    const pages = await merged.copyPages(src, src.getPageIndices());
    pages.forEach(p => merged.addPage(p));
  }

  return Utilities.newBlob(await merged.save(), 'application/pdf', outName);
}

async function savePdf(pdfBlobs,fileNaming,joinPdfFileName){
  const sheetname="シート1";
  let ss200=SpreadsheetApp.getActiveSpreadsheet();        
  let activeSheet=ss200.getSheetByName(sheetname);

  let joinPdfBlob=await mergePdfBlobs(pdfBlobs,joinPdfFileName);

  return joinPdfBlob;
}  