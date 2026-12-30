function doGet() {
  return HtmlService.createHtmlOutputFromFile("index");
  
}

function mainFunction([[begindate],[enddate],[print],[dateinvalid],[center],[orderinvalid]]) {
  let sheetCheckResult=sheetCheck(),tempFile,i,funcReturn=[],sprdstFileExsist,ss,values=[],sheet1,ss1byid,pdfBlobs,fileNaming,joinPdfFileName;
  let pdfDownloadUrl;
  let pdfDownloadBlobData=[];
  if(sheetCheckResult==0){
    funcReturn=makeSpreadSheet();
    tempFile=funcReturn[0],sprdstFileExsist=funcReturn[1];

    if(sprdstFileExsist==0){
      funcReturn=drawRuledLine(tempFile,i);
      tempFile=funcReturn[0],sheet1=funcReturn[1],sprdstFileExsist=funcReturn[2];
    }else if(sprdstFileExsist==1){
      ss1byid=SpreadsheetApp.openById(tempFile.getId());

      sheet1=ss1byid.getActiveSheet();
    }

    funcReturn=readStatus(tempFile,sheet1,sprdstFileExsist);
    ss=funcReturn[0],/*values=funcReturn[1],*/tempFile=funcReturn[2],sheet1=funcReturn[3],sprdstFileExsist=funcReturn[4];
    values=[[begindate],[enddate],[print],[dateinvalid],[center],[orderinvalid]];
    funcReturn=readDataReceiptSheetMain(ss,values,tempFile,sheet1,sprdstFileExsist);
    pdfBlobs=funcReturn[0],fileNaming=funcReturn[1],joinPdfFileName=funcReturn[2];    
    
    let joinPdfBlob;
    let pdf=async function(){
      
      try{
        let blob=await savePdf(pdfBlobs,fileNaming,joinPdfFileName);

        // const sheetname="シート1";
        // let ss200=SpreadsheetApp.getActiveSpreadsheet();        
        // let activeSheet=ss200.getSheetByName(sheetname);

        // const folder = DriveApp.getRootFolder(); // 保存先フォルダ（ルート）      
        // const file = folder.createFile(blob);
        // let pdfDownloadUrl=file.getDownloadUrl();

        // Logger.log('保存完了: ' + pdfDownloadUrl);

        // activeSheet.getRange(1,3,2,12).merge().setFontColor("blue").setFontSize(18).setValue(pdfDownloadUrl);
        // let sheet=ss.getSheetByName("シート1");
        // sheet.activate();

        
        // Logger.log(pdfDownloadUrl);
        // return pdfDownloadUrl;

        let base64Data=Utilities.base64Encode(blob.getBytes());
        let contentType=blob.getContentType();
        let fileName=blob.getName();

        return {
          base64:base64Data,
          mimeType:contentType,
          fileName:fileName,
          joinFileName:joinPdfFileName,
          status:'ok',
        };

      }catch(e){
        console.log(e);
      }          
      
    };
    pdfDownloadBlobData=pdf();
    return pdfDownloadBlobData;       
  } 
  
}

//チェック部
function sheetCheck(){
  let ss200=SpreadsheetApp.getActiveSpreadsheet();

  //初めにシートの存在チェック
  try{
    const sheetname1="シート1";
    const sheetname2="057200前熊センター";
    const sheetname3="057201砂子センター";
    const sheetname4="057419長久手営業所";

    let sheet=[];
    sheet[0]=ss200.getSheetByName(sheetname1);
    sheet[1]=ss200.getSheetByName(sheetname2);
    sheet[2]=ss200.getSheetByName(sheetname3);
    ss200.setActiveSheet(sheet[0]);
    ss200.setActiveSheet(sheet[1]);
    ss200.setActiveSheet(sheet[2]);

    return 0;
  }catch(e){
    Logger.log("シートがありません1 :"+e.message);
    return 1;
  }
}