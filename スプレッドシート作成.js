function makeSpreadSheet() {
  let rootFolder=DriveApp.getRootFolder();
  let files=rootFolder.searchFiles(
    'mimeType="application/vnd.google-apps.spreadsheet" and title="temp" and trashed=false' 
  );
  let tempFile,i=0;

  while(files.hasNext()){    
    tempFile=files.next();

    if(tempFile.getName()=="temp"){
      i++;
    }
  }  

  if(i>1){
    // Browser.msgBox("tempファイルが多すぎます");
  }else if(i<=1){
    if(i==0){
      tempFile=SpreadsheetApp.create("temp");
    }else if(i==1){
      tempFile=SpreadsheetApp.openById(tempFile.getId());
    }

    //スプレッドシートの存在を確認したら、開いて罫線引き省略後データ書き込み

    return [tempFile,i];
    
  }
}