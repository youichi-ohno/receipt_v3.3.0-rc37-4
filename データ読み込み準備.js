//**************************************** */
//各ステータスを読み込む
//**************************************** */

function readStatus(tempFile,sheet1,sprdstFileExsist){
  let ss200=SpreadsheetApp.getActiveSpreadsheet();
  let activeSheet;

  const sheetname="シート1";

  try{
    activeSheet=ss200.getSheetByName(sheetname);
    ss200.setActiveSheet(activeSheet);
  }catch(e){
    Logger.log("シートがありません2 :"+e.message);
  }
  activeSheet.getRange(1,3,2,12).merge().clearContent();
  let values=activeSheet.getRange('a1:a6').getValues();

  //値のチェック
  let check0=Object.prototype.toString.call(new Date(values[0]));
  let check1=Object.prototype.toString.call(new Date(values[1]));
  let check2=Number.isInteger(Number(values[2]));
  let check3=typeof Boolean(values[3]);
  let check4=typeof String(values[4]);
  let check5=typeof Boolean(values[5]);

  if(check0=="[object Date]"&&check1=="[object Date]"&&check2==true&&check3=="boolean"&&check4=="string"&&check5=="boolean"){
    if(values[0]!=""&&values[1]!=""&&values[3]!=""&&values[4]!=""&&values[5]!=""){
      if(values[4]=="057200前熊センター"||values[4]=="057201砂子センター"||values[4]=="057419長久手営業所"){
        let check11=islatterdaylater(check0,check1);
        if(Boolean(check11===false)){
          //処理本体に引き渡す
          return [ss200,values,tempFile,sheet1,sprdstFileExsist];
        }else{
          Logger.log("日付が逆転しています");  
        }        
      }else{
        Logger.log("値が異常です");   
      }
    }else{
      Logger.log("値が異常です");   
    }  
  }  
}