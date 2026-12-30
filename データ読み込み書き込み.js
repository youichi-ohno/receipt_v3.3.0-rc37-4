function readDataReceiptSheetMain(ss,argEnterValues,tempFile,sheet1,sprdstFileExsist) {
  let begindate,enddate,dateinvalid,print,center,orderinvalid,i=0;
  let enterValues=[];
  argEnterValues.map(function(e){
    [[begindate],[enddate],[print],[dateinvalid],[center],[orderinvalid]]=argEnterValues;

    if(enterValues[i]==""){
      Logger.log("値が異常です");
    }
    [begindate,enddate,print,dateinvalid,center,orderinvalid].flat(1);
  });

  //引数に従ってスプレッドシートから順次名前を読み込む
  let sheetname=center;

  let sheet;
  try{
    sheet=ss.getSheetByName(sheetname);
    ss.setActiveSheet(sheet);
  }catch(e){
    Logger.log("シートがありません3 :"+e.message);
  }

  //********************************* */
  //スプレッドシートから各値を取得
  //********************************* */
  let funcReturn=[];
  const firstRow = 3;
  const employeeRow = 1;
  const colLength = 5;  
  var rowLength;
  var employees;

  if(sheet!=null){
    rowLength = sheet.getLastRow() - (firstRow - 1);
  
    //キャッシュサービスを使う
    let cashe=makeCashe();
    //社員集合体
    //キャッシュの条件により処理を分ける
    if(cashe.get('employees')){
      employees=cashe.get('employees');
    }else if(!cashe.get('employees')){
      employees = sheet.getRange(firstRow, employeeRow, rowLength, colLength).getValues();
      cashe.put('employees',employees);
    }    

    funcReturn=eachValueProcess(begindate,enddate,print,dateinvalid,center,employees,tempFile,sheet1,sprdstFileExsist);
  }else{
    Logger.log("エラー");
  }

  

  function eachValueProcess(begindate,enddate,print,dateinvalid,center,employees2,tempFile,sheet1,sprdstFileExsist){
    //********************************** */
    //日付の設定
    //********************************** */
    let beginDate1=new Date(begindate);
    let endDate2=new Date(enddate);
    let showDate=Utilities.formatDate(endDate2,'JST','yyyy/M/d');
    let beginDate=Utilities.formatDate(beginDate1,'JST','yyyy年M月d日');
    let endDate=Utilities.formatDate(endDate2,'JST','yyyy年M月d日');
    let loopp=3;

    let statusvalues2=[beginDate,endDate,print,dateinvalid,center,loopp,showDate,beginDate1,endDate2];

    //***************************************************** */
    //印刷するスプレッドシートページ数を数える
    //***************************************************** */
    // let employeePage=valueAnalysis1(employees2);

    //************************************* */
    //印刷する日にちを数える
    //************************************* */
    let dateNumber=isdatediffdate(begindate,enddate);
    
    //************************** */
    //各関数の呼び出し
    //************************** */
    //*************************************** */
    //昇順にソート
    //*************************************** */
    let newWriteValues1=descOrder11(employees,orderinvalid);
    
    let newWriteValues2=groupChief1(newWriteValues1); 

    let writeValuesLength=Math.ceil(employees.length/9)*9;
    let negativeAmount=writeValuesLength-employees.length;

    let newWriteValues3=receiptSort1(newWriteValues2,negativeAmount);

    return writeBody(newWriteValues3,statusvalues2,tempFile,sheet1,sprdstFileExsist);
  }


  function writeBody(writeValues=[],printValues=[],tempFile,sheet1){
    let fileId;

    let now=new Date();
    let timeZone='Asia/Tokyo',strFileNaming;
    let pdfFileName,joinPdfFileName;
    //************************************* */
    //ミリ秒タイプの命名方法
    // let now=new Date();
    // // let msFileNaming=now.getTime();
    // let pdfFileName=now.getMilliseconds();
    //************************************* */
    
    writeValuesLength=writeValues.length;
    var page=Math.ceil(writeValuesLength/9);
    // var needValuesLength=page*9;
    let pdfBlobs2=[],pdfBlobs=[];    
    let i=0,j=0,k=0,val11,val2,val3,val4,val5,val6,writeText11=[],writeText12=[],writeText13=[],writeText111,writeText121,writeText131;

    if(printValues[2]==0){  //印刷枚数が0のとき（デフォルト）
      const date1=new Date(printValues[7]);
      const date2=new Date(printValues[8]);

      for(let date=date1;date<=date2;date.setDate(date.getDate()+1)){
        for(let val of writeValues){
          [employeeName,employeeNo,groupChief,receipt,order]=val;

          val2=val[0];
          val3=val[1];
          val4=val[2];
          val5=val[3];
          val6=val[4];

          if(i<3){    
            writeText11.push(val2,val3);
          }else if(i>=3&&i<6){
            writeText12.push(val2,val3);
          }else if(i>=6&&i<9){
            writeText13.push(val2,val3);
          }

          i++;

          if(i>8){
            i=0;
            k++;

            pdfFileName=Utilities.formatDate(now,Session.getScriptTimeZone(),'yyyyMMddHHmmss');
            joinPdfFileName=pdfFileName;
            pdfFileName=String(pdfFileName)+String(k);

            writeBody21(writeText11,writeText12,writeText13,printValues,tempFile,k,date,"",sheet1);

            //******************************************************* */
            //ここでpdf作成する
            //******************************************************* */
            
            pdfBlobs[j]=createFormattedPdf(tempFile,sheet1,pdfFileName);

            //******************************************************* */
            
            if(k>=page){
              k=0;
            }
            writeText11=[];
            writeText12=[];
            writeText13=[];
            j++;
          }
        }
      } 
    }   
    return[pdfBlobs,pdfFileName,joinPdfFileName];
  } 

  return [funcReturn[0],funcReturn[1],funcReturn[2]];
}

 

function writeBody21(writeText0=[],writeText1=[],writeText2=[],printValues=[],tempFile,print,date,filesId,sheet){
  let ss1,ss2;
  ss1=SpreadsheetApp.openById(tempFile.getId());
  ss2=ss1.getActiveSheet();
  sheetId=ss2.getSheetId();
  //************************************* */
  //一括で書き込み
  //************************************* */
  const personalNo="個人No.";
  const personalName="氏名";
  const holidaydeposit="公休・誤入金";
  const attention="↑レシートのない理由に○をする";

  const str1=[personalNo,personalName,personalNo,personalName,personalNo,personalName];
  const str2=[holidaydeposit,,holidaydeposit,,holidaydeposit,,];
  const str3=[attention,,attention,,attention,,];

  write();

  function write(){
    let date11,date12;
    if(printValues[3]===Boolean(true)){
      date11="年      月      日";
    }else{
      //文字列型変換ここポイント！！
      date11=String(Utilities.formatDate(new Date(date),'JST','yyyy年M月d日'));
      date12=String(Utilities.formatDate(new Date(date),'JST','yyyy/M/d'));
    }

    try{
      ss2.getRange(1,1,39,6).setValues([["","","釣銭準備金持ち出し簿","","",date11,],["","","","","","No."+print,],["","","","",printValues[4],""],
        str1,
        writeText0,
        ["","","","","",""],
        [date12,"",date12,"",date12,""],
        ["","","","","",""],
        ["","","","","",""],
        ["","","","","",""],
        str2,
        ["","","","","",""],
        str3,
        ["","","","","",""],
        ["","","","","",""],
        str1,
        writeText1,
        ["","","","","",""],
        [date12,"",date12,"",date12,""],
        ["","","","","",""],
        ["","","","","",""],
        ["","","","","",""],
        str2,
        ["","","","","",""],
        str3,
        ["","","","","",""],
        ["","","","","",""],
        str1,
        writeText2,
        ["","","","","",""],
        [date12,"",date12,"",date12,""],
        ["","","","","",""],
        ["","","","","",""],
        ["","","","","",""],
        str2,
        ["","","","","",""],
        str3,
        ["","","","","",""],
        ["","","","","",""],
        ],
        );

      SpreadsheetApp.flush();
      
    }catch(e){
      e.message;
    }
    return;  
  }
  return;
} 