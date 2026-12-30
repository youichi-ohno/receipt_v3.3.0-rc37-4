//****************************** */
//開いたとき・値を変えたとき
//****************************** */
function onOpen(){
  const sheetname='シート1';

  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const sheet=ss.getSheetByName(sheetname);
  ss.setActiveSheet(sheet);
  
  let nowdate=new Date();
  let nowdate2=new Date(nowdate);
  let formatteddate=Utilities.formatDate(nowdate2,'JST','yyyy/MM/dd');

  sheet.getRange('a1:a6').setValues([[formatteddate],[formatteddate],[""],[false],,[true]]);
  sheet.getRange('a1:a2')
    .setFontFamily('Google Sans Mono')
    .setFontSize(11);
  const activeSheet=ss.getName();
  if(activeSheet!=sheetname){
    sheet.activate();
  }
  sheetCheck();
}

function onEdit(e){
  const sheetname='シート1';

  const ss=SpreadsheetApp.getActiveSpreadsheet();

  const sheet=ss.getSheetByName(sheetname);
  
  if(e.range.getRow()==1&&e.range.getColumn()==1){
    if(sheet.getRange("a1").getValue()>sheet.getRange("a2").getValue()){
      sheet.getRange("a2").setValue(sheet.getRange("a1").getValue());
    }    
  }
  if(e.range.getRow()==2&&e.range.getColumn()==1){
    if(sheet.getRange("a1").getValue()>sheet.getRange("a2").getValue()){
      sheet.getRange("a1").setValue(sheet.getRange("a2").getValue());
    }    
  }

}

//キャッシュサービスを使う
function makeCashe() {
  let cashe=CacheService.getDocumentCache();
  return{
    get:function(key){
      return JSON.parse(cashe.get(key));
    },
    put:function(key,value,sec){
      cashe.put(key,JSON.stringify(value),(sec===undefined)?120:sec);
      return value;
    }
  };
}

function isdatediffdate(formerday,latterday){
  formerday=new Date(formerday);
  latterday=new Date(latterday);
  let timestamp1=Math.floor(formerday.getTime()/1000);
  let timestamp2=Math.floor(latterday.getTime()/1000);
  const margin=10*1000;

  let datediff=Math.abs((timestamp2-timestamp1)/(60*60*24));

  return datediff;
}

function isdatediff(formerday,latterday,targetdiff){
  formerday=new Date(formerday);
  latterday=new Date(latterday);
  let timestamp1=Math.floor(formerday.getTime()/1000);
  let timestamp2=Math.floor(latterday.getTime()/1000);
  const margin=10*1000;

  if(Math.abs(timestamp2-timestamp1>=60*60*24*targetdiff-margin)){
    return true;
  }
  return false;
}

function islatterdaylater(formerday,latterday){
  formerday=new Date(formerday);
  latterday=new Date(latterday);
  let timestamp1=Math.floor(formerday.getTime()/1000);
  let timestamp2=Math.floor(latterday.getTime()/1000);

  if(timestamp2-timestamp1<0){
    return true;
  }
  return false;
}


//昇順に並び替え選択
function descOrder11(val1=[],orderSelect){
  let result;
  if(Boolean(orderSelect)){
    result=val1.sort(function(a,b){
      return a[4]-b[4];
    });
    return result;
  }else{
    result=val1.sort(function(a,b){
      return a[0]-b[0];
    });
    return result;
  }
}

//グループ長並び替え
function groupChief1(val1=[]){
  let temp=[],newWriteValues=[];

  val1.filter(function(val2){
    if(val2[2]!==""){
      temp.push(val2);      
    }
  });

  val1.filter(function(val2){
    if(val2[2]===""){
      newWriteValues.push(val2);
    }
  });

  return [...temp,...newWriteValues];    

}

//受付並び替え（受付最終要素）
function receiptSort1(val1,repeatNumber){
  let newwritevalues0=[],temp=[],blank=[];

  val1.filter(function(val2){
    if(val2.includes("受付")){
      temp.push(val2);      
    }
  });

  val1.filter(function(val2){
    if(!val2.includes("受付")){
      newwritevalues0.push(val2);
    }
  });

  while(repeatNumber>0){
    blank.push([" "," "," "," "," "]);
    repeatNumber--;
  }

  return [...newwritevalues0,...blank,...temp];
}


//*************************************** */
//印刷するページ数を分析
//*************************************** */
function valueAnalysis1(writeValues=[]){
  let employeesCount=writeValues.length;
  let employeesCount1=employeesCount/9;
  let employeesCountstrArray=[],num;
  employeesCountstrArray=String(employeesCount).split('');
  let employeesCountTotal=employeesCountstrArray.map(function(e){
    num=Number(e);
    num++;
    return num;
  });  

  let page1;

  if(employeesCount1<=1){
    page1=1;
  }else if(employeesCount1>1&&employeesCountTotal!=""){
    page1=Math.ceil(employeesCount1);
  }

  return page1;
}

//強制終了
function exit_sub(){
  return false;
}