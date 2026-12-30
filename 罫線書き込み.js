function drawRuledLine(tempFile,sprdstFileExsist){

  let ss1byid,sheet1;
  ss1byid=SpreadsheetApp.openById(tempFile.getId());
  sheet1=ss1byid.getActiveSheet();

  //一括で書き込み
  try{
    sheet1.getRange("a1:f39").setFontFamily("メイリオ");
    sheet1.getRange("c1:d3").merge().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("20");
    sheet1.getRange("e3:f3").mergeAcross().setHorizontalAlignment("right").setVerticalAlignment("middle");
    sheet1.getRange("f1:f2").setHorizontalAlignment("right").setVerticalAlignment("middle");

    sheet1.getRange("a4:f4").setHorizontalAlignments([["left","center","left","center","left","center"]]).setVerticalAlignment("middle");
    sheet1.getRange("a5:f5").setHorizontalAlignments([["right","center","right","center","right","center"]]).setVerticalAlignment("middle").setFontSize("14");
    sheet1.getRange("a7:b9").merge().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("36").setFontColor('magenta');
    sheet1.getRange("c7:d9").merge().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("36").setFontColor('magenta');
    sheet1.getRange("e7:f9").merge().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("36").setFontColor('magenta');
    sheet1.getRange("a11:b11").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("16");
    sheet1.getRange("c11:d11").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("16");
    sheet1.getRange("e11:f11").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("16");
    sheet1.getRange("a13:b13").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle");
    sheet1.getRange("c13:d13").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle");
    sheet1.getRange("e13:f13").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle");

    sheet1.getRange("a16:f16").setHorizontalAlignments([["left","center","left","center","left","center"]]).setVerticalAlignment("middle");
    sheet1.getRange("a17:f17").setHorizontalAlignments([["right","center","right","center","right","center"]]).setVerticalAlignment("middle").setFontSize("14");
    sheet1.getRange("a19:b21").merge().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("36").setFontColor('magenta');
    sheet1.getRange("c19:d21").merge().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("36").setFontColor('magenta');
    sheet1.getRange("e19:f21").merge().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("36").setFontColor('magenta');
    sheet1.getRange("a23:b23").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("16");
    sheet1.getRange("c23:d23").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("16");
    sheet1.getRange("e23:f23").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("16");
    sheet1.getRange("a25:b25").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle");
    sheet1.getRange("c25:d25").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle");
    sheet1.getRange("e25:f25").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle");

    sheet1.getRange("a28:f28").setHorizontalAlignments([["left","center","left","center","left","center"]]).setVerticalAlignment("middle");
    sheet1.getRange("a29:f29").setHorizontalAlignments([["right","center","right","center","right","center"]]).setVerticalAlignment("middle").setFontSize("14");
    sheet1.getRange("a31:b33").merge().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("36").setFontColor('magenta');
    sheet1.getRange("c31:d33").merge().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("36").setFontColor('magenta');
    sheet1.getRange("e31:f33").merge().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("36").setFontColor('magenta');
    sheet1.getRange("a35:b35").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("16");
    sheet1.getRange("c35:d35").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("16");
    sheet1.getRange("e35:f35").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle").setFontSize("16");
    sheet1.getRange("a37:b37").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle");
    sheet1.getRange("c37:d37").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle");
    sheet1.getRange("e37:f37").mergeAcross().setHorizontalAlignment("center").setVerticalAlignment("middle");


    sheet1.getRangeList(["a5:f5"]).setBorder(true,false,true,false,null,null);
    sheet1.getRangeList([["a4:a5"]]).setBorder(true,true,true,true,null,null);
    sheet1.getRangeList([["c4:c5"]]).setBorder(true,true,true,true,null,null);
    sheet1.getRangeList([["e4:e5"]]).setBorder(true,true,true,true,null,null);
    
    sheet1.getRangeList(["a16:f16"]).setBorder(true,false,true,false,null,null);
    sheet1.getRangeList(["a17:f17"]).setBorder(true,false,true,false,null,null);
    sheet1.getRangeList([["a16:a17"]]).setBorder(true,true,true,true,null,null);
    sheet1.getRangeList([["c16:c17"]]).setBorder(true,true,true,true,null,null);
    sheet1.getRangeList([["e16:e17"]]).setBorder(true,true,true,true,null,null);

    sheet1.getRangeList(["a28:f28"]).setBorder(true,false,true,false,null,null);
    sheet1.getRangeList(["a29:f29"]).setBorder(true,false,true,false,null,null);
    sheet1.getRangeList([["a28:a29"]]).setBorder(true,true,true,true,null,null);
    sheet1.getRangeList([["c28:c29"]]).setBorder(true,true,true,true,null,null);
    sheet1.getRangeList([["e28:e29"]]).setBorder(true,true,true,true,null,null);

    sheet1.getRangeList(["c4:d39"]).setBorder(true,true,true,true,null,null);

    sheet1.getRangeList(["a4:f39"]).setBorder(true,true,true,true,null,null,"",SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

    sheet1.setColumnWidths(1,6,130);
    sheet1.setRowHeights(1,39,28);

    SpreadsheetApp.flush();

    //***************************************************** */
    //ここから
    //***************************************************** */
    return [tempFile,sheet1,sprdstFileExsist];
    
  }catch(e){
    e.message;
  }
 
}