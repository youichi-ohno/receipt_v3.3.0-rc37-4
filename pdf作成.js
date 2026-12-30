function createFormattedPdf(ss100,sheet100,fileName) {
  let now=new Date();

  // const ss100 = SpreadsheetApp.getActiveSpreadsheet();
  // const sheet100 = ss100.getActiveSheet();
  let ssId = ss100.getId();
  const sheetId = sheet100.getSheetId();
  // let ssId =tempFile.getId();
  // const sheetId = ssId.getSheetId();
  
  // PDFの出力設定（必要に応じて変更）
  const exportOptions = {
    exportFormat: 'pdf',
    format: 'pdf',
    size: 'A4',           // 用紙サイズ (A4, A3, B4, B5, letterなど)
    portrait: 'true',     // 向き (true: 縦, false: 横)
    fitw: 'true',         // 幅を1ページに収める (true: 収める, false: 原寸大)
    sheetnames: 'false',  // シート名を表示するか
    printtitle: 'false',  // タイトルを表示するか
    pagenumbers: 'false', // ページ番号を表示するか
    gridlines: 'false',   // グリッド線（枠線）を表示するか
    fzr: 'false',         // 固定行を各ページに表示するか
    top_margin: '0.65',   // 上余白（インチ）
    bottom_margin: '0.25',// 下余白（インチ）
    left_margin: '0.25',  // 左余白（インチ）
    right_margin: '0.25', // 右余白（インチ）
    gid: sheetId,         // 対象シートのID
    scale: '4',
  };

  // パラメータをURL文字列に変換
  const urlParams = Object.keys(exportOptions)
    .map(key => `${key}=${exportOptions[key]}`)
    .join('&');

  let url=`https://docs.google.com/spreadsheets/d/${ssId}/export?${urlParams}`;

  // 認証トークンを付与してPDFデータを取得
  const options = {
    headers: {
      'Authorization': 'Bearer ' + ScriptApp.getOAuthToken()
    },
    muteHttpExceptions: true // エラー内容を詳細に確認するため
  };

  let maxRetries=5,sleep1=1500,sleep2=3000;
  for(let i=0;i<maxRetries;i++){
    try{
      Utilities.sleep(sleep1);

      const response = UrlFetchApp.fetch(url, options);

      // ステータスコードが200（成功）以外の場合はエラー内容をログに出力
      if (response.getResponseCode()=== 200) {
       
        return response.getBlob();
      }
      throw new Error(`HTTP Error: ${response.getResponseCode()}`)

    }catch(e){
      console.warn(`PDF取得失敗 (${i+1}回目): ${e.message}`);
      if(i===maxRetries-1){
        throw new Error(`PDF作成エラー: ${e.message}`);
      }
      const waitTime=sleep2*Math.pow(2,i);
      Utilities.sleep(waitTime);

    }
  }  

  const pdfBlob = response.getBlob().setName(fileName);
  return pdfBlob;
}
