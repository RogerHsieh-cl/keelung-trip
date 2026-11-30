/**
 * 松山教會 基隆一日遊 12/25 — 報名表單產生器
 * 用法：打開 https://script.google.com → 新增專案 → 貼上本檔 → 執行 createForm()
 * 會把題目寫進你已建立的表單（FORM_ID）。請只執行一次，重複執行會重複加題目。
 * 第一次執行要授權（Forms、Sheets）。執行完到「執行記錄」複製填表網址與回覆試算表網址。
 * 費用與補助尚未決定，表單先不放金額，確定後再加一段說明。
 */
var FORM_ID = '1karm6mU5yg1OzhwKRkgGB6xl1ld5HUCV6IjRHz3I_Ko'; // 你已建立的空白表單

function createForm() {
  var form = FormApp.openById(FORM_ID);
  form.setTitle('松山教會 基隆一日遊報名（12/25 五）');
  form.setDescription(
    '行程：9:00 松山車站集合 → 9:12 火車 → 10:10 陽明海洋文化藝術館 → 12:00 午餐（湖南小館，合菜）' +
    ' → 13:30 信二防空洞 → 14:15 麗都蝶客花園 → 15:26 火車回松山（約 16:01 到）。\n' +
    '下雨改雨天版，前一天晚上在 LINE 群組公告。車票自付（單程約 $48），門票自付。\n' +
    '報名截止：【未定】。有問題請在 LINE 群組詢問。');
  form.setConfirmationMessage('已收到報名，謝謝！之後的通知會在 LINE 群組公告。');
  form.setAllowResponseEdits(true);       // 填表人可修改自己的回覆
  form.setLimitOneResponsePerUser(false); // 一戶一份，不限登入

  form.addTextItem().setTitle('代表人姓名').setRequired(true);
  form.addTextItem().setTitle('聯絡電話或 LINE 名稱').setRequired(true);

  form.addMultipleChoiceItem().setTitle('身分')
    .setChoiceValues(['教會成員', '非成員（邀請的朋友）']).setRequired(true);
  form.addTextItem().setTitle('邀請人（非成員請填）').setHelpText('是誰邀請你來的？');

  form.addTextItem().setTitle('大人人數（12 歲以上）').setRequired(true)
    .setValidation(FormApp.createTextValidation().requireNumberBetween(0, 30).build());
  form.addTextItem().setTitle('小孩人數（12 歲以下）').setRequired(true)
    .setValidation(FormApp.createTextValidation().requireNumberBetween(0, 30).build());
  form.addTextItem().setTitle('其中長輩（65 歲以上）人數').setRequired(true)
    .setValidation(FormApp.createTextValidation().requireNumberBetween(0, 30).build());
  form.addParagraphTextItem().setTitle('同行者姓名（每人一行，小孩請寫年齡）').setRequired(true);

  form.addMultipleChoiceItem().setTitle('怎麼去基隆')
    .setChoiceValues(['搭火車，9:12 從松山出發（團體）', '開車', '自行前往（午餐會合）']).setRequired(true);
  form.addMultipleChoiceItem().setTitle('怎麼回家')
    .setChoiceValues(['15:26 火車，團體一起回', '午餐後或下午自由行，自行回家']).setRequired(true);

  form.addCheckboxItem().setTitle('飲食需求（合菜會先請餐廳準備）')
    .setChoiceValues(['不吃辣', '素食', '不吃牛', '不吃豬', '有食物過敏（請在備註寫明）'])
    .showOtherOption(true);
  form.addCheckboxItem().setTitle('行動需求（我們會把路線與集合點安排得更好走）')
    .setChoiceValues(['需要輪椅或助行器', '有嬰兒車', '不方便走階梯與坡道', '走較遠的路需要多休息'])
    .showOtherOption(true);

  form.addParagraphTextItem().setTitle('備註');

  form.addCheckboxItem().setTitle('確認事項').setRequired(true)
    .setChoiceValues([
      '我了解車票、門票自付，午餐費用與補助以 LINE 群組公告為準',
      '我了解下雨會改雨天版，並會看 LINE 群組公告'
    ]);

  var ss = SpreadsheetApp.create('基隆一日遊報名回覆');
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());

  Logger.log('填表網址：' + form.getPublishedUrl());
  Logger.log('編輯網址：' + form.getEditUrl());
  Logger.log('回覆試算表：' + ss.getUrl());
}
