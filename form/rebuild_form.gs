/**
 * 基隆一日遊報名表單：重建版（排版更好讀）
 * 用法：在表單的「指令碼編輯器」貼上，執行 rebuildForm()。
 * 會先清空表單上的所有題目再重建，所以可以重複執行，不會重複加題目。
 * 回覆（已填的資料）不會被刪，但已填過的欄位如果被刪除，舊回覆會顯示在「已刪除的題目」。
 * 第一次執行會多一個授權：連到外部網址（抓海報圖片）。
 */
var FORM_ID = '1karm6mU5yg1OzhwKRkgGB6xl1ld5HUCV6IjRHz3I_Ko';
var POSTER_URL = 'https://rogerhsieh-cl.github.io/keelung-trip/assets/poster.jpg';

function rebuildForm() {
  var form;
  try { form = FormApp.getActiveForm(); } catch (e) {}
  if (!form) form = FormApp.openById(FORM_ID);

  // 1. 清空
  form.getItems().forEach(function (it) { form.deleteItem(it); });

  form.setTitle('松山教會 基隆一日遊報名');
  form.setDescription('⏰ 報名截止：12/20（日）15:00\n12/25（五）｜大人、小孩、長輩都適合｜不趕、不累、廁所跟吃的都近');
  form.setConfirmationMessage('已收到報名，謝謝！後續通知會在 LINE 群組公告。');
  form.setAllowResponseEdits(true);
  form.setProgressBar(true);

  // 2. 第 1 頁：海報 + 行程 + 提醒
  try {
    var img = UrlFetchApp.fetch(POSTER_URL).getBlob();
    form.addImageItem().setTitle('').setImage(img).setAlignment(FormApp.Alignment.CENTER).setWidth(420);
  } catch (e) { Logger.log('海報載入失敗：' + e); }

  form.addSectionHeaderItem().setTitle('🚆 當天行程').setHelpText(
    '9:00　松山車站集合（B1 進站口）\n' +
    '9:12　搭火車到基隆（約 9:50 到，從「南站」出站口出站）\n' +
    '10:10　陽明海洋文化藝術館（自行前往者集合點）\n' +
    '12:00　午餐：湖南小館（合菜）\n' +
    '13:30　基隆塔\n' +
    '14:15　麗都蝶客花園（看海景、拍團體照）\n' +
    '15:26　搭火車回松山（約 16:01 到）\n\n' +
    '👉 景點介紹、雨天版、地圖：\n' +
    'https://rogerhsieh-cl.github.io/keelung-trip/attractions.html');

  form.addSectionHeaderItem().setTitle('💰 費用').setHelpText(
    '【自付】\n' +
    '・報名費 $200／人（含陽明館門票與午餐，成員與非成員相同）\n' +
    '・火車票 單程約 $48（來回約 $96）\n\n' +
    '【免繳報名費】\n' +
    '・6 歲以下兒童、傳教士（教會補助）\n\n' +
    '【教會支出】\n' +
    '・活動保險（全體參加者）');

  form.addSectionHeaderItem().setTitle('☔ 下雨怎麼辦').setHelpText(
    '改雨天版（室內為主），前一天晚上在 LINE 群組公告。');

  // 3. 第 2 頁：誰要來
  form.addPageBreakItem().setTitle('1／4　報名人資料');
  form.addSectionHeaderItem().setTitle('🛡 保險資料').setHelpText(
    '本次活動將為參加者投保，需要姓名、身分證字號與出生日期。\n' +
    '資料僅供投保使用，只有活動負責人可以查看，活動結束後刪除。');
  form.addTextItem().setTitle('代表人姓名（與身分證相同）').setRequired(true);
  form.addTextItem().setTitle('代表人身分證字號（外籍人士請填居留證號）')
    .setValidation(FormApp.createTextValidation().requireTextMatchesPattern('^[A-Za-z][A-Da-d1289][0-9]{8}$')
      .setHelpText('格式錯誤，請填 1 個英文字母加 9 碼數字').build())
    .setRequired(true);
  form.addDateItem().setTitle('代表人出生日期').setRequired(true);
  form.addTextItem().setTitle('聯絡電話或 LINE 名稱').setRequired(true);
  form.addMultipleChoiceItem().setTitle('身分')
    .setChoiceValues(['教會成員', '非成員（受邀的朋友）']).setRequired(true);
  form.addTextItem().setTitle('邀請人').setHelpText('非成員請填：是誰邀請你的？');
  var nums = ['0','1','2','3','4','5','6','7','8','9','10'];
  form.addListItem().setTitle('大人人數（12 歲以上，含自己）').setChoiceValues(nums).setRequired(true);
  form.addListItem().setTitle('小孩人數（12 歲以下）').setChoiceValues(nums).setRequired(true);
  form.addListItem().setTitle('其中長輩人數（65 歲以上）').setChoiceValues(nums).setRequired(true);
  var hasCompanion = form.addMultipleChoiceItem().setTitle('有同行者嗎？（含小孩）').setRequired(true);

  // 3b. 同行者保險資料（有同行者才會進到這一頁）
  var pgCompanion = form.addPageBreakItem().setTitle('2／4　同行者保險資料');
  form.addSectionHeaderItem().setTitle('🛡 同行者保險資料').setHelpText(
    '每位同行者（含小孩）都要填：姓名、身分證字號、出生日期。\n' +
    '最多 5 位；超過 5 位請填在最下方的欄位。');
  var idRule = FormApp.createTextValidation().requireTextMatchesPattern('^[A-Za-z][A-Da-d1289][0-9]{8}$')
    .setHelpText('格式錯誤，請填 1 個英文字母加 9 碼數字').build();
  for (var i = 1; i <= 5; i++) {
    form.addSectionHeaderItem().setTitle('同行者 ' + i + (i === 1 ? '（必填）' : '（沒有就跳過）'));
    form.addTextItem().setTitle('同行者' + i + ' 姓名（與身分證相同）').setRequired(i === 1);
    form.addTextItem().setTitle('同行者' + i + ' 身分證字號').setValidation(idRule).setRequired(i === 1);
    form.addDateItem().setTitle('同行者' + i + ' 出生日期').setRequired(i === 1);
  }
  form.addParagraphTextItem().setTitle('第 6 位以後的同行者（沒有可不填）')
    .setHelpText('每人一行，格式：姓名／身分證字號／出生日期（例：王小明／A123456789／2015-03-08）');

  // 4. 交通
  var pgTransport = form.addPageBreakItem().setTitle('3／4　怎麼去、怎麼回');
  hasCompanion.setChoices([
    hasCompanion.createChoice('有同行者', pgCompanion),
    hasCompanion.createChoice('沒有，只有我自己', pgTransport)
  ]);
  form.addMultipleChoiceItem().setTitle('怎麼去基隆')
    .setChoiceValues(['搭火車，9:12 從松山出發（團體）', '開車', '自行前往，午餐會合']).setRequired(true);
  form.addMultipleChoiceItem().setTitle('怎麼回家')
    .setChoiceValues(['15:26 火車，團體一起回', '午餐後或下午自由行，自行回家']).setRequired(true);

  // 5. 第 4 頁：需求
  form.addPageBreakItem().setTitle('4／4　飲食與行動需求');
  form.addCheckboxItem().setTitle('飲食需求').setHelpText('合菜會先請餐廳準備')
    .setChoiceValues(['不吃辣', '素食', '不吃牛', '不吃豬', '食物過敏（請寫在備註）']);
  form.addCheckboxItem().setTitle('行動需求').setHelpText('我們會把路線與集合點安排得更好走')
    .setChoiceValues(['需要輪椅或助行器', '有嬰兒車', '不方便走階梯與坡道', '走遠需要多休息']);
  form.addParagraphTextItem().setTitle('備註');
  var confirm = form.addCheckboxItem().setTitle('確認（兩項都要勾）').setRequired(true);
  confirm.setChoiceValues([
    '我知道車票自付，報名費每人 $200（含門票與午餐）；6 歲以下兒童與傳教士免繳',
    '我知道下雨會改雨天版，並會看 LINE 群組公告'
  ]);
  confirm.setValidation(FormApp.createCheckboxValidation()
    .requireSelectAtLeast(2)
    .setHelpText('請兩項都勾選才能送出')
    .build());

  Logger.log('填表網址：' + form.getPublishedUrl());
}
