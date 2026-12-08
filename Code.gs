/**
 * SML Asset Transfer System — Google Apps Script Backend
 * ระบบโอนย้ายทรัพย์สิน — บริษัท สยามกลการโลจิสติกส์ จำกัด
 *
 * DEPLOY:
 *  1. เปิด Google Sheet ที่จะใช้เป็นฐานข้อมูล (สร้างใหม่ก็ได้)
 *  2. Extensions > Apps Script > วางไฟล์นี้ทับ Code.gs
 *  3. แก้ค่าคงที่ CONFIG ด้านล่าง (โดยเฉพาะ FRONTEND_URL หลัง deploy GitHub Pages แล้ว)
 *  4. Deploy > New deployment > Web app
 *       - Execute as: Me
 *       - Who has access: Anyone
 *  5. คัดลอก Web App URL ไปใส่ใน index.html (GAS_URL)
 *  6. รันฟังก์ชัน setup() หนึ่งครั้งจากตัวแก้ไข Apps Script เพื่อสร้างชีตทั้งหมดอัตโนมัติ
 *  7. เปิดชีต Users แล้วเพิ่มผู้ใช้ระดับ Admin อย่างน้อย 1 คน (Username, Password, Role=admin) ด้วยตนเอง
 *       ก่อนเริ่มใช้งานจริง — ไม่เช่นนั้นจะไม่มีใคร login เข้าระบบได้เลย (ไม่มีรหัสผ่านสำรองอีกต่อไป)
 */

// ============================================================
// CONFIG
// ============================================================
const CONFIG = {
  SHEET_ID: '', // เว้นว่าง = ใช้ Sheet ที่ผูกกับสคริปต์นี้ (แนะนำ) หรือใส่ Sheet ID ถ้ารันแบบ standalone
  FRONTEND_URL: 'https://hunnysri91021-sml.github.io/asset-transfer', // TODO: แก้เป็น URL จริงหลัง deploy GitHub Pages
  COMPANY_NAME: 'บริษัท สยามกลการโลจิสติกส์ จำกัด',
  DRIVE_FOLDER_NAME: 'SML_Asset_Transfer_Images',
  DEFAULT_TIMEOUT_MS: 15000,
  // SharePoint — ไม่ใช่ความลับ (แค่ระบุตำแหน่งไซต์/โฟลเดอร์) ส่วน Tenant/Client ID/Secret เก็บแยกใน
  // Script Properties เท่านั้น (ดู getSharePointAccessToken_) ไม่ฝังในโค้ดนี้เพื่อความปลอดภัย
  SHAREPOINT_HOSTNAME: 'siammotor.sharepoint.com',
  SHAREPOINT_SITE_PATH: '/sites/Chosiya_Server',
  SHAREPOINT_FOLDER: 'Doc_Assets-2026'
};

const SHEETS = {
  ASSETS: 'Assets',
  DEPT_CODES: 'DeptCodes',
  USERS: 'Users',
  TRANSFER_QUEUE: 'TransferQueue',
  TRANSFERS: 'Transfers',
  ITEMS: 'TransferItems',
  SALES: 'Sales',
  SALE_ITEMS: 'SaleItems',
  WRITEOFFS: 'WriteOffs',
  WRITEOFF_ITEMS: 'WriteOffItems',
  AUCTION_BIDS: 'AuctionBids',
  AUCTION_BID_ITEMS: 'AuctionBidItems',
  AUCTION_OFFLIST: 'AuctionOffListing',
  LOG: 'ActivityLog',
  ASSET_LAYOUTS: 'AssetLayouts',
  ASSET_COUNT_ROUNDS: 'AssetCountRounds',
  ASSET_COUNT_ITEMS: 'AssetCountItems'
};

const HEADERS = {
  ASSETS: ['AssetID', 'AssetName', 'Department', 'Division', 'WorkGroup', 'PurchaseDate', 'PurchasePrice', 'BookValue', 'Custodian', 'Location', 'Tag', 'ScrapPrice', 'MinSalePrice', 'ImageURL', 'ImageURLOverride', 'UpdatedAt', 'SyncFlag', 'SyncNote', 'SendToAuction', 'AuctionReferencePrice', 'AuctionSold', 'AuctionBuyer', 'AuctionSoldPrice', 'AuctionSoldAt', 'AuctionInterestCount', 'AuctionCancelledAt', 'LayoutID', 'LayoutX', 'LayoutY', 'LayoutPinUpdatedAt', 'Note'],
  ASSET_LAYOUTS: ['LayoutID', 'Name', 'ImageURL', 'CreatedAt', 'CreatedBy'],
  DEPT_CODES: ['DeptName', 'Code', 'ApproverName', 'ApproverEmail', 'SkipApprovalEmail', 'StartSeqTransfer', 'StartSeqSale', 'StartSeqWriteOff'],
  USERS: ['Username', 'Password', 'Role', 'Departments', 'CanViewPrices', 'CreatedAt', 'CanExportAuction', 'DisabledCategories'],
  TRANSFER_QUEUE: ['AssetID', 'Purpose', 'AddedBy', 'AddedAt'],
  // หมายเหตุ: ApproverName/ApproverEmail/ApprovalToken เดิม (ตั้งแต่ก่อนมีฟีเจอร์อนุมัติ 2 ฝ่าย)
  // ผูกกับ "ฝ่ายโอน" (FromDept) มาตั้งแต่แรกอยู่แล้ว (ฝั่ง frontend auto-fill จาก cFromDept) —
  // คอลัมน์ To* ที่เพิ่มใหม่คือผู้อนุมัติ "ฝ่ายรับโอน" (ToDept) ส่วน FromDecision/FromDecidedAt
  // คือการติดตามผลตัดสินใจของฝ่ายโอน (ชุดเดิม) แยกจาก ApprovedAt ซึ่งเป็นเวลาที่เอกสาร "จบ" จริง
  // (ทั้ง 2 ฝ่ายอนุมัติครบ หรือถูกปฏิเสธ)
  TRANSFERS: ['TransferID', 'RunningNo', 'CreatedAt', 'Subject', 'SubjectOther', 'Purpose', 'FromDept', 'FromDeptCode', 'ToDept', 'Status', 'ApproverName', 'ApproverEmail', 'ApprovalToken', 'ApprovedAt', 'ApproverComment', 'CreatedBy', 'CreatedByEmail', 'NotifiedAt', 'ToSignEmail', 'ToApproverName', 'ToApproverEmail', 'ToApprovalToken', 'ToApproverComment', 'FromDecision', 'FromDecidedAt', 'ToDecision', 'ToDecidedAt', 'FromSignEmail'],
  ITEMS: ['TransferID', 'LineNo', 'AssetID', 'AssetName', 'FromDeptName', 'FromSignName', 'ToDeptName', 'ToSignName', 'Remark', 'ImageURL'],
  SALES: ['SaleID', 'RunningNo', 'CreatedAt', 'FromDept', 'FromDeptCode', 'Buyer', 'Remark', 'Status', 'ApproverName', 'ApproverEmail', 'ApprovalToken', 'ApprovedAt', 'ApproverComment', 'CreatedBy', 'CreatedByEmail', 'NotifiedAt', 'Channel', 'SaleConfirmedAt', 'OffSystemRound'],
  SALE_ITEMS: ['SaleID', 'LineNo', 'AssetID', 'AssetName', 'ScrapPrice', 'AuctionPrice', 'SalePrice', 'Remark', 'ImageURL', 'Voided'],
  WRITEOFFS: ['WriteOffID', 'RunningNo', 'CreatedAt', 'FromDept', 'FromDeptCode', 'Reason', 'Remark', 'Status', 'ApproverName', 'ApproverEmail', 'ApprovalToken', 'ApprovedAt', 'ApproverComment', 'CreatedBy', 'CreatedByEmail', 'NotifiedAt'],
  WRITEOFF_ITEMS: ['WriteOffID', 'LineNo', 'AssetID', 'AssetName', 'ScrapPrice', 'Remark', 'ImageURL', 'Voided'],
  AUCTION_BIDS: ['BidID', 'RunningNo', 'CreatedAt', 'BidderName', 'BidderContact', 'Remark', 'CreatedBy', 'Round'],
  AUCTION_BID_ITEMS: ['BidID', 'LineNo', 'AssetID', 'AssetName', 'Price'],
  AUCTION_OFFLIST: ['AssetID', 'AssetName', 'AuctionSold', 'AuctionBuyer', 'AuctionSoldPrice', 'AuctionSoldAt', 'AuctionCancelledAt'],
  LOG: ['Timestamp', 'TransferID', 'Action', 'By', 'Detail'],
  // ตรวจนับทรัพย์สินประจำรอบ — เปิดรอบครั้งเดียวครอบคลุมทุกหน่วยงานพร้อมกัน แต่ละหน่วยงานตรวจเฉพาะทรัพย์สินของ
  // ตัวเอง (กรองด้วยคอลัมน์ Department ที่ denormalize ไว้ในแถวนี้เอง ไม่ต้อง join กับชีต Assets ทุกครั้ง)
  ASSET_COUNT_ROUNDS: ['RoundID', 'RunningNo', 'CreatedAt', 'CreatedBy', 'Status', 'ClosedAt', 'ClosedBy', 'TotalItems'],
  ASSET_COUNT_ITEMS: ['RoundID', 'AssetID', 'AssetName', 'Department', 'Status', 'Note', 'CheckedBy', 'CheckedAt']
};

const DEFAULT_DEPT_CODES = [
  ['Admin', 'ADM'],
  ['ตรวจสอบ', 'INS'],
  ['PAR', 'PAR'],
  ['ส่วนกลาง', 'CEN'],
  ['สำนักงาน PDI', 'PDI'],
  ['บัญชี', 'ACB'],
  ['อาคาร', 'BLD'],
  ['ล้างรถ', 'WAS'],
  ['ติดตั้ง ACC', 'ACC'],
  ['Safety', 'SAF'],
  ['Yard', 'YRD'],
  ['ปรับแต่ง', 'REP'],
  ['บุคคลและกิจการทั่วไป', 'ADM']
];

const STATUS = {
  DRAFT: 'Draft',
  PENDING: 'PendingApproval',
  APPROVED: 'Approved',
  REJECTED: 'Rejected',
  VOIDED: 'Voided' // ใช้เมื่อ Admin กด "คืนสถานะใช้งาน" ยกเลิกผลของใบขาย/ใบตัดชำรุดที่อนุมัติแล้ว
};

// ============================================================
// SETUP — run once manually from the Apps Script editor
// ============================================================
function setup() {
  const ss = getSS_();
  ensureSheet_(ss, SHEETS.ASSETS, HEADERS.ASSETS);
  const deptSheet = ensureSheet_(ss, SHEETS.DEPT_CODES, HEADERS.DEPT_CODES);
  if (deptSheet.getLastRow() < 2) {
    deptSheet.getRange(2, 1, DEFAULT_DEPT_CODES.length, 2).setValues(DEFAULT_DEPT_CODES);
  }
  ensureSheet_(ss, SHEETS.USERS, HEADERS.USERS);
  ensureSheet_(ss, SHEETS.TRANSFER_QUEUE, HEADERS.TRANSFER_QUEUE);
  ensureSheet_(ss, SHEETS.TRANSFERS, HEADERS.TRANSFERS);
  ensureSheet_(ss, SHEETS.ITEMS, HEADERS.ITEMS);
  ensureSheet_(ss, SHEETS.SALES, HEADERS.SALES);
  ensureSheet_(ss, SHEETS.SALE_ITEMS, HEADERS.SALE_ITEMS);
  ensureSheet_(ss, SHEETS.WRITEOFFS, HEADERS.WRITEOFFS);
  ensureSheet_(ss, SHEETS.WRITEOFF_ITEMS, HEADERS.WRITEOFF_ITEMS);
  ensureSheet_(ss, SHEETS.AUCTION_BIDS, HEADERS.AUCTION_BIDS);
  ensureSheet_(ss, SHEETS.AUCTION_BID_ITEMS, HEADERS.AUCTION_BID_ITEMS);
  ensureSheet_(ss, SHEETS.AUCTION_OFFLIST, HEADERS.AUCTION_OFFLIST);
  ensureSheet_(ss, SHEETS.LOG, HEADERS.LOG);
  ensureSheet_(ss, SHEETS.ASSET_LAYOUTS, HEADERS.ASSET_LAYOUTS);
  ensureSheet_(ss, SHEETS.ASSET_COUNT_ROUNDS, HEADERS.ASSET_COUNT_ROUNDS);
  ensureSheet_(ss, SHEETS.ASSET_COUNT_ITEMS, HEADERS.ASSET_COUNT_ITEMS);
  Logger.log('Setup complete. Sheets ready: ' + Object.values(SHEETS).join(', '));
}

function getSS_() {
  return CONFIG.SHEET_ID ? SpreadsheetApp.openById(CONFIG.SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
  }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  } else {
    // make sure header row matches (append any missing columns at the end)
    const existing = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const missing = headers.filter(h => existing.indexOf(h) === -1);
    if (missing.length) {
      sh.getRange(1, existing.length + 1, 1, missing.length).setValues([missing]);
    }
  }
  return sh;
}

// ============================================================
// HTTP ENTRY POINTS
// ============================================================
function doGet(e) {
  try {
    resetUsersRowsCache_();
    resetDisposalDataCache_();
    const action = (e.parameter.action || '').trim();
    let result;
    switch (action) {
      case 'ping':
        result = { ok: true, time: new Date().toISOString() };
        break;
      case 'getAssets':
        result = { ok: true, data: getAssets_(e.parameter.q || '') };
        break;
      case 'getAssetsFull':
        result = { ok: true, data: getAssetsFull_(e.parameter.q || '') };
        break;
      case 'getOffSystemSaleCandidates':
        result = { ok: true, data: getOffSystemSaleCandidates_(e.parameter.q || '') };
        break;
      case 'getAssetListBundle':
        if (!isValidUserPassword_(e.parameter.password)) {
          result = { ok: false, error: 'กรุณาเข้าสู่ระบบก่อนใช้งาน' };
        } else {
          result = { ok: true, data: getAssetListBundle_(e.parameter.q || '') };
        }
        break;
      case 'getAuctionPublicEnabled':
        result = { ok: true, data: { enabled: getAuctionPublicEnabled_() } };
        break;
      case 'getNavVisibilitySettings':
        result = { ok: true, data: getNavVisibilitySettings_() };
        break;
      case 'getAuctionPriceBrackets':
        result = { ok: true, data: { brackets: getAuctionPriceBrackets_() } };
        break;
      case 'getAuctionIntroContent':
        result = { ok: true, data: getAuctionIntroContent_() };
        break;
      case 'getAuctionIntroButtonsSettings':
        result = { ok: true, data: getAuctionIntroButtonsSettings_() };
        break;
      case 'getAuctionClosedNotice':
        result = { ok: true, data: getAuctionClosedNotice_() };
        break;
      case 'getAuctionSystemStatus':
        result = { ok: true, data: getAuctionSystemStatus_() };
        break;
      case 'getAuctionListing':
        result = getAuctionListingPublic_(e.parameter.password);
        break;
      case 'getAuctionSoldListing':
        result = { ok: true, data: getAuctionSoldListing_() };
        break;
      case 'getDirectSoldListing':
        result = { ok: true, data: getDirectSoldListing_() };
        break;
      case 'getAuctionBidLiveSummary':
        result = getAuctionBidLiveSummaryPublic_(e.parameter.password);
        break;
      case 'getAuctionBidListPublicEnabled':
        result = { ok: true, data: { enabled: getAuctionBidListPublicEnabled_() } };
        break;
      case 'getAuctionBidPublicList':
        result = getAuctionBidPublicList_();
        break;
      case 'getAuctionWinnersPublicEnabled':
        result = { ok: true, data: { enabled: getAuctionWinnersPublicEnabled_() } };
        break;
      case 'getAuctionWinnersPublicList':
        result = getAuctionWinnersPublicList_(e.parameter.round);
        break;
      case 'getAuctionRoundInfo':
        result = { ok: true, data: getAuctionRoundInfo_() };
        break;
      case 'getAuctionIntroBundle':
        result = getAuctionIntroBundle_();
        break;
      case 'getDeptCodes':
        result = { ok: true, data: getDeptCodes_() };
        break;
      case 'getTransferQueue':
        result = { ok: true, data: getTransferQueue_() };
        break;
      case 'getSaleQueue':
        result = { ok: true, data: getSaleQueue_() };
        break;
      case 'getWriteOffQueue':
        result = { ok: true, data: getWriteOffQueue_() };
        break;
      case 'getTransfers':
        result = { ok: true, data: getTransfers_(e.parameter) };
        break;
      case 'getTransfer':
        result = { ok: true, data: getTransferFull_(e.parameter.id) };
        break;
      case 'getApprovalView':
        result = getApprovalView_(e.parameter.id, e.parameter.token);
        break;
      case 'getSales':
        result = { ok: true, data: getSales_(e.parameter) };
        break;
      case 'getSale':
        result = { ok: true, data: getSaleFull_(e.parameter.id) };
        break;
      case 'getSaleApprovalView':
        result = getSaleApprovalView_(e.parameter.id, e.parameter.token);
        break;
      case 'getWriteOffs':
        result = { ok: true, data: getWriteOffs_(e.parameter) };
        break;
      case 'getWriteOff':
        result = { ok: true, data: getWriteOffFull_(e.parameter.id) };
        break;
      case 'getWriteOffApprovalView':
        result = getWriteOffApprovalView_(e.parameter.id, e.parameter.token);
        break;
      case 'getAssetPublicView':
        result = getAssetPublicView_(e.parameter.id);
        break;
      default:
        result = { ok: false, error: 'Unknown action: ' + action };
    }
    return respond_(result, e.parameter.callback);
  } catch (err) {
    return respond_({ ok: false, error: String(err) }, e.parameter.callback);
  }
}

function doPost(e) {
  try {
    resetUsersRowsCache_();
    resetDisposalDataCache_();
    const body = JSON.parse(e.postData.contents);
    const action = body.action;
    let result;
    switch (action) {
      case 'addToTransferQueue':
        result = addToTransferQueue_(body);
        break;
      case 'removeFromTransferQueue':
        result = removeFromTransferQueue_(body);
        break;
      case 'addToSaleQueue':
        result = addToSaleQueue_(body);
        break;
      case 'removeFromSaleQueue':
        result = removeFromSaleQueue_(body);
        break;
      case 'addToWriteOffQueue':
        result = addToWriteOffQueue_(body);
        break;
      case 'removeFromWriteOffQueue':
        result = removeFromWriteOffQueue_(body);
        break;
      case 'createTransfer':
        result = createTransfer_(body);
        break;
      case 'decideTransfer':
        result = decideTransfer_(body);
        break;
      case 'createSale':
        result = createSale_(body);
        break;
      case 'adminConfirmSale':
        result = adminConfirmSale_(body);
        break;
      case 'decideSale':
        result = decideSale_(body);
        break;
      case 'createWriteOff':
        result = createWriteOff_(body);
        break;
      case 'decideWriteOff':
        result = decideWriteOff_(body);
        break;
      case 'uploadImage':
        result = uploadImage_(body);
        break;
      case 'login':
        result = login_(body);
        break;
      case 'heartbeat':
        result = heartbeat_(body);
        break;
      case 'logout':
        result = logout_(body);
        break;
      case 'exportAuctionListingPdf':
        result = exportAuctionListingPdf_(body);
        break;
      case 'adminGetOnlineUsers':
        result = adminGetOnlineUsers_(body);
        break;
      case 'adminGetActivityLog':
        result = adminGetActivityLog_(body);
        break;
      case 'adminGetUsers':
        result = getUsers_(body);
        break;
      case 'adminSaveUser':
        result = adminSaveUser_(body);
        break;
      case 'adminDeleteUser':
        result = adminDeleteUser_(body);
        break;
      case 'adminSaveAsset':
        result = adminSaveAsset_(body);
        break;
      case 'adminDeleteAsset':
        result = adminDeleteAsset_(body);
        break;
      case 'adminGetSettings':
        result = adminGetSettings_(body);
        break;
      case 'getSettingsBundle':
        result = getSettingsBundle_(body);
        break;
      case 'adminSaveSourceSheetLink':
        result = adminSaveSourceSheetLink_(body);
        break;
      case 'adminSaveAuctionPublicSetting':
        result = adminSaveAuctionPublicSetting_(body);
        break;
      case 'adminSaveNavVisibilitySettings':
        result = adminSaveNavVisibilitySettings_(body);
        break;
      case 'adminSaveAuctionIntroButtonsSettings':
        result = adminSaveAuctionIntroButtonsSettings_(body);
        break;
      case 'adminGetAuctionCandidates':
        result = getAuctionCandidates_(body);
        break;
      case 'adminSetAuctionSelection':
        result = adminSetAuctionSelection_(body);
        break;
      case 'adminSetAuctionSystemEnabled':
        result = adminSetAuctionSystemEnabled_(body);
        break;
      case 'adminSetAuctionSold':
        result = adminSetAuctionSold_(body);
        break;
      case 'adminConfirmAuctionWinner':
        result = adminConfirmAuctionWinner_(body);
        break;
      case 'adminCancelAuctionWinner':
        result = adminCancelAuctionWinner_(body);
        break;
      case 'adminRecordOffSystemSale':
        result = adminRecordOffSystemSale_(body);
        break;
      case 'adminConfirmSaleChannelCompleted':
        result = adminConfirmSaleChannelCompleted_(body);
        break;
      case 'exportGenericListPdf':
        result = exportGenericListPdf_(body);
        break;
      case 'adminVoidSaleDoc':
        result = adminVoidSaleDoc_(body);
        break;
      case 'adminVoidSalePendingItems':
        result = adminVoidSalePendingItems_(body);
        break;
      case 'adminMoveSaleToDirect':
        result = adminMoveSaleToDirect_(body);
        break;
      case 'adminGetPendingAuctionSaleDocsForAssets':
        result = adminGetPendingAuctionSaleDocsForAssets_(body);
        break;
      case 'adminStartNewAuctionRound':
        result = adminStartNewAuctionRound_(body);
        break;
      case 'adminUndoStartAuctionRound':
        result = adminUndoStartAuctionRound_(body);
        break;
      case 'adminMergeAuctionRounds':
        result = adminMergeAuctionRounds_(body);
        break;
      case 'markAuctionInterest':
        result = markAuctionInterest_(body);
        break;
      case 'adminCreateAuctionBid':
        result = adminCreateAuctionBid_(body);
        break;
      case 'adminDeleteAuctionBid':
        result = adminDeleteAuctionBid_(body);
        break;
      case 'adminUpdateAuctionBidItem':
        result = adminUpdateAuctionBidItem_(body);
        break;
      case 'adminDeleteAuctionBidItem':
        result = adminDeleteAuctionBidItem_(body);
        break;
      case 'adminGetAuctionBidDocuments':
        result = getAuctionBidDocuments_(body);
        break;
      case 'adminSaveAuctionBidListPublicSetting':
        result = adminSaveAuctionBidListPublicSetting_(body);
        break;
      case 'adminGetAuctionWinners':
        result = getAuctionWinnersAdmin_(body);
        break;
      case 'adminSaveAuctionWinnersPublicSetting':
        result = adminSaveAuctionWinnersPublicSetting_(body);
        break;
      case 'adminGetAuctionWinnersPublicSettings':
        result = adminGetAuctionWinnersPublicSettings_(body);
        break;
      case 'adminSaveAuctionWinnersPublicSettings':
        result = adminSaveAuctionWinnersPublicSettings_(body);
        break;
      case 'sendAuctionWinnersEmail':
        result = sendAuctionWinnersEmail_(body);
        break;
      case 'adminSaveAuctionPriceBrackets':
        result = adminSaveAuctionPriceBrackets_(body);
        break;
      case 'adminSaveAuctionIntroContent':
        result = adminSaveAuctionIntroContent_(body);
        break;
      case 'adminSaveAuctionClosedNotice':
        result = adminSaveAuctionClosedNotice_(body);
        break;
      case 'sendAuctionSummaryEmail':
        result = sendAuctionSummaryEmail_(body);
        break;
      case 'adminSyncScrapPriceToBookValue':
        result = adminSyncScrapPriceToBookValue_(body);
        break;
      case 'adminBackfillAssetTags':
        result = adminBackfillAssetTags_(body);
        break;
      case 'adminBackfillOffSystemAuctionSold':
        result = adminBackfillOffSystemAuctionSold_(body);
        break;
      case 'adminBackfillMoveSaleToDirectDocs':
        result = adminBackfillMoveSaleToDirectDocs_(body);
        break;
      case 'adminBackfillQueuePendingSaleAssets':
        result = adminBackfillQueuePendingSaleAssets_(body);
        break;
      case 'adminCheckDuplicateAssetStatus':
        result = adminCheckDuplicateAssetStatus_(body);
        break;
      case 'adminSyncFromSource':
        result = adminSyncFromSource_(body);
        break;
      case 'adminOpenAssetCountRound':
        result = adminOpenAssetCountRound_(body);
        break;
      case 'getMyAssetCountItems':
        result = getMyAssetCountItems_(body);
        break;
      case 'adminMarkAssetCountItems':
        result = adminMarkAssetCountItems_(body);
        break;
      case 'adminGetAssetCountReport':
        result = adminGetAssetCountReport_(body);
        break;
      case 'adminGetAssetCountRounds':
        result = adminGetAssetCountRounds_(body);
        break;
      case 'adminCloseAssetCountRound':
        result = adminCloseAssetCountRound_(body);
        break;
      case 'adminRestoreAsset':
        result = adminRestoreAsset_(body);
        break;
      case 'adminQuickDisposeAsset':
        result = adminQuickDisposeAsset_(body);
        break;
      case 'adminSaveDept':
        result = adminSaveDept_(body);
        break;
      case 'adminClearAssetQueues':
        result = adminClearAssetQueues_(body);
        break;
      case 'adminSaveNotifyEmails':
        result = adminSaveNotifyEmails_(body);
        break;
      case 'notifyAccountingGA':
        result = notifyAccountingGA_(body);
        break;
      case 'adminDeleteDept':
        result = adminDeleteDept_(body);
        break;
      case 'getAssetLayouts':
        result = getAssetLayouts_(body);
        break;
      case 'adminSaveLayout':
        result = adminSaveLayout_(body);
        break;
      case 'adminDeleteLayout':
        result = adminDeleteLayout_(body);
        break;
      case 'updateAssetLayoutPin':
        result = updateAssetLayoutPin_(body);
        break;
      case 'getLayoutAssetPins':
        result = getLayoutAssetPins_(body);
        break;
      default:
        result = { ok: false, error: 'Unknown action: ' + action };
    }
    return respond_(result);
  } catch (err) {
    return respond_({ ok: false, error: String(err) });
  }
}

function respond_(obj, callback) {
  const json = JSON.stringify(obj);
  if (callback) {
    return ContentService.createTextOutput(callback + '(' + json + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

// ============================================================
// ASSETS
// ============================================================
function getAssets_(q) {
  const disposed = getDisposedAssetStatus_();
  let rows = getAssetsRaw_(q);
  rows = rows.filter(r => !disposed[String(r.AssetID)]);
  return rows;
}

// รายการทรัพย์สินทั้งหมด (ไม่ซ่อนรายการที่ขาย/ตัดชำรุดแล้ว) พร้อมสถานะปัจจุบัน — ใช้กับแถบ "รายการทรัพย์สิน" และ "ข้อมูลรวม"
function getAssetsFull_(q) {
  const disposed = getDisposedAssetStatus_();
  const rows = getAssetsRaw_(q);
  rows.forEach(r => { r.AssetStatus = disposed[String(r.AssetID)] || 'Active'; });
  return rows;
}

// หน้าสาธารณะที่เปิดจากการสแกน QR code บนป้ายทรัพย์สิน (ไม่ต้อง login) — ตั้งใจคืนเฉพาะฟิลด์ที่ไม่อ่อนไหว
// (ไม่มีราคาซื้อ/มูลค่าทางบัญชี/ราคาซาก) ต่างจาก getAssets_/getAssetsFull_ ที่คืนทุกคอลัมน์ (ใช้สำหรับหน้าที่
// ต้อง login อยู่แล้วเป็นหลัก แต่ยังไม่ได้ล็อกไว้ที่ระดับ action เพราะมีจุดอื่นในระบบพึ่งพาอยู่)
function getAssetPublicView_(assetId) {
  const id = String(assetId || '').trim();
  if (!id) return { ok: false, error: 'ไม่พบรหัสทรัพย์สิน' };
  const sh = getSS_().getSheetByName(SHEETS.ASSETS);
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.AssetID]) === id) {
      const r = rowToObj_(values[i], idx);
      const disposed = getDisposedAssetStatus_();
      const hasLayoutPin = r.LayoutID && r.LayoutX !== '' && r.LayoutY !== '' && r.LayoutX !== undefined && r.LayoutY !== undefined;
      const layout = hasLayoutPin ? getLayoutById_(String(r.LayoutID)) : null;
      return {
        ok: true,
        data: {
          AssetID: r.AssetID,
          AssetName: r.AssetName,
          Department: r.Department,
          Division: r.Division,
          WorkGroup: r.WorkGroup,
          Custodian: r.Custodian,
          Location: r.Location,
          Tag: r.Tag,
          AssetStatus: disposed[String(r.AssetID)] || 'Active',
          DisplayImage: r.ImageURLOverride || r.ImageURL || '',
          LayoutName: layout ? layout.Name : '',
          LayoutImageURL: layout ? layout.ImageURL : '',
          LayoutX: hasLayoutPin ? parseFloat(r.LayoutX) : '',
          LayoutY: hasLayoutPin ? parseFloat(r.LayoutY) : ''
        }
      };
    }
  }
  return { ok: false, error: 'ไม่พบทรัพย์สินรหัส ' + id };
}

// หาผังตาม LayoutID เดียว — ใช้แสดงตำแหน่งปักหมุดของทรัพย์สินหนึ่งชิ้นที่หน้าสาธารณะ (สแกน QR) ไม่ต้อง login
// เพราะชื่อ/ภาพผังไม่ใช่ข้อมูลอ่อนไหว ต่างจาก getAssetLayouts_ ที่คืนทั้งรายการและบังคับ login ไว้
function getLayoutById_(layoutId) {
  const sh = getSS_().getSheetByName(SHEETS.ASSET_LAYOUTS);
  if (!sh) return null;
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.LayoutID]) === layoutId) return rowToObj_(values[i], idx);
  }
  return null;
}

// ============================================================
// ASSET LAYOUT PINS — ผังทรัพย์สินแบบกำหนดเอง (Admin อัปโหลดภาพผัง/แผนผังโรงงานเอง แล้วผู้ใช้ปักหมุดตำแหน่ง
// ทรัพย์สินบนภาพโดยตรงด้วยพิกัดเปอร์เซ็นต์ LayoutX/LayoutY เทียบกับขนาดภาพ 0-100) ใช้แทนพิกัด GPS จริง ซึ่งไม่
// แม่นยำพอในสถานที่แบบนี้ (เช่น ภายในโรงงาน/คลังสินค้าเดียวกันหลายอาคาร)
// การจัดการผัง (เพิ่ม/ลบ) เฉพาะ Admin แต่การปักหมุดทรัพย์สินบนผังที่มีอยู่ ผู้ใช้ที่ล็อกอินแล้วทุกคนทำได้
// ============================================================
function getAssetLayouts_(body) {
  if (!isValidUserPassword_(body.password)) return { ok: false, error: 'กรุณาเข้าสู่ระบบก่อนใช้งาน' };
  const sh = getSS_().getSheetByName(SHEETS.ASSET_LAYOUTS);
  if (!sh) return { ok: true, data: [] };
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  const rows = values.slice(1).filter(r => r[idx.LayoutID]).map(r => rowToObj_(r, idx));
  return { ok: true, data: rows };
}

function adminSaveLayout_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const user = getRequestingUser_(body.password);
  const name = String(body.name || '').trim();
  const imageUrl = String(body.imageUrl || '').trim();
  if (!name) return { ok: false, error: 'กรุณาระบุชื่อผัง' };
  if (!imageUrl) return { ok: false, error: 'กรุณาอัปโหลดภาพผัง' };
  const sh = getSS_().getSheetByName(SHEETS.ASSET_LAYOUTS);
  if (!sh) return { ok: false, error: 'ไม่พบชีต AssetLayouts กรุณาให้ Admin รันฟังก์ชัน setup() ใหม่ก่อน' };
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  const layoutId = Utilities.getUuid();
  const newRow = values[0].map(() => '');
  newRow[idx.LayoutID] = layoutId;
  newRow[idx.Name] = name;
  newRow[idx.ImageURL] = imageUrl;
  newRow[idx.CreatedAt] = new Date();
  newRow[idx.CreatedBy] = user ? user.username : 'admin';
  sh.appendRow(newRow);
  logActivity_('', 'ADMIN_SAVE_LAYOUT', user ? user.username : 'admin', 'เพิ่มผังทรัพย์สิน "' + name + '"');
  return { ok: true, data: { layoutId: layoutId } };
}

function adminDeleteLayout_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const layoutId = String(body.layoutId || '').trim();
  if (!layoutId) return { ok: false, error: 'กรุณาระบุผังที่ต้องการลบ' };
  const sh = getSS_().getSheetByName(SHEETS.ASSET_LAYOUTS);
  if (!sh) return { ok: false, error: 'ไม่พบชีต AssetLayouts' };
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.LayoutID]) === layoutId) {
      sh.deleteRow(i + 1);
      logActivity_('', 'ADMIN_DELETE_LAYOUT', 'admin', 'ลบผังทรัพย์สิน ' + layoutId);
      return { ok: true };
    }
  }
  return { ok: false, error: 'ไม่พบผังนี้' };
}

// ปักหมุดตำแหน่งทรัพย์สินบนผังที่กำหนดเอง — ผู้ใช้ที่ล็อกอินแล้วทุกคนปักได้ (ไม่จำกัด role)
// ส่ง clear:true เพื่อถอดหมุดออกจากผัง (เช่นย้ายไปผังอื่น หรือไม่ต้องการปักแล้ว)
function updateAssetLayoutPin_(body) {
  if (!isValidUserPassword_(body.password)) return { ok: false, error: 'กรุณาเข้าสู่ระบบก่อนปักหมุดตำแหน่ง' };
  const assetId = String(body.assetId || '').trim();
  if (!assetId) return { ok: false, error: 'ไม่พบรหัสทรัพย์สิน' };

  const sh = getSS_().getSheetByName(SHEETS.ASSETS);
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  if (idx.LayoutID === undefined || idx.LayoutX === undefined || idx.LayoutY === undefined) {
    return { ok: false, error: 'ไม่พบคอลัมน์ Layout ในชีต Assets กรุณาให้ Admin รันฟังก์ชัน setup() ใหม่ก่อน' };
  }

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.AssetID]) === assetId) {
      if (body.clear) {
        sh.getRange(i + 1, idx.LayoutID + 1).setValue('');
        sh.getRange(i + 1, idx.LayoutX + 1).setValue('');
        sh.getRange(i + 1, idx.LayoutY + 1).setValue('');
        if (idx.LayoutPinUpdatedAt !== undefined) sh.getRange(i + 1, idx.LayoutPinUpdatedAt + 1).setValue(new Date());
        logActivity_(assetId, 'CLEAR_ASSET_LAYOUT_PIN', 'user', 'ถอดหมุดทรัพย์สิน ' + assetId + ' ออกจากผัง');
        return { ok: true };
      }
      const layoutId = String(body.layoutId || '').trim();
      const x = parseFloat(body.x);
      const y = parseFloat(body.y);
      if (!layoutId) return { ok: false, error: 'กรุณาระบุผัง' };
      if (isNaN(x) || isNaN(y) || x < 0 || x > 100 || y < 0 || y > 100) {
        return { ok: false, error: 'ตำแหน่งที่ปักไม่ถูกต้อง' };
      }
      sh.getRange(i + 1, idx.LayoutID + 1).setValue(layoutId);
      sh.getRange(i + 1, idx.LayoutX + 1).setValue(x);
      sh.getRange(i + 1, idx.LayoutY + 1).setValue(y);
      if (idx.LayoutPinUpdatedAt !== undefined) sh.getRange(i + 1, idx.LayoutPinUpdatedAt + 1).setValue(new Date());
      logActivity_(assetId, 'UPDATE_ASSET_LAYOUT_PIN', 'user', 'ปักหมุดทรัพย์สิน ' + assetId + ' บนผัง ' + layoutId + ' (' + x.toFixed(1) + '%, ' + y.toFixed(1) + '%)');
      return { ok: true, data: { layoutId: layoutId, x: x, y: y } };
    }
  }
  return { ok: false, error: 'ไม่พบทรัพย์สินรหัส ' + assetId };
}

// คืนรายการทรัพย์สินทั้งหมดที่ปักหมุดไว้บนผังที่ระบุ — ใช้แสดงจุดทั้งหมดบนภาพผังในหน้า "ผังทรัพย์สิน"
function getLayoutAssetPins_(body) {
  if (!isValidUserPassword_(body.password)) return { ok: false, error: 'กรุณาเข้าสู่ระบบก่อนใช้งาน' };
  const layoutId = String(body.layoutId || '').trim();
  if (!layoutId) return { ok: false, error: 'กรุณาระบุผัง' };
  const rows = getAssetsRaw_();
  const disposed = getDisposedAssetStatus_();
  const pins = rows
    .filter(r => String(r.LayoutID) === layoutId && r.LayoutX !== '' && r.LayoutY !== '' && r.LayoutX !== undefined && r.LayoutY !== undefined)
    .map(r => ({
      AssetID: r.AssetID,
      AssetName: r.AssetName,
      Department: r.Department,
      DisplayImage: r.ImageURLOverride || r.ImageURL || '',
      LayoutX: parseFloat(r.LayoutX),
      LayoutY: parseFloat(r.LayoutY),
      AssetStatus: disposed[String(r.AssetID)] || 'Active'
    }));
  return { ok: true, data: pins };
}

function getAssetsRaw_(q) {
  const sh = getSS_().getSheetByName(SHEETS.ASSETS);
  const values = sh.getDataRange().getValues();
  const headers = values.shift();
  const idx = indexMap_(headers);
  let rows = values.map(r => rowToObj_(r, idx));
  if (q) {
    const qq = q.toString().toLowerCase();
    rows = rows.filter(r =>
      String(r.AssetID).toLowerCase().indexOf(qq) !== -1 ||
      String(r.AssetName).toLowerCase().indexOf(qq) !== -1 ||
      String(r.Custodian).toLowerCase().indexOf(qq) !== -1
    );
  }
  // resolve display image: override wins over original
  rows.forEach(r => { r.DisplayImage = r.ImageURLOverride || r.ImageURL || ''; });
  // ราคาซาก ใช้ค่าที่บันทึกไว้จริงในคอลัมน์ ScrapPrice ของชีต Assets โดยตรง (rowToObj_ อ่านมาให้แล้วด้านบน)
  // ไม่คำนวณอัตโนมัติจาก % อีกต่อไป — Admin แก้ไขค่านี้ได้ที่หน้า "รายการทรัพย์สิน" > แก้ไขทรัพย์สิน
  return rows;
}

// ============================================================
// ASSET QUEUE — ทรัพย์สินที่มาร์คไว้ล่วงหน้าจากหน้า "รายการทรัพย์สิน" เพื่อรอออกใบโอนย้าย/ขายออก/ตัดชำรุด
// ใช้ชีตเดียวกันร่วมกันทั้ง 3 ประเภท แยกด้วยคอลัมน์ Purpose
// ============================================================
const QUEUE_PURPOSES = { TRANSFER: 'Transfer', SALE: 'Sale', WRITEOFF: 'WriteOff' };
// ทรัพย์สิน 1 รายการ อยู่ในคิวรอได้ทีละ 1 ประเภทเท่านั้น (โอนย้าย/ขาย/ตัดชำรุด เลือกได้อย่างใดอย่างหนึ่ง)
const QUEUE_PURPOSE_LABEL_TH = { Transfer: 'โอนย้าย', Sale: 'ขาย', WriteOff: 'ตัดชำรุด' };

// ประกอบแถวคิวรอ 1 แถวจากข้อมูลคิว (q) + ข้อมูลทรัพย์สินที่เกี่ยวข้อง (a) + สถานะการขาย/ตัดชำรุด (disposed)
// แยกออกมาเป็นฟังก์ชันกลาง เพื่อให้ getAssetQueue_ (ใช้ทีละประเภท) และ getAssetListBundle_ (ใช้รวมทั้ง 3 ประเภทในคราวเดียว)
// ได้ผลลัพธ์รูปแบบเดียวกันเป๊ะ ไม่ต้องคัดลอกโค้ดซ้ำ
function buildQueueRow_(q, a, disposed) {
  return {
    AssetID: q.AssetID,
    AddedBy: q.AddedBy,
    AddedAt: q.AddedAt,
    AssetName: a.AssetName || '',
    Department: a.Department || '',
    DisplayImage: a.DisplayImage || '',
    PurchasePrice: a.PurchasePrice || 0,
    BookValue: a.BookValue || 0,
    ScrapPrice: a.ScrapPrice || 0,
    MinSalePrice: a.MinSalePrice || 0,
    AssetStatus: disposed[String(q.AssetID)] || 'Active'
  };
}

function getAssetQueue_(purpose) {
  const sh = getSS_().getSheetByName(SHEETS.TRANSFER_QUEUE);
  const values = sh.getDataRange().getValues();
  const headers = values.shift();
  const idx = indexMap_(headers);
  const queueRows = values
    .filter(r => r[idx.AssetID])
    .map(r => rowToObj_(r, idx))
    .filter(r => (r.Purpose || QUEUE_PURPOSES.TRANSFER) === purpose);

  const disposed = getDisposedAssetStatus_();
  const assetsById = {};
  getAssetsRaw_().forEach(a => { assetsById[String(a.AssetID)] = a; });

  return queueRows
    .map(q => buildQueueRow_(q, assetsById[String(q.AssetID)] || {}, disposed))
    .sort((x, y) => new Date(x.AddedAt) - new Date(y.AddedAt));
}

// เวอร์ชันรวมของ getAssetsFull_ + getTransferQueue_/getSaleQueue_/getWriteOffQueue_ สำหรับหน้า "รายการทรัพย์สิน" โดยเฉพาะ
// คำนวณ getDisposedAssetStatus_()/getAssetsRaw_()/อ่านชีต TransferQueue "ครั้งเดียว" แล้วประกอบผลลัพธ์ทั้ง 4 ส่วนจากข้อมูลชุดเดียวกัน
// แทนที่จะให้ 4 request แยกกัน (เดิม) ต่างคนต่างอ่านชีตเดิมซ้ำ — action เดิมทั้ง 4 ยังคงอยู่ตามปกติสำหรับหน้าอื่นที่ใช้แยกกัน
function getAssetListBundle_(q) {
  const disposed = getDisposedAssetStatus_();
  const lifecycleMeta = getAssetLifecycleMeta_();
  // ใช้บอก frontend ว่ารายการที่เคยถูก CC (AuctionCancelledAt) มีผู้เสนอราคารอบปัจจุบันเข้ามาแล้วหรือยัง — กันไม่ให้
  // สถานะ "ประมูลใหม่" ค้างแสดงตลอดไปทั้งที่มีคนยื่นประมูลใหม่แล้ว (ดู assetLifecycleBucket ฝั่ง frontend)
  const allAssets = getAssetsRaw_();
  const biddedAssetIds = getBiddedAssetIdSet_(allAssets);
  allAssets.forEach(r => {
    const id = String(r.AssetID);
    r.AssetStatus = disposed[id] || 'Active';
    r.SaleChannel = lifecycleMeta.channelByAsset[id] || '';
    r.SaleConfirmedAt = lifecycleMeta.confirmedByAsset[id] ? 1 : '';
    r.DisposedAt = lifecycleMeta.disposedAtByAsset[id] || '';
    r.PendingSale = !!lifecycleMeta.pendingSaleByAsset[id];
    r.PendingWriteOff = !!lifecycleMeta.pendingWriteOffByAsset[id];
    r.HasCurrentAuctionBid = biddedAssetIds.has(id);
  });

  let assets = allAssets;
  if (q) {
    const qq = q.toString().toLowerCase();
    assets = allAssets.filter(r =>
      String(r.AssetID).toLowerCase().indexOf(qq) !== -1 ||
      String(r.AssetName).toLowerCase().indexOf(qq) !== -1 ||
      String(r.Custodian).toLowerCase().indexOf(qq) !== -1
    );
  }

  const assetsById = {};
  allAssets.forEach(a => { assetsById[String(a.AssetID)] = a; });

  const qsh = getSS_().getSheetByName(SHEETS.TRANSFER_QUEUE);
  const qvalues = qsh.getDataRange().getValues();
  const qheaders = qvalues.shift();
  const qidx = indexMap_(qheaders);
  const allQueueRows = qvalues.filter(r => r[qidx.AssetID]).map(r => rowToObj_(r, qidx));

  function queueByPurpose(purpose) {
    return allQueueRows
      .filter(r => (r.Purpose || QUEUE_PURPOSES.TRANSFER) === purpose)
      .map(r => buildQueueRow_(r, assetsById[String(r.AssetID)] || {}, disposed))
      .sort((x, y) => new Date(x.AddedAt) - new Date(y.AddedAt));
  }

  return {
    assets: assets,
    transferQueue: queueByPurpose(QUEUE_PURPOSES.TRANSFER),
    saleQueue: queueByPurpose(QUEUE_PURPOSES.SALE),
    writeOffQueue: queueByPurpose(QUEUE_PURPOSES.WRITEOFF)
  };
}

function addToAssetQueue_(body, purpose) {
  const assetId = String(body.assetId || '').trim();
  if (!assetId) return { ok: false, error: 'กรุณาระบุรหัสทรัพย์สิน' };

  const disposed = getDisposedAssetStatus_();
  if (disposed[assetId]) return { ok: false, error: 'ทรัพย์สินนี้ถูกขาย/ตัดชำรุดไปแล้ว ไม่สามารถเพิ่มเข้าคิวได้' };

  // ล็อกช่วงตรวจสอบรายการซ้ำ + เพิ่มแถว กันซ้ำเมื่อมีคนกดเพิ่มทรัพย์สินเดียวกันเข้าคิวพร้อมกัน
  return withLock_(() => {
    const sh = getSS_().getSheetByName(SHEETS.TRANSFER_QUEUE);
    const values = sh.getDataRange().getValues();
    const headers = values[0];
    const idx = indexMap_(headers);
    // ชีตนี้เดิมมีแค่ AssetID/AddedBy/AddedAt (ก่อนเพิ่มคิวขาย/ตัดชำรุด) คอลัมน์ Purpose อาจยังไม่ถูกสร้างถ้ายังไม่ได้รัน setup() ใหม่
    if (idx.Purpose === undefined && purpose !== QUEUE_PURPOSES.TRANSFER) {
      return { ok: false, error: 'ชีต TransferQueue ยังไม่มีคอลัมน์ Purpose กรุณาให้ Admin รันฟังก์ชัน setup() ใหม่ใน Apps Script ก่อนใช้งานคิวขาย/คิวตัดชำรุด' };
    }
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][idx.AssetID]) !== assetId) continue;
      const rowPurpose = idx.Purpose !== undefined ? (values[i][idx.Purpose] || QUEUE_PURPOSES.TRANSFER) : QUEUE_PURPOSES.TRANSFER;
      if (rowPurpose === purpose) return { ok: true, data: { alreadyQueued: true } };
      // ทรัพย์สินนี้อยู่ในคิวรอประเภทอื่นอยู่แล้ว — เลือกได้เพียงคิวเดียวต่อทรัพย์สิน
      return { ok: false, error: 'ทรัพย์สินนี้อยู่ในคิวรอ' + (QUEUE_PURPOSE_LABEL_TH[rowPurpose] || rowPurpose) + 'อยู่แล้ว เลือกได้เพียงคิวเดียวต่อทรัพย์สิน' };
    }
    // เขียนตามตำแหน่งคอลัมน์จริงในชีต (idx) แทนการอิงลำดับคงที่ กันค่าคลาดเคลื่อนคอลัมน์เหมือนที่เคยเกิดกับชีต Users
    const newRow = headers.map(() => '');
    newRow[idx.AssetID] = assetId;
    if (idx.Purpose !== undefined) newRow[idx.Purpose] = purpose;
    newRow[idx.AddedBy] = body.addedBy || '';
    newRow[idx.AddedAt] = new Date();
    sh.appendRow(newRow);
    return { ok: true, data: { alreadyQueued: false } };
  });
}

function removeFromAssetQueue_(body, purpose) {
  const assetIds = (body.assetIds || []).map(String);
  if (!assetIds.length) return { ok: false, error: 'กรุณาระบุรายการที่ต้องการลบออกจากคิว' };
  const sh = getSS_().getSheetByName(SHEETS.TRANSFER_QUEUE);
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  let removed = 0;
  for (let i = values.length - 1; i >= 1; i--) {
    const rowPurpose = values[i][idx.Purpose] || QUEUE_PURPOSES.TRANSFER;
    if (rowPurpose === purpose && assetIds.indexOf(String(values[i][idx.AssetID])) !== -1) {
      sh.deleteRow(i + 1);
      removed++;
    }
  }
  return { ok: true, data: { removed } };
}

function getTransferQueue_() { return getAssetQueue_(QUEUE_PURPOSES.TRANSFER); }
function addToTransferQueue_(body) { return addToAssetQueue_(body, QUEUE_PURPOSES.TRANSFER); }
function removeFromTransferQueue_(body) { return removeFromAssetQueue_(body, QUEUE_PURPOSES.TRANSFER); }

function getSaleQueue_() { return getAssetQueue_(QUEUE_PURPOSES.SALE); }
function addToSaleQueue_(body) { return addToAssetQueue_(body, QUEUE_PURPOSES.SALE); }
function removeFromSaleQueue_(body) { return removeFromAssetQueue_(body, QUEUE_PURPOSES.SALE); }

function getWriteOffQueue_() { return getAssetQueue_(QUEUE_PURPOSES.WRITEOFF); }
function addToWriteOffQueue_(body) { return addToAssetQueue_(body, QUEUE_PURPOSES.WRITEOFF); }
function removeFromWriteOffQueue_(body) { return removeFromAssetQueue_(body, QUEUE_PURPOSES.WRITEOFF); }

// เมื่อทรัพย์สินถูกขาย/ตัดชำรุดจนอนุมัติเสร็จสมบูรณ์แล้ว (ไม่ว่างอีกต่อไป) ให้เอาออกจากคิวรอทุกประเภท
// กันไม่ให้ค้างเป็นรายการ "ผี" ในคิวโอนย้าย/ขาย/ตัดชำรุดที่เลือกไว้ก่อนหน้า
function purgeAssetFromAllQueues_(assetIds) {
  if (!assetIds || !assetIds.length) return;
  removeFromAssetQueue_({ assetIds: assetIds }, QUEUE_PURPOSES.TRANSFER);
  removeFromAssetQueue_({ assetIds: assetIds }, QUEUE_PURPOSES.SALE);
  removeFromAssetQueue_({ assetIds: assetIds }, QUEUE_PURPOSES.WRITEOFF);
}

// Admin ใช้ล้างคิวรอที่ค้างซ้ำมากกว่า 1 ประเภทของทรัพย์สินชิ้นเดียว (ข้อมูลเก่าก่อนมีการบังคับ "เลือกได้คิวเดียว"
// ใน addToAssetQueue_ หรือกรณีผิดปกติอื่น) — เอาออกจากคิวรอทุกประเภท ให้เลือกเข้าคิวใหม่ได้ถูกต้องอีกครั้ง
function adminClearAssetQueues_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const assetId = String(body.assetId || '').trim();
  if (!assetId) return { ok: false, error: 'กรุณาระบุรหัสทรัพย์สิน' };
  purgeAssetFromAllQueues_([assetId]);
  logActivity_('', 'ADMIN_CLEAR_ASSET_QUEUES', 'admin', 'ล้างคิวรอซ้ำของทรัพย์สิน ' + assetId);
  return { ok: true };
}

// AssetStatus (Active/Sold/WrittenOff) คำนวณสดจากเอกสารขาย/ตัดชำรุดที่อนุมัติแล้วเสมอ (ดู getDisposedAssetStatus_)
// แต่ค่านั้นไม่เคยถูกเขียนกลับไปที่ชีต Assets เอง ทำให้เปิดชีตดูตรงๆ หรือดูสรุปแยกตามแท็กสถานะในหน้า Dashboard
// แล้วไม่เห็นความเปลี่ยนแปลง — ฟังก์ชันนี้เขียนคอลัมน์ Tag ในชีต Assets ให้ตรงกับผลจริงด้วย ทุกครั้งที่มีการ
// อนุมัติขาย/ตัดชำรุด (หรือคืนสถานะใช้งาน) เพื่อให้ทั้งชีตดิบและ Dashboard สอดคล้องกัน
// เขียนคอลัมน์ Tag กลับทีเดียวทั้งคอลัมน์ด้วย setValues (แทน setValue ทีละแถวในลูป) เพราะแต่ละ setValue
// คือ 1 API call ไปยัง Sheets — ถ้ามี assetIds จำนวนมาก (เช่นตอนกด "ซิงค์แท็กสถานะย้อนหลัง" ที่ไล่ทั้งชีต)
// จะช้ามากจนอาจชนลิมิตเวลาทำงานของ Apps Script ได้ รวมเป็น 1 คำสั่งเดียวเร็วกว่าหลายเท่า
function setAssetsTag_(assetIds, tagValue) {
  if (!assetIds || !assetIds.length) return;
  const sh = getSS_().getSheetByName(SHEETS.ASSETS);
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  if (idx.Tag === undefined || idx.AssetID === undefined) return;
  const idSet = {};
  assetIds.forEach(id => { idSet[String(id)] = true; });
  let dirty = false;
  const tagCol = [];
  for (let i = 1; i < values.length; i++) {
    if (idSet[String(values[i][idx.AssetID])]) { tagCol.push([tagValue]); dirty = true; }
    else tagCol.push([values[i][idx.Tag]]);
  }
  if (dirty) sh.getRange(2, idx.Tag + 1, tagCol.length, 1).setValues(tagCol);
}

// แปลงสถานะที่คำนวณสด ('Sold'/'WrittenOff'/อื่นๆ) ให้เป็นค่า Tag ที่ตรงกัน — ใช้ตรงๆ ไม่ได้ทุกจุด เพราะบางจุด (เช่น
// adminSetAuctionSold_ ตอนยกเลิกเครื่องหมายขายแล้ว) ต้องคำนวณสถานะใหม่หลังเปลี่ยนแปลงก่อนค่อยแปลงเป็น Tag
function tagForDisposedStatus_(status) {
  if (status === 'Sold') return 'ขาย';
  if (status === 'WrittenOff') return 'ชำรุด';
  return 'ใช้งาน';
}

// ทรัพย์สินที่มีใบขายออก หรือใบตัดชำรุด ซึ่งอนุมัติแล้ว ถือว่าสิ้นสภาพการใช้งานจริง จึงซ่อนจากรายการหลัก
// คืนค่า map ของ AssetID -> 'Sold' | 'WrittenOff' (เฉพาะรายการที่สิ้นสภาพแล้ว)
// getDisposedAssetStatus_ อ่านเต็ม 4 ชีต (Sales/SaleItems/WriteOffs/WriteOffItems) ทุกครั้ง เป็นการคำนวณที่หนักที่สุด
// ในระบบและถูกเรียกแทบทุกหน้า (Dashboard, รายการทรัพย์สิน, คิวรอโอนย้าย/ขาย/ตัดชำรุด) จึงแคชผลลัพธ์ไว้สั้นๆ
// ด้วย CacheService (เหมือน getSharePointAccessToken_) แล้วล้างแคชทันทีทุกจุดที่สถานะขาย/ตัดชำรุดเปลี่ยนจริง
// (ดู invalidateDisposedAssetStatusCache_ — เรียกคู่กับ setAssetsTag_ ทุกจุดตามกติกาใน CLAUDE.md)
// เพื่อให้ยังคง "เห็นผลทันที" สำหรับการเปลี่ยนแปลงที่เกิดผ่านระบบนี้เอง มีโอกาสเห็นข้อมูลเก่าได้แค่ในกรณีที่หายากมาก
// (ระบบอื่นเขียนชีตตรงๆ นอกแอปนี้ ภายในหน้าต่างเวลาแคช)
const DISPOSED_STATUS_CACHE_KEY = 'disposedAssetStatus_v1';
const DISPOSED_STATUS_CACHE_TTL_SEC = 60;

// getDisposedAssetStatus_ และ getAssetLifecycleMeta_ อ่านชีตชุดเดียวกันเป๊ะ (Sales/SaleItems/WriteOffs/
// WriteOffItems) แค่ดึงคนละมุมจากแถวเดียวกัน — ถ้า CacheService เย็นพร้อมกันทั้งคู่ (เช่น โหลดครั้งแรกของวัน หรือ
// เลย TTL 60 วินาทีไปแล้ว ซึ่งเกิดบ่อยเพราะ getAssetListBundle_ เรียกทั้งคู่ติดกันทุกครั้งที่ Dashboard/รายการ
// ทรัพย์สินโหลด) เดิมจะอ่านซ้ำ 8 ครั้ง (4+4) ทั้งที่ข้อมูลตั้งต้นเหมือนกันทุกประการ — computeDisposalData_ รวม
// การอ่าน+คำนวณไว้จุดเดียว แล้วเก็บผลไว้ในตัวแปรต่อ "คำขอ" (เหมือน _usersRowsCache_ และล้างค่าที่ต้น doGet/doPost
// เหมือนกัน) ให้เหลืออ่านแค่ 4 ครั้งจริงตอน cache เย็น ไม่กระทบพฤติกรรม CacheService เดิมเลย (TTL/invalidate
// ทุกจุดเหมือนเดิมทุกประการ แค่กันคำนวณซ้ำภายในคำขอเดียวกัน)
let _disposalDataCache_ = null;
function resetDisposalDataCache_() {
  _disposalDataCache_ = null;
}
function computeDisposalData_() {
  if (_disposalDataCache_) return _disposalDataCache_;

  const status = {};
  const meta = { channelByAsset: {}, confirmedByAsset: {}, pendingSaleByAsset: {}, pendingWriteOffByAsset: {}, disposedAtByAsset: {} };

  const saleDocSh = getSS_().getSheetByName(SHEETS.SALES);
  const saleDocValues = saleDocSh.getDataRange().getValues();
  const saleDocIdx = indexMap_(saleDocValues.shift());
  const approvedSaleDocs = {}, pendingSaleDocs = {};
  saleDocValues.forEach(r => {
    const saleId = String(r[saleDocIdx.SaleID]);
    if (r[saleDocIdx.Status] === STATUS.APPROVED) {
      approvedSaleDocs[saleId] = {
        channel: saleDocIdx.Channel !== undefined ? String(r[saleDocIdx.Channel]) : '',
        confirmedAt: saleDocIdx.SaleConfirmedAt !== undefined ? r[saleDocIdx.SaleConfirmedAt] : '',
        approvedAt: saleDocIdx.ApprovedAt !== undefined ? r[saleDocIdx.ApprovedAt] : ''
      };
    } else if (r[saleDocIdx.Status] === STATUS.PENDING) {
      pendingSaleDocs[saleId] = true;
    }
  });
  const saleItemSh = getSS_().getSheetByName(SHEETS.SALE_ITEMS);
  const saleItemValues = saleItemSh.getDataRange().getValues();
  const saleItemIdx = indexMap_(saleItemValues.shift());
  saleItemValues.forEach(r => {
    const saleId = String(r[saleItemIdx.SaleID]);
    const assetId = String(r[saleItemIdx.AssetID]);
    const voided = saleItemIdx.Voided !== undefined && String(r[saleItemIdx.Voided]).toLowerCase() === 'true';
    if (voided) return;
    if (approvedSaleDocs[saleId]) {
      status[assetId] = 'Sold';
      meta.channelByAsset[assetId] = approvedSaleDocs[saleId].channel === 'ประมูล' ? 'ประมูล' : 'ขาย';
      if (approvedSaleDocs[saleId].confirmedAt) meta.confirmedByAsset[assetId] = true;
      meta.disposedAtByAsset[assetId] = approvedSaleDocs[saleId].confirmedAt || approvedSaleDocs[saleId].approvedAt || '';
    } else if (pendingSaleDocs[saleId]) {
      meta.pendingSaleByAsset[assetId] = true;
    }
  });

  const woDocSh = getSS_().getSheetByName(SHEETS.WRITEOFFS);
  const woDocValues = woDocSh.getDataRange().getValues();
  const woDocIdx = indexMap_(woDocValues.shift());
  const approvedWoDocs = {}, pendingWoDocs = {};
  woDocValues.forEach(r => {
    const woId = String(r[woDocIdx.WriteOffID]);
    if (r[woDocIdx.Status] === STATUS.APPROVED) approvedWoDocs[woId] = { approvedAt: woDocIdx.ApprovedAt !== undefined ? r[woDocIdx.ApprovedAt] : '' };
    else if (r[woDocIdx.Status] === STATUS.PENDING) pendingWoDocs[woId] = true;
  });
  const woItemSh = getSS_().getSheetByName(SHEETS.WRITEOFF_ITEMS);
  const woItemValues = woItemSh.getDataRange().getValues();
  const woItemIdx = indexMap_(woItemValues.shift());
  woItemValues.forEach(r => {
    const woId = String(r[woItemIdx.WriteOffID]);
    const assetId = String(r[woItemIdx.AssetID]);
    const voided = woItemIdx.Voided !== undefined && String(r[woItemIdx.Voided]).toLowerCase() === 'true';
    if (voided) return;
    // "ขายแล้ว" ต้องทับ "ตัดชำรุด" เสมอ (กติกาเดียวกับส่วน AuctionSold-override ด้านล่าง) — ลูปนี้รันหลังลูปใบขาย
    // ออกด้านบนเสมอ เดิมเขียนทับ status[assetId] แบบไม่มีเงื่อนไข ถ้าทรัพย์สินถูกตัดชำรุดไปก่อน แล้วภายหลังขายได้จริง
    // ผ่านใบขายออกปกติ (ไม่ใช่ประมูล จึงไม่มี AuctionSold ให้ override ที่ส่วนล่างช่วยแก้ให้) จะถูกลูปนี้เขียนทับกลับไป
    // เป็น WrittenOff เสมอโดยไม่สนลำดับเวลาจริงของเอกสารทั้งสองใบ (บั๊กที่พบจริง: OB-00-38-003 ขายไปแล้วแต่ Tag/
    // สถานะยังค้างเป็น "ตัดชำรุดแล้ว")
    if (approvedWoDocs[woId] && status[assetId] !== 'Sold') {
      status[assetId] = 'WrittenOff';
      meta.disposedAtByAsset[assetId] = approvedWoDocs[woId].approvedAt || '';
    } else if (pendingWoDocs[woId]) meta.pendingWriteOffByAsset[assetId] = true;
  });

  // "ขายแล้ว" ต้องทับสถานะอื่นเสมอ ไม่ว่าจะขายผ่านช่องทางไหน — ทรัพย์สินที่ตัดชำรุดไปแล้ว (WrittenOff) แล้วภายหลัง
  // ขายได้จริงผ่าน Confirm ที่หน้า Live ประมูล/ประกาศผล (adminSetAuctionSold_ ปักแค่คอลัมน์ AuctionSold ดิบตรงๆ ไม่ได้
  // สร้างใบขายออกเลย) หรือบันทึกขายนอกระบบ (สร้างใบขายออกจริง แต่ลำดับลูปข้างบนให้ WriteOff ทับ Sale เสมออยู่ดี) ต้อง
  // ถือเป็น "ขายแล้ว" ไม่ใช่ "ตัดชำรุด" ต่อไปตลอดกาล (ยืนยันกับผู้ใช้แล้วว่าต้องการแบบนี้) เช็คจากคอลัมน์ AuctionSold
  // ดิบของชีต Assets แยกต่างหากตรงนี้ เพราะเป็นสัญญาณเดียวที่ครอบคลุมทั้ง 2 ช่องทาง (adminRecordOffSystemSale_
  // ปักคอลัมน์นี้ไว้ด้วยเช่นกัน ดู getOffSystemSaleCandidates_)
  //
  // สำคัญ: ต้องปักเป็น 'Sold' แม้ status[assetId] ยังไม่เคยถูกตั้งเลยมาก่อน (ไม่ใช่แค่กรณี 'WrittenOff') เพราะ
  // adminCreateAuctionBid_ (สร้างใบประมูล) ให้ Admin พิมพ์รหัสทรัพย์สินที่จะประมูลได้เองอิสระ ไม่ได้บังคับว่าต้องเป็น
  // ทรัพย์สินที่ผ่านใบขายออก/ตัดชำรุดอนุมัติแล้วและถูกคัดเลือกส่งประมูล (SendToAuction) มาก่อนเสมอไป — ถ้าทรัพย์สิน
  // ถูกนำไปประมูลและ Admin กด Confirm ผู้ชนะ (ขายจบจริง) โดยไม่เคยผ่านใบขาย/ตัดชำรุดมาก่อนเลย เดิมจะไม่มีการตั้ง
  // status[assetId] เลย (ไม่ใช่ 'WrittenOff') ทำให้เงื่อนไขเดิมไม่ทำงาน หน้ารายการทรัพย์สินจึงยังค้างแสดง "ใช้งานปกติ"
  // ทั้งที่ประกาศผลว่าขายแล้วจริง (บั๊กที่พบจริง: GA-LB-54-020)
  // ต้องปัก meta.channelByAsset เป็น 'ประมูล' ด้วยในกรณีนี้ (ไม่ใช่แค่ status) เพราะ assetLifecycleBucket (index.html)
  // ใช้ a.SaleChannel แยกสาขา "ขายผ่านประมูล" ออกจาก "ขายตรง" — ถ้าไม่ปักให้ จะไม่มีจุดไหนเคยตั้งค่านี้ไว้เลยสำหรับ
  // ทรัพย์สินที่ไม่เคยมีใบขายออกจริง (channelByAsset ปกติมาจากการไล่ SaleItems ของใบขายออกที่อนุมัติแล้วเท่านั้น)
  // ทำให้ตกไปอยู่สาขา "ขายตรงยังไม่ยืนยัน" (AwaitingSale) แทนที่จะเป็น "ขายแล้ว" ทั้งที่ AuctionSold=true จริง
  // (บั๊กที่พบจริง: CA-00-56-030 ค้างแสดง "รอขาย" ที่หน้ารายการทรัพย์สิน ทั้งที่ขายผ่านประมูลและ Confirm แล้ว)
  const assetsSh = getSS_().getSheetByName(SHEETS.ASSETS);
  const assetsValues = assetsSh.getDataRange().getValues();
  const assetsIdx = indexMap_(assetsValues.shift());
  if (assetsIdx.AuctionSold !== undefined) {
    assetsValues.forEach(r => {
      const assetId = String(r[assetsIdx.AssetID]);
      if (String(r[assetsIdx.AuctionSold]).toLowerCase() === 'true') {
        status[assetId] = 'Sold';
        meta.channelByAsset[assetId] = 'ประมูล';
        if (assetsIdx.AuctionSoldAt !== undefined && r[assetsIdx.AuctionSoldAt]) meta.disposedAtByAsset[assetId] = r[assetsIdx.AuctionSoldAt];
      }
    });
  }

  _disposalDataCache_ = { status: status, meta: meta };
  return _disposalDataCache_;
}

function getDisposedAssetStatus_() {
  let cache;
  try {
    cache = CacheService.getScriptCache();
    const cached = cache.get(DISPOSED_STATUS_CACHE_KEY);
    if (cached) return JSON.parse(cached);
  } catch (err) { /* แคชใช้ไม่ได้ก็ยังคำนวณสดต่อได้ปกติ */ }

  const status = computeDisposalData_().status;

  try {
    if (cache) cache.put(DISPOSED_STATUS_CACHE_KEY, JSON.stringify(status), DISPOSED_STATUS_CACHE_TTL_SEC);
  } catch (err) { /* ข้อมูลใหญ่เกิน 100KB หรือแคชใช้ไม่ได้ — ไม่กระทบผลลัพธ์ที่คืนกลับ */ }

  return status;
}

function invalidateDisposedAssetStatusCache_() {
  // ล้าง _disposalDataCache_ (ตัวแปรต่อคำขอ) ด้วยเสมอ ไม่ใช่แค่ CacheService — กันกรณีคำขอเดียวกันมีการแก้ไข
  // ใบขาย/ใบตัดชำรุดแล้วอ่านสถานะซ้ำทีหลังในคำขอเดียวกัน (เช่น decideSale_/decideWriteOff_/adminRestoreAsset_)
  // ถ้าไม่ล้างตัวนี้ด้วย จะยังเห็นข้อมูลเก่าที่แคชไว้ก่อนแก้ไข ทั้งที่ CacheService ถูกล้างไปแล้วก็ตาม
  resetDisposalDataCache_();
  try {
    const cache = CacheService.getScriptCache();
    cache.remove(DISPOSED_STATUS_CACHE_KEY);
    cache.remove(SALE_AUCTION_CHANNEL_CACHE_KEY);
    cache.remove(ASSET_LIFECYCLE_META_CACHE_KEY);
    cache.remove(AUCTION_SOLD_IDS_CACHE_KEY);
  } catch (err) { /* ไม่มีผลถ้าแคชใช้ไม่ได้ */ }
}

// คืนค่า map ของ AssetID -> true เฉพาะทรัพย์สินที่ขายออก (Sales) อนุมัติแล้ว และเลือกช่องทาง 'ประมูล' ตอนสร้างใบขายออก
// (ทรัพย์สินขายออกช่องทาง 'ขาย' ปกติจะไม่อยู่ใน map นี้ — ถือว่าขายตรง ไม่ต้องส่งประมูล)
// ใช้ประกอบกับ getDisposedAssetStatus_ ในหน้าคัดเลือกประมูล/หน้าประมูลสาธารณะ แคชคู่กันและล้างพร้อมกันเสมอ
const SALE_AUCTION_CHANNEL_CACHE_KEY = 'saleAuctionChannelMap_v1';

function getSaleAuctionChannelMap_() {
  let cache;
  try {
    cache = CacheService.getScriptCache();
    const cached = cache.get(SALE_AUCTION_CHANNEL_CACHE_KEY);
    if (cached) return JSON.parse(cached);
  } catch (err) { /* แคชใช้ไม่ได้ก็ยังคำนวณสดต่อได้ปกติ */ }

  const map = {};
  const docSh = getSS_().getSheetByName(SHEETS.SALES);
  const docValues = docSh.getDataRange().getValues();
  const docIdx = indexMap_(docValues.shift());
  const auctionSaleIds = {};
  if (docIdx.Channel !== undefined) {
    docValues.forEach(r => {
      if (r[docIdx.Status] === STATUS.APPROVED && String(r[docIdx.Channel]) === 'ประมูล') {
        auctionSaleIds[String(r[docIdx.SaleID])] = true;
      }
    });
  }

  const itemSh = getSS_().getSheetByName(SHEETS.SALE_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemIdx = indexMap_(itemValues.shift());
  itemValues.forEach(r => {
    // ต้องเช็ค Voided ของรายการนี้ด้วย ไม่ใช่แค่ว่าใบทั้งใบยังอนุมัติอยู่ — ตั้งแต่เพิ่ม
    // adminVoidSalePendingItems_/adminMoveSaleToDirect_ (ตัดเฉพาะบางรายการออกจากใบ ไม่ยกเลิกทั้งใบ) ใบเดียวกันอาจ
    // เหลือรายการอื่นที่ยัง Approved จริงปนอยู่กับรายการที่ถูกตัด (Voided) ไปแล้วแล้วย้ายไปขายช่องทาง "ขาย" ใหม่ —
    // ถ้าไม่เช็ค Voided ตรงนี้ด้วย รายการที่ถูกตัดออกไปแล้วจะยังถูกนับว่าเป็นช่องทาง "ประมูล" ค้างอยู่ ทำให้ค้างแสดงผิด
    // ที่หน้า "คัดเลือกรายการประมูล" ทั้งที่ย้ายไปขายตรงสำเร็จแล้วจริง (กดส่งกลับไปรอขายซ้ำแล้วจะเจอ error "ไม่พบใบขาย
    // ออกช่องทางประมูล..." เพราะรายการจริงไม่มีอยู่แล้ว)
    const voided = itemIdx.Voided !== undefined && String(r[itemIdx.Voided]).toLowerCase() === 'true';
    if (voided) return;
    if (auctionSaleIds[String(r[itemIdx.SaleID])]) map[String(r[itemIdx.AssetID])] = true;
  });

  try {
    if (cache) cache.put(SALE_AUCTION_CHANNEL_CACHE_KEY, JSON.stringify(map), DISPOSED_STATUS_CACHE_TTL_SEC);
  } catch (err) { /* ข้อมูลใหญ่เกิน 100KB หรือแคชใช้ไม่ได้ — ไม่กระทบผลลัพธ์ที่คืนกลับ */ }

  return map;
}

// คืนค่า map ของ AssetID -> true เฉพาะทรัพย์สินที่ Admin ทำเครื่องหมาย "ขายแล้ว" จากหน้าประมูล (คอลัมน์ AuctionSold
// ในชีต Assets — เขียนจาก adminSetAuctionSold_/clearAuctionSelection_ เท่านั้น) แคชสั้นๆ เพราะ getWriteOffs_ เรียก
// ทุกครั้งที่เปิดหน้า "รายการตัดชำรุด" (เพื่อโชว์ป้าย "ขายแล้ว") — ถ้าไม่แคชจะอ่านทั้งชีต Assets สดทุกครั้งที่เปิดหน้า
// ซึ่งเป็นชีตที่ใหญ่ที่สุดในระบบ ทำให้หน้านี้ช้าลงมากโดยไม่จำเป็น
const AUCTION_SOLD_IDS_CACHE_KEY = 'auctionSoldAssetIds_v1';
function getAuctionSoldAssetIdMap_() {
  let cache;
  try {
    cache = CacheService.getScriptCache();
    const cached = cache.get(AUCTION_SOLD_IDS_CACHE_KEY);
    if (cached) return JSON.parse(cached);
  } catch (err) { /* แคชใช้ไม่ได้ก็ยังคำนวณสดต่อได้ปกติ */ }

  const map = {};
  getAssetsRaw_().forEach(a => { if (String(a.AuctionSold).toLowerCase() === 'true') map[String(a.AssetID)] = true; });

  try {
    if (cache) cache.put(AUCTION_SOLD_IDS_CACHE_KEY, JSON.stringify(map), DISPOSED_STATUS_CACHE_TTL_SEC);
  } catch (err) { /* ข้อมูลใหญ่เกิน 100KB หรือแคชใช้ไม่ได้ — ไม่กระทบผลลัพธ์ที่คืนกลับ */ }

  return map;
}

// ข้อมูลเสริมระดับทรัพย์สิน ใช้ประกอบสถานะละเอียดที่ Dashboard/รายการทรัพย์สินแสดง (รอขาย/รอตัดชำรุด/รอประมูล/ขายแล้ว ฯลฯ)
// เกินเลย Active/Sold/WrittenOff ธรรมดา — ไม่กระทบ AssetStatus จริงที่ใช้ในตรรกะอื่น เป็นแค่ข้อมูลเสริมสำหรับแสดงผล
// แคชคู่กับ getDisposedAssetStatus_/getSaleAuctionChannelMap_ (ล้างพร้อมกันใน invalidateDisposedAssetStatusCache_)
const ASSET_LIFECYCLE_META_CACHE_KEY = 'assetLifecycleMeta_v1';

function getAssetLifecycleMeta_() {
  let cache;
  try {
    cache = CacheService.getScriptCache();
    const cached = cache.get(ASSET_LIFECYCLE_META_CACHE_KEY);
    if (cached) return JSON.parse(cached);
  } catch (err) { /* แคชใช้ไม่ได้ก็ยังคำนวณสดต่อได้ปกติ */ }

  const meta = computeDisposalData_().meta;

  try {
    if (cache) cache.put(ASSET_LIFECYCLE_META_CACHE_KEY, JSON.stringify(meta), DISPOSED_STATUS_CACHE_TTL_SEC);
  } catch (err) { /* ข้อมูลใหญ่เกิน 100KB หรือแคชใช้ไม่ได้ — ไม่กระทบผลลัพธ์ที่คืนกลับ */ }

  return meta;
}

// เลขที่ออกและวันที่ของใบขาย/ใบตัดชำรุดที่อนุมัติแล้วซึ่งทำให้ทรัพย์สินแต่ละชิ้นสิ้นสภาพ
// (RunningNo/CreatedAt ของเอกสาร) — ใช้แสดงในหน้า "คัดเลือกรายการประมูล" เท่านั้น ไม่แคช เพราะเรียกไม่บ่อย
function getDisposalDocMetaMap_() {
  const meta = {};
  markDisposalMetaFromDocs_(meta, SHEETS.SALES, SHEETS.SALE_ITEMS, 'SaleID');
  markDisposalMetaFromDocs_(meta, SHEETS.WRITEOFFS, SHEETS.WRITEOFF_ITEMS, 'WriteOffID');
  return meta;
}

function markDisposalMetaFromDocs_(meta, docSheetName, itemSheetName, docIdField) {
  const docSh = getSS_().getSheetByName(docSheetName);
  const docValues = docSh.getDataRange().getValues();
  const docHeaders = docValues.shift();
  const docIdx = indexMap_(docHeaders);
  const approvedDocs = {};
  docValues.forEach(r => {
    if (r[docIdx.Status] === STATUS.APPROVED) {
      approvedDocs[String(r[docIdx[docIdField]])] = { RunningNo: r[docIdx.RunningNo], CreatedAt: r[docIdx.CreatedAt] };
    }
  });

  const itemSh = getSS_().getSheetByName(itemSheetName);
  const itemValues = itemSh.getDataRange().getValues();
  const itemHeaders = itemValues.shift();
  const itemIdx = indexMap_(itemHeaders);
  itemValues.forEach(r => {
    const voided = itemIdx.Voided !== undefined && String(r[itemIdx.Voided]).toLowerCase() === 'true';
    const doc = approvedDocs[String(r[itemIdx[docIdField]])];
    if (doc && !voided) meta[String(r[itemIdx.AssetID])] = doc;
  });
}

// ============================================================
// ADMIN — แก้ไขข้อมูลทรัพย์สินหลัก (ชีต Assets ที่ทีมบัญชี upload เข้ามา)
// ============================================================
// อ่านชีต Users ครั้งเดียวต่อ 1 คำขอ (request) แล้วเก็บไว้ในตัวแปรนี้ — เพราะ checkAdminPassword_/
// isValidUserPassword_ ถูกเรียกบ่อยมาก (43+ จุดทั่วไฟล์) และบางจุด เช่น getSettingsBundle_ เรียกฟังก์ชันย่อยหลาย
// ตัวในคำขอเดียว แต่ละตัวเช็ครหัสผ่านเอง ถ้าไม่แคชไว้จะอ่านทั้งชีต Users ซ้ำหลายรอบโดยไม่จำเป็นในคำขอเดียวกัน
// ตัวแปรนี้ถูกล้างค่าทิ้งที่ต้น doGet/doPost ทุกครั้ง (ดู resetUsersRowsCache_) เพื่อไม่ให้ข้อมูลเก่าข้ามคำขอ
// ค้างอยู่ แม้ Apps Script จะ reuse execution context เดิมของคอนเทนเนอร์ที่ "อุ่น" อยู่ก็ตาม — จึงไม่มีความเสี่ยง
// เรื่องรหัสผ่าน/สิทธิ์เก่าค้าง ต่างจาก CacheService ที่มี TTL ข้ามคำขอจริง
let _usersRowsCache_ = null;
function resetUsersRowsCache_() {
  _usersRowsCache_ = null;
}
function getUsersRowsCached_() {
  if (!_usersRowsCache_) {
    const sh = getSS_().getSheetByName(SHEETS.USERS);
    const values = sh.getDataRange().getValues();
    _usersRowsCache_ = { sh: sh, values: values, idx: indexMap_(values[0]) };
  }
  return _usersRowsCache_;
}

// รหัสผ่าน admin ต้องตรงกับผู้ใช้ที่มีสิทธิ์ admin ในชีต Users เท่านั้น (ไม่มีรหัสผ่านกลางสำรองอีกต่อไป)
function checkAdminPassword_(pw) {
  const p = String(pw || '');
  if (!p) return false;
  const { values, idx } = getUsersRowsCached_();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.Password]) === p && String(values[i][idx.Role]) === 'admin') return true;
  }
  return false;
}

// เช็คว่ารหัสผ่านนี้เป็นของผู้ใช้ที่มีอยู่จริงในระบบหรือไม่ (ทุก role) — ใช้แยก "ล็อกอินอยู่จริง" ออกจากผู้เข้าชม
// สาธารณะที่ไม่ได้ล็อกอิน สำหรับ action ที่เปิดให้สาธารณะดูได้แบบมีเงื่อนไข (เช่น getAuctionListing เมื่อปิดสวิตช์
// "หน้าประมูลขายแบบสาธารณะ" ไว้ พนักงานที่ล็อกอินอยู่ยังต้องเข้าดูได้ตามปกติ ไม่ใช่แค่ Admin)
function isValidUserPassword_(pw) {
  const p = String(pw || '');
  if (!p) return false;
  const { values, idx } = getUsersRowsCached_();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.Password]) === p) return true;
  }
  return false;
}

// บทบาทผู้ใช้: 'admin' (สิทธิ์เต็ม), 'executive' (ผู้บริหาร — ดูข้อมูลทุกหน่วยงานได้เหมือน admin แต่แก้ไข/สร้าง/อนุมัติไม่ได้),
// 'user' (ค่าเริ่มต้น — เห็น/แก้ไขได้เฉพาะหน่วยงานที่ได้รับมอบหมาย)
function normalizeRole_(raw) {
  const r = String(raw || '').trim().toLowerCase();
  if (r === 'admin') return 'admin';
  if (r === 'executive') return 'executive';
  return 'user';
}

// เข้าสู่ระบบด้วยชื่อผู้ใช้ + รหัสผ่านที่ Admin ตั้งไว้ในชีต Users เท่านั้น
// จำกัด 1 ผู้ใช้ต่อ 1 อุปกรณ์ — ดู checkSingleDeviceLogin_/heartbeat_ ด้านล่าง: ใช้ CacheService key เดียวกับที่
// heartbeat_ ใช้ปักหมุด "ออนไลน์" อยู่แล้ว (ONLINE_USER_CACHE_PREFIX) เก็บ deviceId ของอุปกรณ์ที่ถืออยู่แทนค่า '1'
function login_(body) {
  const username = String(body.username || '').trim();
  const password = String(body.password || '');
  const deviceId = String(body.deviceId || '').trim();
  if (!username || !password) return { ok: false, error: 'กรุณากรอกชื่อผู้ใช้และรหัสผ่าน' };

  const { values, idx } = getUsersRowsCached_();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.Username]) === username && String(values[i][idx.Password]) === password) {
      const role = normalizeRole_(values[i][idx.Role]);
      const deviceCheck = claimSingleDeviceSlot_(username, deviceId);
      if (!deviceCheck.ok) {
        logActivity_('', 'LOGIN_BLOCKED_DEVICE', username, 'ปฏิเสธเข้าสู่ระบบซ้ำ มีอุปกรณ์อื่นใช้งานบัญชีนี้อยู่');
        return deviceCheck;
      }
      logActivity_('', 'LOGIN', username, 'เข้าสู่ระบบสำเร็จ (' + role + ')');
      return { ok: true, data: {
        username,
        role,
        departments: parseDepartments_(values[i][idx.Departments]),
        canViewPrices: role === 'admin' || role === 'executive' || String(values[i][idx.CanViewPrices]).toLowerCase() === 'true',
        canExportAuction: role === 'admin' || (idx.CanExportAuction !== undefined && String(values[i][idx.CanExportAuction]).toLowerCase() === 'true'),
        disabledCategories: parseDepartments_(idx.DisabledCategories !== undefined ? values[i][idx.DisabledCategories] : '')
      } };
    }
  }
  // บันทึกเฉพาะชื่อผู้ใช้ที่พยายาม ไม่บันทึกรหัสผ่านที่กรอกผิด
  logActivity_('', 'LOGIN_FAILED', username, 'เข้าสู่ระบบไม่สำเร็จ (ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง)');
  return { ok: false, error: 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง' };
}

// ออกจากระบบ — ปล่อย slot อุปกรณ์ (ดู claimSingleDeviceSlot_) ทันทีแทนที่จะรอให้หมดอายุเอง (2 นาที) เพื่อให้ผู้ใช้ที่
// ตั้งใจกด "ออกจากระบบ" แล้วไปล็อกอินที่อุปกรณ์อื่นทันทีทำได้เลยโดยไม่ต้องรอ ไม่ใช่ critical operation จึงไม่ error
// ทั้งก้อนถ้าแคชใช้ไม่ได้ — แค่ไม่ได้ปล่อย slot ให้ ผู้ใช้ก็ยัง login อุปกรณ์เดิมได้ตามปกติอยู่ดี
function logout_(body) {
  const user = getRequestingUser_(body.password);
  if (user) {
    try { CacheService.getScriptCache().remove(ONLINE_USER_CACHE_PREFIX + user.username); } catch (err) { /* ไม่ critical */ }
    logActivity_('', 'LOGOUT', user.username, 'ออกจากระบบ');
  }
  return { ok: true };
}

function parseDepartments_(v) {
  return String(v || '').split(',').map(s => s.trim()).filter(Boolean);
}

// Export PDF ทั่วไป คู่กับปุ่ม "⬇ Export Excel" ที่มีอยู่แล้วในหลายหน้า (รายการขายออก/ตัดชำรุด/โอนย้าย/ประวัติการใช้งาน/
// ใบประมูล/ประกาศผล/ข้อมูลรวม/ทรัพย์สินที่ขายแล้ว ฯลฯ) — ใช้โครงสร้างเดียวกับ exportAuctionListingPdf_/htmlToPdfBlob_
// แต่รับ headers/rows เป็น array ทั่วไปจาก frontend แทนที่จะเขียนฟังก์ชันเฉพาะทุกหน้า เพราะแต่ละหน้ามีแค่คอลัมน์ต่างกัน
// ไม่มีหน้าไหนต้องการโครงสร้างพิเศษเกินตาราง + รูปภาพ (ถ้ามี) — body.sections: array ของ {title, headers, rows,
// imageCol} พิมพ์ต่อกันเป็นหลายตารางในไฟล์เดียว (เทียบเท่าหลาย sheet ของ Excel) imageCol: index ของคอลัมน์ในแต่ละแถว
// ที่เป็น URL รูปภาพ (ไม่ระบุ = ไม่มีคอลัมน์รูปในตารางนั้น) — ค่าทุกคอลัมน์ต้องเตรียมพร้อมแสดงผลแล้วจาก frontend
// (เช่นผ่าน fmtMoney/fmtDate มาแล้ว) เพราะฝั่งนี้ไม่ query ข้อมูลใหม่ แค่แปลง HTML ที่ได้รับมาเป็น PDF เท่านั้น
function exportGenericListPdf_(body) {
  const user = getRequestingUser_(body.password);
  if (!user) return { ok: false, error: 'กรุณาเข้าสู่ระบบก่อนใช้งาน' };
  const title = String(body.title || 'รายการ').trim() || 'รายการ';
  const sections = Array.isArray(body.sections) && body.sections.length
    ? body.sections
    : [{ title: '', headers: body.headers, rows: body.rows, imageCol: body.imageCol }];

  let totalRows = 0;
  const sectionsHtml = sections.map(sec => {
    const headers = Array.isArray(sec.headers) ? sec.headers : [];
    const rows = Array.isArray(sec.rows) ? sec.rows : [];
    const imageCol = Number.isInteger(sec.imageCol) ? sec.imageCol : -1;
    if (!headers.length || !rows.length) return '';
    totalRows += rows.length;
    const headHtml = '<tr>' + headers.map(h => '<th>' + escapeHtml_(String(h)) + '</th>').join('') + '</tr>';
    const rowsHtml = rows.map(r => '<tr>' + r.map((cell, i) => {
      if (i === imageCol) {
        return '<td>' + (cell ? '<img src="' + escapeHtml_(String(cell)) + '" width="50" style="border-radius:4px;object-fit:cover;">' : '-') + '</td>';
      }
      return '<td class="left">' + escapeHtml_(cell == null || cell === '' ? '-' : String(cell)) + '</td>';
    }).join('') + '</tr>').join('');
    return (sec.title ? '<div class="doc-title" style="margin-top:14px;">' + escapeHtml_(String(sec.title)) + ' (' + rows.length + ' รายการ)</div>' : '') +
      '<table class="doc-table">' + headHtml + rowsHtml + '</table>';
  }).join('');

  if (!totalRows) return { ok: false, error: 'ไม่มีข้อมูลให้ export' };

  const landscapeStyle = body.landscape ? '<style>@page{size:A4 landscape;}</style>' : '';
  const html = '<html><head><meta charset="UTF-8">' + pdfDocStyle_() + landscapeStyle + '</head><body>' +
    '<div class="doc-header">' + escapeHtml_(title) + '</div>' +
    sectionsHtml +
    '</body></html>';

  try {
    const blob = htmlToPdfBlob_(html, title);
    return { ok: true, data: { base64: Utilities.base64Encode(blob.getBytes()), fileName: title + '.pdf' } };
  } catch (err) {
    return { ok: false, error: 'สร้าง PDF ไม่สำเร็จ: ' + err + ' — ตรวจสอบว่าเปิดใช้งาน Advanced Service "Drive API" แล้วหรือยัง' };
  }
}

// Export หน้า "ประมูลขาย" (รายการประมูล) เป็น PDF พร้อมรูปภาพจริง — ต่างจากปุ่ม "⬇ Export Excel" เดิมที่ export
// ฝั่ง client ล้วนๆ (ไม่เรียก backend เลย) เพราะไลบรารี Excel ที่ใช้ (SheetJS รุ่นฟรี) ไม่รองรับฝังรูปภาพจริงลงไฟล์
// .xlsx ได้ คอลัมน์รูปจึงเป็นแค่ลิงก์ข้อความ ส่วน PDF นี้ใช้ htmlToPdfBlob_ ตัวเดียวกับที่ export เอกสารขึ้น SharePoint
// (แปลง HTML ผ่าน Google Docs) จึงฝังรูปจริงได้ — รับ items ที่ frontend กรอง/ค้นหาไว้แล้วจาก body.items ตรงๆ แทนที่
// จะ query ใหม่ฝั่งนี้ เพื่อให้ตรงกับสิ่งที่ผู้ใช้เห็นอยู่บนหน้าจอขณะกด export เป๊ะๆ (เหมือนพฤติกรรม Export Excel เดิม)
function exportAuctionListingPdf_(body) {
  const user = getRequestingUser_(body.password);
  if (!user) return { ok: false, error: 'กรุณาเข้าสู่ระบบก่อนใช้งาน' };
  if (user.role !== 'admin' && !user.canExportAuction) return { ok: false, error: 'ไม่มีสิทธิ์ export หน้านี้' };
  const items = Array.isArray(body.items) ? body.items : [];
  if (!items.length) return { ok: false, error: 'ไม่มีข้อมูลให้ export' };
  const showBookValue = !!body.showBookValue;

  const rowsHtml = items.map(it => {
    const refPrice = it.ReferencePrice !== '' && it.ReferencePrice != null ? fmtMoneyServer_(it.ReferencePrice) : '-';
    return '<tr>' +
      '<td>' + (it.DisplayImage ? '<img src="' + escapeHtml_(String(it.DisplayImage)) + '" width="50" style="border-radius:4px;object-fit:cover;">' : '-') + '</td>' +
      '<td class="left"><b>' + escapeHtml_(String(it.AssetID || '')) + '</b></td>' +
      '<td class="left">' + escapeHtml_(String(it.AssetName || '')) + '</td>' +
      '<td class="left">' + escapeHtml_(String(it.Department || '')) + '</td>' +
      '<td class="left">' + escapeHtml_(String(it.Custodian || '')) + '</td>' +
      '<td class="left">' + escapeHtml_(String(it.Location || '')) + '</td>' +
      '<td>' + escapeHtml_(String(it.Status || '')) + '</td>' +
      '<td class="money">' + refPrice + '</td>' +
      (showBookValue ? '<td class="money">' + fmtMoneyServer_(it.BookValue || 0) + '</td>' : '') +
      '</tr>';
  }).join('');

  const html = '<html><head><meta charset="UTF-8">' + pdfDocStyle_() + '</head><body>' +
    '<div class="doc-header">รายการประมูลขาย</div>' +
    '<div class="doc-title">รวม ' + items.length + ' รายการ</div>' +
    '<table class="doc-table"><tr><th>รูป</th><th>รหัส</th><th>ชื่อทรัพย์สิน</th><th>หน่วยงาน</th><th>ผู้ดูแล</th><th>สถานที่</th><th>ประเภท</th><th>ราคากลาง</th>' +
    (showBookValue ? '<th>มูลค่าตามบัญชี</th>' : '') + '</tr>' +
    rowsHtml +
    '</table></body></html>';

  try {
    const blob = htmlToPdfBlob_(html, 'ประมูลขาย');
    return { ok: true, data: { base64: Utilities.base64Encode(blob.getBytes()), fileName: 'ประมูลขาย.pdf' } };
  } catch (err) {
    return { ok: false, error: 'สร้าง PDF ไม่สำเร็จ: ' + err + ' — ตรวจสอบว่าเปิดใช้งาน Advanced Service "Drive API" แล้วหรือยัง' };
  }
}

// ตรวจว่า user (เฉพาะ role='user' — Admin/ผู้บริหารไม่ถูกจำกัดเลย) ถูก Admin ปิดการใช้งาน "ทั้งหมวด"
// โอนย้าย/ขายออก/ตัดชำรุดไว้หรือไม่ (เก็บใน Users.DisabledCategories คั่นด้วยคอมมา ค่าที่ใช้ตรงกับ
// QUEUE_PURPOSES: 'Transfer'/'Sale'/'WriteOff') ใช้คุม "บันทึกเอกสาร" เท่านั้น (createTransfer_/
// createSale_/createWriteOff_) เพราะเป็นจุดเดียวในหมวดนี้ที่ระบบรู้ตัวผู้เรียกจริง (เช็ครหัสผ่านอยู่
// แล้ว) ส่วนการดูรายการ/เพิ่มลบคิวของหมวดนี้ไม่มีการเช็ครหัสผ่านมาตั้งแต่เดิม จึงบล็อกที่ backend ไม่ได้
// เต็มรูปแบบ — ฝั่ง frontend ซ่อนเมนู/ปุ่มที่เกี่ยวข้องไว้แทนเพื่อกันการใช้งานปกติ
function checkCategoryEnabled_(user, category, categoryLabel) {
  if (user && user.role === 'user' && (user.disabledCategories || []).indexOf(category) !== -1) {
    return { ok: false, error: 'บัญชีผู้ใช้นี้ถูกปิดการใช้งานหมวด' + categoryLabel + ' กรุณาติดต่อ Admin' };
  }
  return null;
}

// ค้นหาผู้ใช้จากรหัสผ่านที่ส่งมา (ไม่ต้องรู้ username ล่วงหน้า) เพื่อตรวจสอบสิทธิ์ role/หน่วยงานที่แก้ไขได้
function getRequestingUser_(pw) {
  const p = String(pw || '');
  if (!p) return null;
  const { values, idx } = getUsersRowsCached_();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.Password]) === p) {
      const role = normalizeRole_(values[i][idx.Role]);
      return {
        username: values[i][idx.Username],
        role,
        departments: parseDepartments_(values[i][idx.Departments]),
        canViewPrices: role === 'admin' || role === 'executive' || String(values[i][idx.CanViewPrices]).toLowerCase() === 'true',
        canExportAuction: role === 'admin' || (idx.CanExportAuction !== undefined && String(values[i][idx.CanExportAuction]).toLowerCase() === 'true'),
        disabledCategories: parseDepartments_(idx.DisabledCategories !== undefined ? values[i][idx.DisabledCategories] : '')
      };
    }
  }
  return null;
}

// ============================================================
// HEARTBEAT / ผู้ใช้งานออนไลน์ — Frontend ยิง action 'heartbeat' เป็นระยะขณะเปิดแอปค้างไว้
// (ดู startHeartbeat ใน index.html) เพื่อปักหมุดผู้ใช้เป็น "ออนไลน์" ชั่วคราวใน CacheService
// (หมดอายุเองถ้าหยุดส่ง — ไม่ต้องมีขั้นตอน "logout เพื่อล้างสถานะ" แยกต่างหาก)
// ============================================================
const ONLINE_USER_CACHE_PREFIX = 'online_';
const ONLINE_USER_CACHE_TTL_SEC = 120; // ถือว่า "ออนไลน์" ถ้ามี heartbeat ภายใน 2 นาทีล่าสุด

// จำกัด 1 ผู้ใช้ (username) ต่อ 1 อุปกรณ์ในเวลาเดียวกัน — ใช้ค่าเดียวกับหมุด "ออนไลน์" ของ heartbeat_ (ประหยัดไม่ต้อง
// เก็บคีย์แยก): เดิมค่าที่ put ไว้คือ '1' เฉยๆ ตอนนี้เปลี่ยนเป็น deviceId ของอุปกรณ์ที่ถือ slot อยู่แทน
// - ยังไม่มีใครถือ slot อยู่ (ไม่มีหมุด/หมดอายุไปแล้วเพราะไม่ส่ง heartbeat เกิน 2 นาที) → อนุญาต claim ได้เสมอ
// - อุปกรณ์เดิม (deviceId ตรงกัน) login ซ้ำ เช่น รีเฟรชหน้า/ปิดเปิดเบราว์เซอร์ใหม่ → อนุญาตตามปกติ
// - อุปกรณ์อื่นที่ยังออนไลน์อยู่ถือ slot ไว้ → ปฏิเสธ ไม่เตะผู้ใช้เดิมออก (ตามที่ผู้ใช้ต้องการ "แจ้งเตือนว่ามีคนใช้งานอยู่")
// - ไม่ได้ส่ง deviceId มาเลย (ไคลเอนต์เก่า/เบราว์เซอร์ที่บล็อก localStorage) → ยังอนุญาตให้เข้าได้ตามเดิม ไม่บังคับ
//   ฟีเจอร์นี้กับไคลเอนต์ที่ไม่รองรับ เพื่อไม่ให้ login ใช้งานไม่ได้เลยในกรณีนั้น
function claimSingleDeviceSlot_(username, deviceId) {
  try {
    const cache = CacheService.getScriptCache();
    const activeDevice = cache.get(ONLINE_USER_CACHE_PREFIX + username);
    if (deviceId && activeDevice && activeDevice !== deviceId) {
      return { ok: false, error: 'บัญชีนี้กำลังถูกใช้งานอยู่ที่อุปกรณ์อื่น กรุณาออกจากระบบที่อุปกรณ์เดิมก่อน' };
    }
    cache.put(ONLINE_USER_CACHE_PREFIX + username, deviceId || '1', ONLINE_USER_CACHE_TTL_SEC);
  } catch (err) { /* แคชใช้ไม่ได้ก็ยังให้ล็อกอินได้ตามปกติ ไม่ critical ต่อการเข้าสู่ระบบ */ }
  return { ok: true };
}

function heartbeat_(body) {
  const user = getRequestingUser_(body.password);
  if (!user) return { ok: false, error: 'รหัสผ่านไม่ถูกต้อง กรุณาเข้าสู่ระบบใหม่' };
  const deviceId = String(body.deviceId || '').trim();
  try {
    const cache = CacheService.getScriptCache();
    const activeDevice = cache.get(ONLINE_USER_CACHE_PREFIX + user.username);
    // มีอุปกรณ์อื่นเข้ามาแย่ง slot ไปแล้ว (เช่น อุปกรณ์นี้หยุดส่ง heartbeat นานเกิน 2 นาทีจนอุปกรณ์อื่น login แทนได้)
    // แจ้งให้ frontend บังคับออกจากระบบของอุปกรณ์นี้แทนที่จะยิง heartbeat ทับ slot คืนไปเรื่อยๆ
    if (deviceId && activeDevice && activeDevice !== deviceId) {
      return { ok: false, deviceTakenOver: true, error: 'บัญชีนี้ถูกใช้งานที่อุปกรณ์อื่นแล้ว' };
    }
    cache.put(ONLINE_USER_CACHE_PREFIX + user.username, deviceId || '1', ONLINE_USER_CACHE_TTL_SEC);
  } catch (err) { /* ปักหมุดออนไลน์ไม่สำเร็จก็ไม่ critical ต่อการใช้งานจริง */ }
  return { ok: true };
}

// Admin ดูรายชื่อผู้ใช้ที่ออนไลน์อยู่ตอนนี้ — เทียบรายชื่อผู้ใช้ทั้งหมดในชีต Users กับหมุดที่ยังไม่หมดอายุใน CacheService
function adminGetOnlineUsers_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const { values, idx } = getUsersRowsCached_();
  const usernames = [];
  for (let i = 1; i < values.length; i++) {
    const u = String(values[i][idx.Username] || '').trim();
    if (u) usernames.push(u);
  }

  let online = [];
  try {
    const cache = CacheService.getScriptCache();
    const keys = usernames.map(u => ONLINE_USER_CACHE_PREFIX + u);
    const found = keys.length ? cache.getAll(keys) : {};
    online = usernames.filter(u => found[ONLINE_USER_CACHE_PREFIX + u] !== undefined);
  } catch (err) { /* แคชใช้ไม่ได้ก็ถือว่าไม่มีข้อมูลออนไลน์ ไม่ error ทั้งหน้า */ }

  return { ok: true, data: { online } };
}

// Admin แก้ไข/เพิ่ม/ลบได้ทุกหน่วยงาน ส่วน User แก้ไขได้เฉพาะหน่วยงานที่ Admin กำหนดสิทธิ์ให้เท่านั้น
function canManageDept_(user, dept) {
  if (!user) return false;
  if (user.role === 'admin') return true;
  return user.departments.indexOf(String(dept || '').trim()) !== -1;
}

function getUsers_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  // ใช้ slice(1) แทน shift() เพราะ values ตอนนี้มาจากแคชที่ใช้ร่วมกับฟังก์ชันอื่นในคำขอเดียวกัน (getUsersRowsCached_)
  // shift() จะไปตัดแถวหัวตารางออกจาก array ต้นฉบับที่แชร์กันอยู่จริง ทำให้ฟังก์ชันอื่นที่เรียกทีหลังในคำขอเดียวกันพัง
  const { values, idx } = getUsersRowsCached_();
  const users = values.slice(1).filter(r => r[idx.Username]).map(r => ({
    Username: r[idx.Username],
    Role: r[idx.Role],
    Departments: parseDepartments_(r[idx.Departments]),
    CanViewPrices: String(r[idx.CanViewPrices]).toLowerCase() === 'true',
    CanExportAuction: idx.CanExportAuction !== undefined && String(r[idx.CanExportAuction]).toLowerCase() === 'true',
    DisabledCategories: parseDepartments_(idx.DisabledCategories !== undefined ? r[idx.DisabledCategories] : ''),
    CreatedAt: r[idx.CreatedAt] instanceof Date ? r[idx.CreatedAt].toISOString() : r[idx.CreatedAt]
  }));
  return { ok: true, data: users };
}

function adminSaveUser_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const u = body.user || {};
  const username = String(u.Username || '').trim();
  if (!username) return { ok: false, error: 'กรุณาระบุชื่อผู้ใช้' };
  const role = normalizeRole_(u.Role);
  const newPassword = String(u.Password || '').trim();
  const departments = Array.isArray(u.Departments) ? u.Departments.map(d => String(d).trim()).filter(Boolean).join(',') : '';
  const canViewPrices = u.CanViewPrices ? 'true' : 'false';
  const canExportAuction = u.CanExportAuction ? 'true' : 'false';
  const disabledCategories = Array.isArray(u.DisabledCategories) ? u.DisabledCategories.map(d => String(d).trim()).filter(Boolean).join(',') : '';

  const { sh, values, idx } = getUsersRowsCached_();
  let rowNum = -1;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.Username]) === username) { rowNum = i + 1; break; }
  }

  // ชีต Users กำลังจะถูกเขียน (เพิ่ม/แก้ผู้ใช้) — ล้างแคชทิ้งหลังจากนี้เสมอ กันไม่ให้ฟังก์ชันอื่นที่เรียกทีหลัง
  // ในคำขอเดียวกันเห็นข้อมูลเก่าก่อนแก้ไข (ปกติไม่มีจุดไหนเรียกซ้ำหลังจากนี้อยู่แล้ว แต่ล้างไว้กันเหนียว)
  if (rowNum === -1) {
    if (!newPassword) return { ok: false, error: 'กรุณาระบุรหัสผ่านสำหรับผู้ใช้ใหม่' };
    // เขียนตามตำแหน่งคอลัมน์จริงในชีต (idx) แทนการอิงลำดับคงที่ เพื่อไม่ให้ค่าคลาดเคลื่อนคอลัมน์
    // ถ้าชีตยังไม่มีคอลัมน์ Departments/CanViewPrices (ยังไม่ได้รัน setup() ใหม่)
    const newRow = values[0].map(() => '');
    newRow[idx.Username] = username;
    newRow[idx.Password] = newPassword;
    newRow[idx.Role] = role;
    if (idx.Departments !== undefined) newRow[idx.Departments] = departments;
    if (idx.CanViewPrices !== undefined) newRow[idx.CanViewPrices] = canViewPrices;
    if (idx.CanExportAuction !== undefined) newRow[idx.CanExportAuction] = canExportAuction;
    if (idx.DisabledCategories !== undefined) newRow[idx.DisabledCategories] = disabledCategories;
    newRow[idx.CreatedAt] = new Date();
    sh.appendRow(newRow);
    resetUsersRowsCache_();
    logActivity_('', 'ADMIN_SAVE_USER', 'admin', 'เพิ่มผู้ใช้ ' + username);
    return { ok: true, data: { created: true } };
  }
  sh.getRange(rowNum, idx.Role + 1).setValue(role);
  if (idx.Departments !== undefined) sh.getRange(rowNum, idx.Departments + 1).setValue(departments);
  if (idx.CanViewPrices !== undefined) sh.getRange(rowNum, idx.CanViewPrices + 1).setValue(canViewPrices);
  if (idx.CanExportAuction !== undefined) sh.getRange(rowNum, idx.CanExportAuction + 1).setValue(canExportAuction);
  if (idx.DisabledCategories !== undefined) sh.getRange(rowNum, idx.DisabledCategories + 1).setValue(disabledCategories);
  if (newPassword) sh.getRange(rowNum, idx.Password + 1).setValue(newPassword);
  resetUsersRowsCache_();
  logActivity_('', 'ADMIN_SAVE_USER', 'admin', 'แก้ไขผู้ใช้ ' + username);
  return { ok: true, data: { created: false } };
}

function adminDeleteUser_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const username = String(body.username || '').trim();
  if (!username) return { ok: false, error: 'กรุณาระบุชื่อผู้ใช้' };
  const { sh, values, idx } = getUsersRowsCached_();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.Username]) === username) {
      sh.deleteRow(i + 1);
      resetUsersRowsCache_();
      logActivity_('', 'ADMIN_DELETE_USER', 'admin', 'ลบผู้ใช้ ' + username);
      return { ok: true };
    }
  }
  return { ok: false, error: 'ไม่พบผู้ใช้นี้' };
}

// ScrapPrice ไม่อยู่ในนี้แล้ว เพราะบังคับให้เท่ากับ BookValue เสมอ (ดูท้าย adminSaveAsset_)
const ADMIN_ASSET_EDITABLE_FIELDS = ['AssetName', 'Department', 'Division', 'WorkGroup', 'PurchaseDate', 'PurchasePrice', 'BookValue', 'Custodian', 'Location', 'Tag', 'MinSalePrice', 'ImageURL', 'Note'];

// แท็กสถานะการใช้งานที่ Admin ปรับได้อิสระ ไม่ต้องขออนุมัติ (แยกจากสถานะที่คำนวณจากใบขาย/ใบตัดชำรุดที่อนุมัติแล้ว)
const ASSET_TAGS = ['ใช้งาน', 'ชำรุด', 'ขาย', 'ขายแล้ว', 'เก็บไว้ใช้', 'รอเปลี่ยนอะไหล่'];

function adminSaveAsset_(body) {
  const user = getRequestingUser_(body.password);
  if (!user) return { ok: false, error: 'รหัสผ่านไม่ถูกต้อง' };
  const asset = body.asset || {};
  const assetId = String(asset.AssetID || '').trim();
  if (!assetId) return { ok: false, error: 'กรุณาระบุรหัสทรัพย์สิน (AssetID)' };

  const sh = getSS_().getSheetByName(SHEETS.ASSETS);
  const values = sh.getDataRange().getValues();
  const headers = values[0];
  const idx = indexMap_(headers);
  let rowNum = -1;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.AssetID]) === assetId) { rowNum = i + 1; break; }
  }

  // "แท็กสถานะ" (Tag) แก้ไขได้เฉพาะ Admin เท่านั้น (ผลกระทบสูง — ค่า "ขาย"/"ชำรุด" ที่หน้ารายการทรัพย์สิน
  // ไปสร้างใบขาย/ใบตัดชำรุดอนุมัติอัตโนมัติผ่าน adminQuickDisposeAsset_) — ฟิลด์อื่นยังแก้ได้ตามสิทธิ์หน่วยงานปกติ
  const editableFields = user.role === 'admin' ? ADMIN_ASSET_EDITABLE_FIELDS : ADMIN_ASSET_EDITABLE_FIELDS.filter(f => f !== 'Tag');

  if (rowNum === -1) {
    if (!canManageDept_(user, asset.Department)) return { ok: false, error: 'ไม่มีสิทธิ์เพิ่มทรัพย์สินของหน่วยงานนี้' };
    // เขียนตามตำแหน่งคอลัมน์จริงในชีต (headers/idx) แทนการอิงลำดับคงที่ใน HEADERS.ASSETS
    // เพื่อไม่ให้ค่าคลาดเคลื่อนคอลัมน์ถ้าชีตจริงมีลำดับต่างจากค่าคงที่ (เช่น ยังไม่ได้รัน setup() ใหม่)
    const newRow = headers.map(h => {
      if (h === 'AssetID') return assetId;
      if (h === 'UpdatedAt') return new Date();
      if (h === 'ScrapPrice') return asset.BookValue || '';
      if (editableFields.indexOf(h) !== -1) return asset[h] || '';
      return '';
    });
    sh.appendRow(newRow);
    logActivity_('', 'ADMIN_ASSET_CREATE', user.username, 'เพิ่มทรัพย์สิน ' + assetId);
    return { ok: true, data: { created: true } };
  }

  const existingDept = values[rowNum - 1][idx.Department];
  if (!canManageDept_(user, existingDept)) return { ok: false, error: 'ไม่มีสิทธิ์แก้ไขทรัพย์สินของหน่วยงานนี้' };
  if (asset.Department !== undefined && String(asset.Department).trim() !== String(existingDept || '').trim() && !canManageDept_(user, asset.Department)) {
    return { ok: false, error: 'ไม่มีสิทธิ์ย้ายทรัพย์สินไปยังหน่วยงานนี้' };
  }

  if (asset.Note !== undefined && idx.Note === undefined) {
    return { ok: false, error: 'ยังไม่มีคอลัมน์ "Note" ในชีต Assets — กรุณาให้ Admin รัน setup() ใหม่ใน Apps Script editor ก่อนใช้งานฟิลด์หมายเหตุ' };
  }
  editableFields.forEach(f => {
    if (asset[f] !== undefined && idx[f] !== undefined) sh.getRange(rowNum, idx[f] + 1).setValue(asset[f]);
  });
  // ราคาซาก = มูลค่าตามบัญชีเสมอ (ไม่รับค่าที่พิมพ์แยก) — ใช้ค่าที่เพิ่งบันทึกถ้ามี ไม่งั้นใช้ค่าเดิมในชีต
  if (idx.ScrapPrice !== undefined) {
    const bookValue = asset.BookValue !== undefined ? asset.BookValue : values[rowNum - 1][idx.BookValue];
    sh.getRange(rowNum, idx.ScrapPrice + 1).setValue(bookValue);
  }
  sh.getRange(rowNum, idx.UpdatedAt + 1).setValue(new Date());
  // มีคนแก้ไข/บันทึกรายการนี้แล้ว ถือว่ารับทราบ จึงล้างป้าย "ข้อมูลใหม่จากบัญชี" / "ไม่ตรงกับบัญชี" ทิ้ง
  // (เช็ค idx !== undefined เผื่อยังไม่ได้รัน setup() ใหม่เพื่อเพิ่มคอลัมน์ SyncFlag/SyncNote ในชีต)
  if (idx.SyncFlag !== undefined) sh.getRange(rowNum, idx.SyncFlag + 1).setValue('');
  if (idx.SyncNote !== undefined) sh.getRange(rowNum, idx.SyncNote + 1).setValue('');
  logActivity_('', 'ADMIN_ASSET_UPDATE', user.username, 'แก้ไขทรัพย์สิน ' + assetId);
  return { ok: true, data: { created: false } };
}

function adminDeleteAsset_(body) {
  const user = getRequestingUser_(body.password);
  if (!user) return { ok: false, error: 'รหัสผ่านไม่ถูกต้อง' };
  const assetId = String(body.assetId || '').trim();
  if (!assetId) return { ok: false, error: 'กรุณาระบุรหัสทรัพย์สิน' };

  const sh = getSS_().getSheetByName(SHEETS.ASSETS);
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.AssetID]) === assetId) {
      if (!canManageDept_(user, values[i][idx.Department])) return { ok: false, error: 'ไม่มีสิทธิ์ลบทรัพย์สินของหน่วยงานนี้' };
      sh.deleteRow(i + 1);
      logActivity_('', 'ADMIN_ASSET_DELETE', user.username, 'ลบทรัพย์สิน ' + assetId);
      return { ok: true };
    }
  }
  return { ok: false, error: 'ไม่พบทรัพย์สิน: ' + assetId };
}

// คืนสถานะทรัพย์สินที่เคยขาย/ตัดชำรุด (อนุมัติแล้ว) กลับมาเป็น "ใช้งาน" — โดยยกเลิก (Voided)
// ใบขาย/ใบตัดชำรุดที่เกี่ยวข้องทั้งหมด แทนการลบประวัติ เพื่อให้ยังตรวจสอบย้อนหลังได้
// body.destination เลือกได้ 3 แบบว่าหลังยกเลิกแล้วให้ไปจบที่ไหน (ทีละรายการเท่านั้น ไม่รองรับคืนเป็นชุด):
//   'active' (ค่าเริ่มต้น) — กลับเป็นใช้งานปกติเฉยๆ ไม่ทำอะไรต่อ (พฤติกรรมเดิม)
//   'writeoff' — ตั้งใจย้ายไปเข้าคิวรอตัดชำรุดแทน (ให้พนักงานกรอกใบตัดชำรุดใหม่) ติดแท็ก "ชำรุด" ไว้ทันทีให้เห็นสถานะ
//                ที่ Dashboard/รายการทรัพย์สินสอดคล้องกับปลายทางที่เลือก แม้ยังไม่มีใบตัดชำรุดจริงก็ตาม
//   'transfer' — ตั้งใจย้ายไปเข้าคิวรอโอนย้ายแทน ยังติดแท็ก "ใช้งาน" ตามปกติ (โอนย้ายไม่มีแท็กของตัวเอง เพราะทรัพย์สิน
//                ยังถือว่า "ใช้งาน" อยู่ แค่เปลี่ยนหน่วยงาน/ผู้ดูแล)
function adminRestoreAsset_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const assetId = String(body.assetId || '').trim();
  if (!assetId) return { ok: false, error: 'กรุณาระบุรหัสทรัพย์สิน' };
  const destination = ['active', 'writeoff', 'transfer'].indexOf(body.destination) !== -1 ? body.destination : 'active';

  const saleVoided = voidApprovedDocsForAsset_(SHEETS.SALES, SHEETS.SALE_ITEMS, 'SaleID', assetId);
  const writeOffVoided = voidApprovedDocsForAsset_(SHEETS.WRITEOFFS, SHEETS.WRITEOFF_ITEMS, 'WriteOffID', assetId);
  if (saleVoided === -1 || writeOffVoided === -1) {
    return { ok: false, error: 'ไม่พบคอลัมน์ Voided ในชีต SaleItems/WriteOffItems กรุณาให้ Admin รันฟังก์ชัน setup() ใหม่ใน Apps Script ก่อน' };
  }
  const voidedCount = saleVoided + writeOffVoided;

  if (!voidedCount) return { ok: false, error: 'ไม่พบใบขาย/ใบตัดชำรุดที่อนุมัติแล้วของทรัพย์สินนี้' };

  setAssetsTag_([assetId], destination === 'writeoff' ? 'ชำรุด' : 'ใช้งาน');
  clearAuctionSelection_(assetId);
  invalidateDisposedAssetStatusCache_();

  let queueError = '';
  if (destination === 'writeoff' || destination === 'transfer') {
    const queueRes = addToAssetQueue_({ assetId: assetId, addedBy: 'admin (คืนสถานะ)' }, destination === 'writeoff' ? QUEUE_PURPOSES.WRITEOFF : QUEUE_PURPOSES.TRANSFER);
    if (!queueRes.ok) queueError = queueRes.error || '';
  }

  const destLabel = destination === 'writeoff' ? 'เข้าคิวรอตัดชำรุด' : destination === 'transfer' ? 'เข้าคิวรอโอนย้าย' : 'ใช้งานปกติ';
  logActivity_('', 'ADMIN_RESTORE_ASSET', 'admin', 'คืนสถานะทรัพย์สิน ' + assetId + ' ไปที่ ' + destLabel + (queueError ? ' (เพิ่มเข้าคิวไม่สำเร็จ: ' + queueError + ')' : ''));
  return { ok: true, data: { voidedCount, destination, queueError } };
}

// ล้างค่า "ส่งประมูล"/ราคากลางเดิมเมื่อคืนสถานะทรัพย์สินกลับเป็น "ใช้งาน" — ค่าที่เคยตั้งไว้ผูกกับรอบขาย/ตัดชำรุดที่ถูกยกเลิกไปแล้ว
// ถ้าทรัพย์สินนี้ถูกขาย/ตัดชำรุดใหม่อีกครั้งในอนาคต Admin ต้องพิจารณา/ติ๊กส่งประมูลใหม่ ไม่ใช่โผล่ขึ้นอัตโนมัติด้วยค่าเก่า
function clearAuctionSelection_(assetId) {
  const sh = getSS_().getSheetByName(SHEETS.ASSETS);
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  if (idx.SendToAuction === undefined) return;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.AssetID]) === assetId) {
      sh.getRange(i + 1, idx.SendToAuction + 1).setValue('FALSE');
      if (idx.AuctionReferencePrice !== undefined) sh.getRange(i + 1, idx.AuctionReferencePrice + 1).setValue('');
      if (idx.AuctionSold !== undefined) sh.getRange(i + 1, idx.AuctionSold + 1).setValue('FALSE');
      if (idx.AuctionBuyer !== undefined) sh.getRange(i + 1, idx.AuctionBuyer + 1).setValue('');
      if (idx.AuctionSoldPrice !== undefined) sh.getRange(i + 1, idx.AuctionSoldPrice + 1).setValue('');
      if (idx.AuctionSoldAt !== undefined) sh.getRange(i + 1, idx.AuctionSoldAt + 1).setValue('');
      return;
    }
  }
}

// Admin เปลี่ยน "แท็กสถานะ" เป็น "ขาย"/"ชำรุด" ที่หน้ารายการทรัพย์สิน (ทางลัด) — ไม่ใช่แค่เปลี่ยนป้ายเฉยๆ
// แต่สร้างใบขาย/ใบตัดชำรุดอนุมัติอัตโนมัติทันที (ไม่ผ่านคิวรอ/อีเมลขออนุมัติ) เพื่อให้ "สถานะ" จริง (AssetStatus
// ที่คำนวณจาก getDisposedAssetStatus_) เปลี่ยนตามแท็กไปด้วย แยกจาก setAssetsTag_ ซึ่งแค่เปลี่ยนป้ายอย่างเดียว
function adminQuickDisposeAsset_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const assetId = String(body.assetId || '').trim();
  if (!assetId) return { ok: false, error: 'กรุณาระบุรหัสทรัพย์สิน' };
  const kind = body.kind === 'writeoff' ? 'writeoff' : 'sale';

  const disposed = getDisposedAssetStatus_();
  if (disposed[assetId]) {
    return { ok: false, error: 'ทรัพย์สินนี้มีใบขาย/ใบตัดชำรุดที่อนุมัติแล้วอยู่ก่อน (สถานะปัจจุบัน: ' + disposed[assetId] + ') กรุณากด "คืนสถานะใช้งาน (Admin)" ก่อน ถ้าต้องการทำรายการใหม่' };
  }

  const asset = getAssetsRaw_().find(a => String(a.AssetID) === assetId);
  if (!asset) return { ok: false, error: 'ไม่พบทรัพย์สิน: ' + assetId };

  const fromDeptCode = getCodeForDept_(asset.Department) || 'GEN';
  const dept = getDeptByName_(asset.Department);
  const now = new Date();

  if (kind === 'sale') {
    const salePrice = Number(body.salePrice) || 0;
    const saleId = Utilities.getUuid();
    const runningNo = withLock_(() => {
      const rn = getNextRunningNo_(fromDeptCode + 'S', SHEETS.SALES, dept && dept.StartSeqSale);
      const sSheet = getSS_().getSheetByName(SHEETS.SALES);
      const sHeaders = sSheet.getRange(1, 1, 1, sSheet.getLastColumn()).getValues()[0];
      const sIdx = indexMap_(sHeaders);
      const newRow = sHeaders.map(() => '');
      newRow[sIdx.SaleID] = saleId;
      newRow[sIdx.RunningNo] = rn;
      newRow[sIdx.CreatedAt] = now;
      newRow[sIdx.FromDept] = asset.Department || '';
      newRow[sIdx.FromDeptCode] = fromDeptCode;
      newRow[sIdx.Buyer] = body.buyer || '';
      newRow[sIdx.Remark] = body.remark || 'สร้างจากหน้ารายการทรัพย์สิน (เปลี่ยนแท็กสถานะเป็นขาย)';
      newRow[sIdx.Status] = STATUS.APPROVED;
      newRow[sIdx.ApprovedAt] = now;
      newRow[sIdx.ApproverComment] = 'อนุมัติอัตโนมัติ (Admin เปลี่ยนแท็กสถานะเป็นขายที่หน้ารายการทรัพย์สิน)';
      newRow[sIdx.CreatedBy] = 'admin';
      if (sIdx.Channel !== undefined) newRow[sIdx.Channel] = 'ขาย';
      if (sIdx.SaleConfirmedAt !== undefined) newRow[sIdx.SaleConfirmedAt] = now;
      sSheet.appendRow(newRow);
      return rn;
    });

    const iSheet = getSS_().getSheetByName(SHEETS.SALE_ITEMS);
    const iHeaders = iSheet.getRange(1, 1, 1, iSheet.getLastColumn()).getValues()[0];
    const iIdx = indexMap_(iHeaders);
    const row = iHeaders.map(() => '');
    row[iIdx.SaleID] = saleId;
    row[iIdx.LineNo] = 1;
    row[iIdx.AssetID] = assetId;
    row[iIdx.AssetName] = asset.AssetName || '';
    row[iIdx.SalePrice] = salePrice;
    iSheet.appendRow(row);

    purgeAssetFromAllQueues_([assetId]);
    setAssetsTag_([assetId], 'ขาย');
    invalidateDisposedAssetStatusCache_();
    exportDocToSharePointSafe_('sale', getSaleFull_(saleId));
    logActivity_(saleId, 'CREATE_SALE', 'admin', 'สร้างใบขายออกทรัพย์สิน ' + runningNo + ' (อนุมัติอัตโนมัติจากหน้ารายการทรัพย์สิน)');
    return { ok: true, data: { saleId, runningNo } };
  }

  const scrapPrice = (body.scrapPrice !== undefined && body.scrapPrice !== '') ? Number(body.scrapPrice) : (Number(asset.BookValue) || 0);
  const writeOffId = Utilities.getUuid();
  const runningNo = withLock_(() => {
    const rn = getNextRunningNo_(fromDeptCode + 'W', SHEETS.WRITEOFFS, dept && dept.StartSeqWriteOff);
    const wSheet = getSS_().getSheetByName(SHEETS.WRITEOFFS);
    const wHeaders = wSheet.getRange(1, 1, 1, wSheet.getLastColumn()).getValues()[0];
    const wIdx = indexMap_(wHeaders);
    const newRow = wHeaders.map(() => '');
    newRow[wIdx.WriteOffID] = writeOffId;
    newRow[wIdx.RunningNo] = rn;
    newRow[wIdx.CreatedAt] = now;
    newRow[wIdx.FromDept] = asset.Department || '';
    newRow[wIdx.FromDeptCode] = fromDeptCode;
    newRow[wIdx.Reason] = body.reason || 'ชำรุด';
    newRow[wIdx.Remark] = body.remark || 'สร้างจากหน้ารายการทรัพย์สิน (เปลี่ยนแท็กสถานะเป็นชำรุด)';
    newRow[wIdx.Status] = STATUS.APPROVED;
    newRow[wIdx.ApprovedAt] = now;
    newRow[wIdx.ApproverComment] = 'อนุมัติอัตโนมัติ (Admin เปลี่ยนแท็กสถานะเป็นชำรุดที่หน้ารายการทรัพย์สิน)';
    newRow[wIdx.CreatedBy] = 'admin';
    wSheet.appendRow(newRow);
    return rn;
  });

  const iSheet = getSS_().getSheetByName(SHEETS.WRITEOFF_ITEMS);
  const iHeaders = iSheet.getRange(1, 1, 1, iSheet.getLastColumn()).getValues()[0];
  const iIdx = indexMap_(iHeaders);
  const row = iHeaders.map(() => '');
  row[iIdx.WriteOffID] = writeOffId;
  row[iIdx.LineNo] = 1;
  row[iIdx.AssetID] = assetId;
  row[iIdx.AssetName] = asset.AssetName || '';
  row[iIdx.ScrapPrice] = scrapPrice;
  iSheet.appendRow(row);

  purgeAssetFromAllQueues_([assetId]);
  setAssetsTag_([assetId], 'ชำรุด');
  invalidateDisposedAssetStatusCache_();
  exportDocToSharePointSafe_('writeoff', getWriteOffFull_(writeOffId));
  logActivity_(writeOffId, 'CREATE_WRITEOFF', 'admin', 'สร้างใบตัดชำรุดทรัพย์สิน ' + runningNo + ' (อนุมัติอัตโนมัติจากหน้ารายการทรัพย์สิน)');
  return { ok: true, data: { writeOffId, runningNo } };
}

// คืนสถานะทรัพย์สิน "รายชิ้น" เดียว ไม่ใช่ทั้งเอกสาร — เอกสารขาย/ตัดชำรุด 1 ใบมักมีทรัพย์สินหลายรายการรวมกัน
// (เดิมฟังก์ชันนี้ตั้งสถานะทั้งเอกสารเป็น Voided ทำให้คืนสถานะทรัพย์สิน 1 ชิ้น กลับไปคืนสถานะทรัพย์สินอื่นทุกชิ้น
// ในเอกสารเดียวกันไปด้วยโดยไม่ตั้งใจ — แก้เป็นตั้งค่า Voided ที่ "แถวรายการ" ของ assetId นั้นเท่านั้น)
// ถ้าทำให้ทุกแถวรายการในเอกสารกลายเป็น Voided ครบทุกชิ้นแล้ว ถึงจะตั้งสถานะทั้งเอกสารเป็น Voided ตามไปด้วย
// เพื่อไม่ให้เอกสารค้างสถานะ "อนุมัติแล้ว" ทั้งที่ไม่มีทรัพย์สินเหลืออยู่จริงสักชิ้น
function voidApprovedDocsForAsset_(docSheetName, itemSheetName, docIdField, assetId) {
  const docSh = getSS_().getSheetByName(docSheetName);
  const docValues = docSh.getDataRange().getValues();
  const docHeaders = docValues[0];
  const docIdx = indexMap_(docHeaders);
  const approvedDocIds = {};
  for (let i = 1; i < docValues.length; i++) {
    if (docValues[i][docIdx.Status] === STATUS.APPROVED) approvedDocIds[String(docValues[i][docIdx[docIdField]])] = true;
  }
  if (!Object.keys(approvedDocIds).length) return 0;

  const itemSh = getSS_().getSheetByName(itemSheetName);
  const itemValues = itemSh.getDataRange().getValues();
  const itemHeaders = itemValues[0];
  const itemIdx = indexMap_(itemHeaders);
  if (itemIdx.Voided === undefined) return -1; // สัญญาณพิเศษ: ยังไม่ได้รัน setup() ใหม่ — ให้ผู้เรียกแจ้งเตือนแทนที่จะเงียบ

  const affectedDocIds = {};
  let count = 0;
  for (let i = 1; i < itemValues.length; i++) {
    const row = itemValues[i];
    const docId = String(row[itemIdx[docIdField]]);
    const alreadyVoided = String(row[itemIdx.Voided]).toLowerCase() === 'true';
    if (String(row[itemIdx.AssetID]) === assetId && approvedDocIds[docId] && !alreadyVoided) {
      itemSh.getRange(i + 1, itemIdx.Voided + 1).setValue('TRUE');
      row[itemIdx.Voided] = 'TRUE'; // sync ค่าในหน่วยความจำ ให้เช็ค "เหลือรายการที่ยังไม่คืนสถานะไหม" ด้านล่างเห็นค่าล่าสุด
      count++;
      affectedDocIds[docId] = true;
    }
  }
  if (!count) return 0;

  Object.keys(affectedDocIds).forEach(docId => {
    const stillActive = itemValues.some((row, i) =>
      i > 0 && String(row[itemIdx[docIdField]]) === docId && String(row[itemIdx.Voided]).toLowerCase() !== 'true'
    );
    if (!stillActive) {
      for (let i = 1; i < docValues.length; i++) {
        if (String(docValues[i][docIdx[docIdField]]) === docId) {
          docSh.getRange(i + 1, docIdx.Status + 1).setValue(STATUS.VOIDED);
          break;
        }
      }
    }
  });
  return count;
}

// ============================================================
// ADMIN — เชื่อมข้อมูลจาก Google Sheet ต้นทาง (เช่น AppSheet.ViewData ของทีมบัญชี)
// ============================================================
// ทีมบัญชีอัปโหลดแท็บใหม่ทุกครั้งโดยตั้งชื่อแบบ "AppSheet.ViewData.<วันที่>" (เช่น AppSheet.ViewData.2026-08-13)
// จึงจับคู่ด้วย prefix แล้วเลือกแท็บที่มีชื่อ (วันที่) ล่าสุดโดยอัตโนมัติ แทนชื่อคงที่
const SOURCE_SHEET_TAB_PREFIX = 'AppSheet.ViewData';
const SOURCE_SHEET_URL_PROP = 'SOURCE_SHEET_URL';
const SOURCE_SYNC_FIELDS = ['AssetName', 'Department', 'Division', 'WorkGroup', 'PurchaseDate', 'PurchasePrice', 'BookValue', 'Custodian', 'Location', 'MinSalePrice', 'ImageURL'];

function getSourceSheetUrl_() {
  return PropertiesService.getScriptProperties().getProperty(SOURCE_SHEET_URL_PROP) || '';
}

// เปิด/ปิดหน้า "ประมูลขาย" แบบสาธารณะ (เข้าดูได้โดยไม่ต้องล็อกอิน) — ให้ Admin กำหนดเปิด/ปิดที่หน้าตั้งค่า
// การอ่านค่านี้ (getAuctionPublicEnabled) ไม่ต้องใช้รหัสผ่านโดยตั้งใจ เพราะผู้เข้าชมยังไม่ได้ล็อกอิน
// ต้องเช็คค่านี้ได้ก่อนถึงจะรู้ว่าจะแสดงหน้าประมูลขายให้เลย หรือต้องพาไปหน้าล็อกอินตามปกติ
const AUCTION_PUBLIC_ENABLED_PROP = 'AUCTION_PUBLIC_ENABLED';
function getAuctionPublicEnabled_() {
  return PropertiesService.getScriptProperties().getProperty(AUCTION_PUBLIC_ENABLED_PROP) === '1';
}
function adminSaveAuctionPublicSetting_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const enabled = !!body.enabled;
  PropertiesService.getScriptProperties().setProperty(AUCTION_PUBLIC_ENABLED_PROP, enabled ? '1' : '0');
  logActivity_('', 'ADMIN_SET_AUCTION_PUBLIC', 'admin', (enabled ? 'เปิด' : 'ปิด') + 'การเข้าดูหน้าประมูลขายแบบสาธารณะ (ไม่ต้องล็อกอิน)');
  return { ok: true };
}

// เมนู "ประมูลขาย"/"Live ประมูล" ในแถบเมนูฝั่งพนักงานที่ล็อกอินอยู่ (คนละเรื่องกับสวิตช์สาธารณะด้านบน ซึ่งคุมคนที่ไม่ได้
// ล็อกอิน) — Admin ซ่อนเมนูเหล่านี้จากพนักงานทั่วไปได้ถ้าไม่อยากให้ใช้งานผ่านแถบเมนูภายใน (เช่น ให้ประมูลผ่านลิงก์สาธารณะ
// แทน) ค่าเริ่มต้น = แสดงทั้งคู่เหมือนเดิม — Admin เองยังเห็นเมนูครบทุกอันเสมอไม่ว่าตั้งค่านี้ไว้อย่างไร (ดูฝั่ง frontend)
const NAV_SHOW_AUCTION_PROP = 'NAV_SHOW_AUCTION';
const NAV_SHOW_AUCTION_LIVE_PROP = 'NAV_SHOW_AUCTION_LIVE';
function getNavVisibilitySettings_() {
  const props = PropertiesService.getScriptProperties();
  return {
    showAuction: props.getProperty(NAV_SHOW_AUCTION_PROP) !== '0',
    showAuctionLive: props.getProperty(NAV_SHOW_AUCTION_LIVE_PROP) !== '0'
  };
}
function adminSaveNavVisibilitySettings_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const props = PropertiesService.getScriptProperties();
  const showAuction = body.showAuction !== false;
  const showAuctionLive = body.showAuctionLive !== false;
  props.setProperty(NAV_SHOW_AUCTION_PROP, showAuction ? '1' : '0');
  props.setProperty(NAV_SHOW_AUCTION_LIVE_PROP, showAuctionLive ? '1' : '0');
  logActivity_('', 'ADMIN_SET_NAV_VISIBILITY', 'admin',
    'ตั้งค่าแสดงเมนูพนักงาน: ประมูลขาย=' + (showAuction ? 'แสดง' : 'ซ่อน') + ', Live ประมูล=' + (showAuctionLive ? 'แสดง' : 'ซ่อน'));
  return { ok: true };
}

// ปุ่ม "เข้าดูรายการสินค้า" และ "Live ประมูล" บนหน้าแรกของ "ประมูลขาย" สาธารณะ (ตัวอย่าง: ยังไม่พร้อมเปิดให้ดูรายการ
// สินค้าแต่อยากให้เห็นแค่หน้าแรก/ขั้นตอนก่อน หรือยังไม่มีผลประมูลจะโชว์ก็ปิดปุ่ม Live ไว้ก่อนได้) — ค่าเริ่มต้น = แสดงทั้งคู่
// คนละเรื่องกับ AUCTION_PUBLIC_ENABLED_PROP (คุมทั้งหน้า) — ปิดปุ่มใดปุ่มหนึ่งที่นี่ยังเห็นหน้าแรกได้ตามปกติ แค่กดต่อไม่ได้
// การปิดปุ่มบังคับที่ฝั่ง backend ด้วย (ไม่ใช่แค่ซ่อนปุ่ม) — ดู getAuctionListingPublic_/getAuctionBidLiveSummaryPublic_
// showLiveRefPrice: ควบคุมว่าแถบ "Live ประมูล" (Employee Live) จะโชว์ "ราคากลาง" ของแต่ละรายการให้คนที่ไม่ได้ล็อกอิน
// เห็นด้วยหรือไม่ (ราคาสูงสุดที่ประมูลได้ยังเห็นเสมอ เพราะเป็นผลประมูลจริง) — พนักงาน/Admin ที่ล็อกอินอยู่เห็นเสมอไม่ว่าตั้งค่านี้
const AUCTION_INTRO_SHOW_LISTING_PROP = 'AUCTION_INTRO_SHOW_LISTING';
const AUCTION_INTRO_SHOW_LIVE_PROP = 'AUCTION_INTRO_SHOW_LIVE';
const AUCTION_LIVE_SHOW_REFPRICE_PROP = 'AUCTION_LIVE_SHOW_REFPRICE';
function getAuctionIntroButtonsSettings_() {
  const props = PropertiesService.getScriptProperties();
  return {
    showListing: props.getProperty(AUCTION_INTRO_SHOW_LISTING_PROP) !== '0',
    showLive: props.getProperty(AUCTION_INTRO_SHOW_LIVE_PROP) !== '0',
    showLiveRefPrice: props.getProperty(AUCTION_LIVE_SHOW_REFPRICE_PROP) !== '0'
  };
}
function adminSaveAuctionIntroButtonsSettings_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const props = PropertiesService.getScriptProperties();
  const showListing = body.showListing !== false;
  const showLive = body.showLive !== false;
  const showLiveRefPrice = body.showLiveRefPrice !== false;
  props.setProperty(AUCTION_INTRO_SHOW_LISTING_PROP, showListing ? '1' : '0');
  props.setProperty(AUCTION_INTRO_SHOW_LIVE_PROP, showLive ? '1' : '0');
  props.setProperty(AUCTION_LIVE_SHOW_REFPRICE_PROP, showLiveRefPrice ? '1' : '0');
  logActivity_('', 'ADMIN_SET_AUCTION_INTRO_BUTTONS', 'admin',
    'ตั้งค่าปุ่มหน้าแรกประมูลขาย: เข้าดูรายการสินค้า=' + (showListing ? 'แสดง' : 'ซ่อน') + ', Live ประมูล=' + (showLive ? 'แสดง' : 'ซ่อน') + ', ราคากลางใน Live=' + (showLiveRefPrice ? 'แสดง' : 'ซ่อน'));
  return { ok: true };
}

// รวมข้อมูลทั้งหมดที่หน้าแรกของ "ประมูลขาย" สาธารณะต้องใช้ตอนโหลดครั้งแรกไว้ใน request เดียว (เดิมยิงแยกกัน
// 5 request พร้อมกันผ่าน Promise.all — เร็วกว่าเรียกทีละรอบ แต่ยังช้ากว่ารวมเป็น request เดียว เพราะ Apps Script
// มี overhead คงที่ต่อการเรียกแต่ละครั้งไม่ว่าจะขนานกันหรือไม่) ไม่ต้องใช้รหัสผ่าน เพราะทุกส่วนเปิดอ่านได้แบบ
// สาธารณะอยู่แล้วทีละตัว (ดูคอมเมนต์ของแต่ละฟังก์ชัน) — action เดิมของแต่ละตัวยังคงอยู่ตามปกติ
function getAuctionIntroBundle_() {
  return {
    ok: true,
    data: {
      auctionPriceBrackets: { brackets: getAuctionPriceBrackets_() },
      auctionIntroContent: getAuctionIntroContent_(),
      auctionClosedNotice: getAuctionClosedNotice_(),
      auctionRoundInfo: getAuctionRoundInfo_(),
      auctionIntroButtonsSettings: getAuctionIntroButtonsSettings_()
    }
  };
}

// ประกาศ "ปิดประมูลแล้ว" ที่ Admin เปิด/ปิดเองได้ที่หน้าตั้งค่า แสดงเป็นข้อความเด่นบนหน้า "ประมูลขาย" สาธารณะ
// (ใช้แจ้งผู้เข้าประมูลว่าปิดรับแล้วโดยไม่ต้องปิดการเข้าดูหน้าประมูลขายทั้งหน้า — คนละเรื่องกับ AUCTION_PUBLIC_ENABLED_PROP ด้านบน)
// การอ่านค่านี้ (getAuctionClosedNotice) ไม่ต้องใช้รหัสผ่านโดยตั้งใจ เพราะหน้าประมูลขายเปิดดูได้โดยไม่ต้องล็อกอิน
const AUCTION_CLOSED_ENABLED_PROP = 'AUCTION_CLOSED_ENABLED';
const AUCTION_CLOSED_MESSAGE_PROP = 'AUCTION_CLOSED_MESSAGE';
const AUCTION_CLOSED_DATE_PROP = 'AUCTION_CLOSED_DATE';
const AUCTION_CLOSED_TIME_PROP = 'AUCTION_CLOSED_TIME';
const DEFAULT_AUCTION_CLOSED_MESSAGE = 'ปิดรับการประมูลแล้ว ขอบคุณทุกท่านที่ร่วมประมูล';
function getAuctionClosedNotice_() {
  const props = PropertiesService.getScriptProperties();
  return {
    enabled: props.getProperty(AUCTION_CLOSED_ENABLED_PROP) === '1',
    message: props.getProperty(AUCTION_CLOSED_MESSAGE_PROP) || DEFAULT_AUCTION_CLOSED_MESSAGE,
    date: props.getProperty(AUCTION_CLOSED_DATE_PROP) || '',
    time: props.getProperty(AUCTION_CLOSED_TIME_PROP) || ''
  };
}
function adminSaveAuctionClosedNotice_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const props = PropertiesService.getScriptProperties();
  const enabled = !!body.enabled;
  const date = String(body.date || '').trim();
  const time = String(body.time || '').trim();
  props.setProperty(AUCTION_CLOSED_ENABLED_PROP, enabled ? '1' : '0');
  props.setProperty(AUCTION_CLOSED_MESSAGE_PROP, String(body.message || '').trim() || DEFAULT_AUCTION_CLOSED_MESSAGE);
  props.setProperty(AUCTION_CLOSED_DATE_PROP, date);
  props.setProperty(AUCTION_CLOSED_TIME_PROP, time);
  logActivity_('', 'ADMIN_SET_AUCTION_CLOSED_NOTICE', 'admin', (enabled ? 'ประกาศปิดประมูล: ' : 'ยกเลิกประกาศปิดประมูล — ข้อความไว้: ') + (props.getProperty(AUCTION_CLOSED_MESSAGE_PROP) || '') + (date ? (' วันที่ ' + date) : '') + (time ? (' เวลา ' + time) : ''));
  return { ok: true };
}

// สวิตช์ "เปิด/ปิดระบบประมูล" ทั้งระบบ — คนละเรื่องกับ AUCTION_CLOSED_ENABLED_PROP ด้านบน (แค่ข้อความประกาศบนหน้า
// สาธารณะ ไม่ได้ปิดการทำงานจริง) ตัวนี้ปิดจริง: ขณะปิดอยู่ ห้ามส่งทรัพย์สินรายการใหม่เข้าหน้า "ประมูลขาย" สาธารณะอีก
// (adminSetAuctionSelection_ ด้านล่างเช็คและบล็อก) แต่ยังดึงรายการที่ส่งไปแล้วก่อนหน้า/ดูประวัติ/ถอนออกได้ตามปกติ —
// ทรัพย์สินที่ขาย/ตัดชำรุดอนุมัติใหม่ระหว่างปิดระบบ จะรอค้างอยู่ที่ตาราง "คัดเลือกรายการประมูล" (รอขาย) เฉยๆ จนกว่าจะ
// เปิดระบบอีกครั้ง — Admin เปิด/ปิดสลับกลับไปมาได้เองที่หน้าตั้งค่า (ไม่ใช่ปิดถาวรแบบกดแล้วย้อนไม่ได้)
const AUCTION_SYSTEM_ENABLED_PROP = 'AUCTION_SYSTEM_ENABLED';
function getAuctionSystemStatus_() {
  const props = PropertiesService.getScriptProperties();
  // ไม่เคยตั้งค่ามาก่อน (ดีพลอยเก่า/ยังไม่เคยกดปิด) ถือว่า "เปิดใช้งาน" เป็นค่าเริ่มต้นเสมอ ไม่งั้นระบบเดิมที่ deploy
  // อยู่แล้วจะกลายเป็นปิดการส่งประมูลไปทันทีโดยไม่มีใครตั้งใจกด
  return { enabled: props.getProperty(AUCTION_SYSTEM_ENABLED_PROP) !== '0' };
}
// เรียกจากทุกฟังก์ชันที่ "แก้ไข/ดำเนินการ" ข้อมูลในแถบประมูล (ส่งประมูล/ถอน/Confirm ผู้ชนะ/ยกเลิก Confirm/บันทึกใบ
// ประมูล/ลบใบประมูล/บันทึกขายนอกระบบ/ปิดรอบ-เริ่มรอบใหม่/รวมรอบ) — ขณะปิดระบบประมูลอยู่ ต้องดูข้อมูลได้อย่างเดียว
// (read-only) แก้ไขอะไรไม่ได้เลยแม้แต่ Admin จนกว่าจะเปิดใช้งานอีกครั้งที่หน้าตั้งค่า — ไม่ใช้กับฟังก์ชันที่เป็นแค่
// ตั้งค่าการแสดงผล/ประกาศ (เช่น adminSaveAuctionClosedNotice_, adminSetAuctionSystemEnabled_ เอง) เพราะงั้นจะล็อก
// ตัวเองจนเปิดกลับไม่ได้
function requireAuctionSystemOpen_() {
  if (!getAuctionSystemStatus_().enabled) {
    return { ok: false, error: 'ระบบประมูลปิดอยู่ ขณะนี้ดูข้อมูลได้อย่างเดียว ไม่สามารถแก้ไข/ดำเนินการใดๆ ในแถบประมูลได้ กรุณาเปิดใช้งานระบบประมูลที่หน้าตั้งค่าก่อน' };
  }
  return null;
}

function adminSetAuctionSystemEnabled_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const enabled = !!body.enabled;
  PropertiesService.getScriptProperties().setProperty(AUCTION_SYSTEM_ENABLED_PROP, enabled ? '1' : '0');
  logActivity_('', 'ADMIN_SET_AUCTION_SYSTEM_ENABLED', 'admin', enabled ? 'เปิดใช้งานระบบประมูล' : 'ปิดระบบประมูล (ห้ามส่งทรัพย์สินรายการใหม่เข้าหน้าประมูลขายจนกว่าจะเปิดใช้งานอีกครั้ง)');
  return { ok: true };
}

// ============================================================
// AUCTION SELECTION — Admin คัดเลือกทรัพย์สินที่ขาย/ตัดชำรุดอนุมัติแล้ว ว่ารายการไหนจะส่งขึ้นหน้า "ประมูลขาย" สาธารณะบ้าง
// (ทรัพย์สินต้องมีสถานะ Sold/WrittenOff จากใบขาย/ตัดชำรุดที่อนุมัติแล้วก่อน ถึงจะเป็นตัวเลือกให้คัดได้)
// ============================================================
// Admin ดูรายชื่อทรัพย์สินที่ขาย/ตัดชำรุดอนุมัติแล้วทั้งหมด พร้อมสถานะว่าติ๊กส่งประมูลไว้หรือยัง — ใช้ในหน้า "คัดเลือกรายการประมูล"
function getAuctionCandidates_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const disposed = getDisposedAssetStatus_();
  const saleAuctionChannel = getSaleAuctionChannelMap_();
  const disposalMeta = getDisposalDocMetaMap_();
  const rows = getAssetsRaw_();
  const candidates = rows
    .filter(r => disposed[String(r.AssetID)])
    .map(r => {
      const meta = disposalMeta[String(r.AssetID)] || {};
      return {
        AssetID: r.AssetID,
        AssetName: r.AssetName,
        Department: r.Department,
        DisplayImage: r.DisplayImage,
        BookValue: r.BookValue || 0,
        AssetStatus: disposed[String(r.AssetID)],
        SaleChannel: disposed[String(r.AssetID)] === 'Sold' ? (saleAuctionChannel[String(r.AssetID)] ? 'ประมูล' : 'ขาย') : '',
        DocRunningNo: meta.RunningNo || '',
        DocCreatedAt: meta.CreatedAt || '',
        SendToAuction: String(r.SendToAuction).toLowerCase() === 'true',
        AuctionReferencePrice: r.AuctionReferencePrice || '',
        AuctionSold: String(r.AuctionSold).toLowerCase() === 'true',
        AuctionBuyer: r.AuctionBuyer || '',
        AuctionSoldPrice: r.AuctionSoldPrice || ''
      };
    });
  return { ok: true, data: candidates };
}

// Admin ติ๊ก/ยกเลิกส่งทรัพย์สิน 1 รายการขึ้นหน้าประมูลขาย พร้อมตั้งราคากลางไปพร้อมกันได้
function adminSetAuctionSelection_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const auctionClosedErr = requireAuctionSystemOpen_();
  if (auctionClosedErr) return auctionClosedErr;
  const assetId = String(body.assetId || '').trim();
  if (!assetId) return { ok: false, error: 'กรุณาระบุรหัสทรัพย์สิน' };
  const sendToAuction = !!body.sendToAuction;
  let referencePrice = null;
  if (body.referencePrice !== undefined && body.referencePrice !== '') {
    referencePrice = parseFloat(body.referencePrice);
    if (isNaN(referencePrice) || referencePrice < 0) return { ok: false, error: 'กรุณาระบุราคากลางที่ถูกต้อง' };
  }

  const sh = getSS_().getSheetByName(SHEETS.ASSETS);
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  if (idx.SendToAuction === undefined || idx.AuctionReferencePrice === undefined) {
    return { ok: false, error: 'ไม่พบคอลัมน์ SendToAuction/AuctionReferencePrice ในชีต Assets กรุณาให้ Admin รันฟังก์ชัน setup() ใหม่ใน Apps Script ก่อน' };
  }
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.AssetID]) === assetId) {
      sh.getRange(i + 1, idx.SendToAuction + 1).setValue(sendToAuction ? 'TRUE' : 'FALSE');
      if (referencePrice !== null) sh.getRange(i + 1, idx.AuctionReferencePrice + 1).setValue(referencePrice);
      logActivity_('', 'ADMIN_SET_AUCTION_SELECTION', 'admin', (sendToAuction ? 'ส่ง' : 'ถอด') + 'ทรัพย์สิน ' + assetId + ' ' + (sendToAuction ? 'เข้า' : 'ออกจาก') + 'หน้าประมูลขาย');
      return { ok: true };
    }
  }
  return { ok: false, error: 'ไม่พบทรัพย์สินนี้' };
}

// ============================================================
// AUCTION OFF-LISTING — เก็บสถานะ Confirm/CC ของรหัสสินค้า "ไม่มีทะเบียน" (off-listing ที่ Admin คีย์เข้ามาเองตอน
// กรอกใบประมูล ไม่มีแถวคู่กันในชีต Assets เลย) เพราะ adminSetAuctionSold_/adminCancelAuctionWinner_ เดิมค้นหา/เขียน
// เฉพาะแถวที่มีอยู่จริงในชีต Assets เท่านั้น ทำให้กด Confirm/CC รายการเหล่านี้แล้วไม่ถูกบันทึกที่ไหนเลย (error "ไม่พบ
// ทรัพย์สินนี้") ชีตนี้เก็บสถานะแยกไว้ต่างหาก ใช้ AssetID เป็นคีย์ อ่านรวมกับข้อมูลชีต Assets ใน buildAuctionWinnersList_
// และ getValidAuctionBidItems_ เพื่อให้หน้าประกาศผลเห็นผลลัพธ์ถูกต้องไม่ว่าจะมีทะเบียนหรือไม่ก็ตาม
// ============================================================
function getAuctionOffListingMap_() {
  const sh = getSS_().getSheetByName(SHEETS.AUCTION_OFFLIST);
  if (!sh) return {};
  const values = sh.getDataRange().getValues();
  const headers = values.shift();
  const idx = indexMap_(headers);
  const map = {};
  values.forEach(r => {
    if (r[idx.AssetID]) map[String(r[idx.AssetID])] = rowToObj_(r, idx);
  });
  return map;
}

// สร้าง/แก้ไขแถวสถานะของรหัสสินค้านอกฐาน 1 รายการ (upsert ตาม AssetID) — เขียนตามตำแหน่งคอลัมน์จริงในชีต
// (headers/idx) เสมอ ไม่อิงลำดับคงที่ใน HEADERS.AUCTION_OFFLIST ตามกติกาใน CLAUDE.md
function upsertAuctionOffListing_(assetId, assetName, fields) {
  const sh = getSS_().getSheetByName(SHEETS.AUCTION_OFFLIST);
  if (!sh) return { ok: false, error: 'ไม่พบชีต AuctionOffListing กรุณาให้ Admin รันฟังก์ชัน setup() ใหม่ใน Apps Script ก่อน' };
  const values = sh.getDataRange().getValues();
  const headers = values[0];
  const idx = indexMap_(headers);
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.AssetID]) === assetId) {
      Object.keys(fields).forEach(f => {
        if (idx[f] !== undefined) sh.getRange(i + 1, idx[f] + 1).setValue(fields[f]);
      });
      return { ok: true };
    }
  }
  const newRow = headers.map(h => {
    if (h === 'AssetID') return assetId;
    if (h === 'AssetName') return assetName || '';
    if (fields[h] !== undefined) return fields[h];
    return '';
  });
  sh.appendRow(newRow);
  return { ok: true };
}

// Admin ทำเครื่องหมายว่าทรัพย์สินที่ส่งประมูลอยู่ "ขายแล้ว" (มีคนประมูลได้แล้ว) พร้อมบันทึกผู้ประมูลได้ + ราคาที่ประมูลได้
// รายการที่ขายแล้วจะหายไปจากหน้า "ประมูลขาย" สาธารณะทันที (ดู getAuctionListing_) — ส่ง sold:false เพื่อยกเลิกเครื่องหมายนี้ได้
function adminSetAuctionSold_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const auctionClosedErr = requireAuctionSystemOpen_();
  if (auctionClosedErr) return auctionClosedErr;
  const assetId = String(body.assetId || '').trim();
  if (!assetId) return { ok: false, error: 'กรุณาระบุรหัสทรัพย์สิน' };
  const sold = !!body.sold;
  const buyer = String(body.buyer || '').trim();
  let soldPrice = null;
  if (sold) {
    if (!buyer) return { ok: false, error: 'กรุณาระบุผู้ประมูลได้' };
    soldPrice = parseFloat(body.soldPrice);
    if (isNaN(soldPrice) || soldPrice < 0) return { ok: false, error: 'กรุณาระบุราคาที่ประมูลได้ให้ถูกต้อง' };
  }

  const sh = getSS_().getSheetByName(SHEETS.ASSETS);
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  if (idx.AuctionSold === undefined || idx.AuctionBuyer === undefined || idx.AuctionSoldPrice === undefined) {
    return { ok: false, error: 'ไม่พบคอลัมน์ AuctionSold ในชีต Assets กรุณาให้ Admin รันฟังก์ชัน setup() ใหม่ใน Apps Script ก่อน' };
  }
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.AssetID]) === assetId) {
      sh.getRange(i + 1, idx.AuctionSold + 1).setValue(sold ? 'TRUE' : 'FALSE');
      sh.getRange(i + 1, idx.AuctionBuyer + 1).setValue(sold ? buyer : '');
      sh.getRange(i + 1, idx.AuctionSoldPrice + 1).setValue(sold ? soldPrice : '');
      if (idx.AuctionSoldAt !== undefined) sh.getRange(i + 1, idx.AuctionSoldAt + 1).setValue(sold ? new Date() : '');
      invalidateDisposedAssetStatusCache_(); // ล้างแคช getAuctionSoldAssetIdMap_ ที่ getWriteOffs_ ใช้โชว์ป้าย "ขายแล้ว"
      // Tag ต้องตามสถานะที่คำนวณสดใหม่หลังเปลี่ยน AuctionSold (ดู computeDisposalData_ — "ขายแล้ว" ทับ "ตัดชำรุด" เสมอ)
      // ไม่งั้นทรัพย์สินที่เคยตัดชำรุดมาก่อนแล้ว Confirm ว่าขายผ่านประมูลได้ จะยังค้างแท็ก "ชำรุด" ต่อไปใน Dashboard/
      // รายการทรัพย์สิน ทั้งที่ขายไปแล้วจริง (เช็คใหม่ทุกครั้งทั้งตอน sold:true และ sold:false/ยกเลิก เพราะยกเลิกแล้ว
      // ทรัพย์สินต้องกลับไปแท็กตามสถานะเดิมของมัน ไม่ใช่ตั้งค่าคงที่)
      setAssetsTag_([assetId], tagForDisposedStatus_(getDisposedAssetStatus_()[assetId]));
      logActivity_('', 'ADMIN_SET_AUCTION_SOLD', 'admin', (sold ? ('ทำเครื่องหมายทรัพย์สิน ' + assetId + ' ขายแล้ว ผู้ประมูลได้ ' + buyer + ' ราคา ' + soldPrice) : ('ยกเลิกเครื่องหมายขายแล้วของทรัพย์สิน ' + assetId)));
      return { ok: true };
    }
  }
  // ไม่พบแถวคู่กันในชีต Assets — เป็นรายการนอกฐาน/off-listing (ไม่มีทะเบียน) บันทึกสถานะแยกไว้ในชีต AuctionOffListing แทน
  const offRes = upsertAuctionOffListing_(assetId, body.assetName || '', {
    AuctionSold: sold ? 'TRUE' : 'FALSE',
    AuctionBuyer: sold ? buyer : '',
    AuctionSoldPrice: sold ? soldPrice : '',
    AuctionSoldAt: sold ? new Date() : ''
  });
  if (!offRes.ok) return offRes;
  invalidateDisposedAssetStatusCache_();
  logActivity_('', 'ADMIN_SET_AUCTION_SOLD', 'admin', (sold ? ('ทำเครื่องหมายรายการนอกฐาน (ไม่มีทะเบียน) ' + assetId + ' ขายแล้ว ผู้ประมูลได้ ' + buyer + ' ราคา ' + soldPrice) : ('ยกเลิกเครื่องหมายขายแล้วของรายการนอกฐาน ' + assetId)));
  return { ok: true };
}

// ใบขายออกช่องทาง "ประมูล" บางใบ จริงๆ แล้วขายเสร็จสมบูรณ์ไปแล้ว (รู้ผู้ซื้อ/ราคาสุดท้ายแน่นอนตั้งแต่สร้างใบขายออก) โดย
// ไม่เคยผ่านการเปิดประมูลสาธารณะในระบบเลย (ไม่เคยติ๊ก "ส่งประมูล"/ไม่เคยมีใบประมูลยื่นราคา) — ตามดีไซน์ปกติ รายการแบบนี้
// จะค้างอยู่ที่ตาราง "คัดเลือกรายการประมูล" (รอ Admin ติ๊กส่งประมูล → รอคนประมูล → Admin กด Confirm ผู้ชนะ ถึงจะนับว่า
// ขายจบจริง) ปุ่มนี้ให้ Admin ยืนยันลัดได้เลยว่า "ขายเสร็จสมบูรณ์แล้ว" โดยดึงผู้ซื้อ/ราคาจากใบขายออกที่อนุมัติแล้วของ
// ทรัพย์สินนั้นมาปักเป็น AuctionSold ให้อัตโนมัติ (เหมือนผล adminConfirmAuctionWinner_/adminSetAuctionSold_ ปกติ)
// ไม่ต้องรอผ่านขั้นตอนประมูลสาธารณะก่อน
function adminConfirmSaleChannelCompleted_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const auctionClosedErr = requireAuctionSystemOpen_();
  if (auctionClosedErr) return auctionClosedErr;
  const assetId = String(body.assetId || '').trim();
  if (!assetId) return { ok: false, error: 'กรุณาระบุรหัสทรัพย์สิน' };
  const saleInfo = findApprovedSaleInfoForAsset_(assetId);
  if (!saleInfo) return { ok: false, error: 'ไม่พบใบขายออกที่อนุมัติแล้วของทรัพย์สินนี้' };
  const buyer = saleInfo.Buyer || 'ไม่ระบุ';
  const soldPrice = Number(saleInfo.SalePrice) || 0;
  return adminSetAuctionSold_({ password: body.password, assetId: assetId, assetName: body.assetName || '', sold: true, buyer: buyer, soldPrice: soldPrice });
}

// Admin กด "Confirm" ที่หน้าประกาศผล — ยืนยันผู้ประมูลสูงสุดปัจจุบันของรายการนี้ว่าขายแล้ว (เท่ากับ adminSetAuctionSold_
// แต่ auto-fill ชื่อ/ราคาจากผู้ชนะรอบล่าสุดให้อัตโนมัติ ไม่ต้องพิมพ์เอง) ถ้ามีคนเสนอราคาสูงสุดเท่ากันหลายคน (เสมอ) ต้องให้ Admin
// ไปแก้ไขราคาในใบประมูลให้ต่างกันก่อน ยืนยันตรงนี้ไม่ได้ เพราะไม่รู้ว่าจะระบุชื่อผู้ซื้อเป็นใครในบันทึกขายแล้ว
// body.round: รอบที่ต้องการ Confirm (ไม่ระบุ = รอบปัจจุบัน) — รองรับ Confirm รายการของรอบที่ปิดไปแล้วด้วย เพื่อให้ Admin
// ยืนยันผู้ประมูลได้ย้อนหลังได้โดยไม่ต้องผ่านฟอร์ม "บันทึกขายนอกระบบ"
function adminConfirmAuctionWinner_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const auctionClosedErr = requireAuctionSystemOpen_();
  if (auctionClosedErr) return auctionClosedErr;
  const assetId = String(body.assetId || '').trim();
  if (!assetId) return { ok: false, error: 'กรุณาระบุรหัสทรัพย์สิน' };
  const round = body.round != null && body.round !== '' ? (parseInt(body.round, 10) || getAuctionCurrentRound_()) : getAuctionCurrentRound_();

  const winner = buildAuctionWinnersList_(round).find(w => w.AssetID === assetId);
  if (!winner || !winner.BidderName) return { ok: false, error: 'ยังไม่มีผู้ประมูลในรอบนี้ ไม่สามารถยืนยันได้' };
  if (winner.BidderName.indexOf(',') !== -1) {
    return { ok: false, error: 'มีผู้เสนอราคาสูงสุดเท่ากันหลายคน (' + winner.BidderName + ') กรุณาแก้ไขราคาในใบประมูลให้ต่างกันก่อนยืนยัน' };
  }

  return adminSetAuctionSold_({ password: body.password, assetId: assetId, assetName: winner.AssetName, sold: true, buyer: winner.BidderName, soldPrice: winner.MaxPrice });
}

// Admin กด "CC" ที่หน้าประกาศผล — ยกเลิก/ไม่ยอมรับราคาผู้ประมูลได้ปัจจุบันของรายการนี้ เข้าสถานะ "ประมูลใหม่": ใบประมูลเดิมที่เคย
// ยื่นมาแล้วยังเก็บไว้เป็นประวัติในชีต AuctionBidItems/AuctionBids ตามเดิม (ไม่ลบ) แต่จะไม่ถูกนับเป็นผู้ประมูลได้/ราคาปัจจุบันอีก
// ต่อไป (ทั้งที่หน้าประกาศผลและ Employee Live — ดู getValidAuctionBidItems_) จนกว่าจะมีผู้เสนอราคาใหม่เข้ามาหลังจากนี้
function adminCancelAuctionWinner_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const auctionClosedErr = requireAuctionSystemOpen_();
  if (auctionClosedErr) return auctionClosedErr;
  const assetId = String(body.assetId || '').trim();
  if (!assetId) return { ok: false, error: 'กรุณาระบุรหัสทรัพย์สิน' };

  const sh = getSS_().getSheetByName(SHEETS.ASSETS);
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  if (idx.AuctionCancelledAt === undefined) {
    return { ok: false, error: 'ไม่พบคอลัมน์ AuctionCancelledAt ในชีต Assets กรุณาให้ Admin รันฟังก์ชัน setup() ใหม่ใน Apps Script ก่อน' };
  }
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.AssetID]) === assetId) {
      sh.getRange(i + 1, idx.AuctionCancelledAt + 1).setValue(new Date());
      logActivity_('', 'ADMIN_CANCEL_AUCTION_WINNER', 'admin', 'ยกเลิกผลผู้ประมูลได้เดิมของทรัพย์สิน ' + assetId + ' เข้าสถานะประมูลใหม่ (CC)');
      return { ok: true };
    }
  }
  // ไม่พบแถวคู่กันในชีต Assets — เป็นรายการนอกฐาน/off-listing (ไม่มีทะเบียน) บันทึกสถานะแยกไว้ในชีต AuctionOffListing แทน
  const winner = buildAuctionWinnersList_(getAuctionCurrentRound_()).find(w => w.AssetID === assetId);
  const offRes = upsertAuctionOffListing_(assetId, (winner && winner.AssetName) || body.assetName || '', { AuctionCancelledAt: new Date() });
  if (!offRes.ok) return offRes;
  logActivity_('', 'ADMIN_CANCEL_AUCTION_WINNER', 'admin', 'ยกเลิกผลผู้ประมูลได้เดิมของรายการนอกฐาน (ไม่มีทะเบียน) ' + assetId + ' เข้าสถานะประมูลใหม่ (CC)');
  return { ok: true };
}

// รายการที่แสดงจริงในหน้า "ประมูลขาย" สาธารณะ — เฉพาะทรัพย์สินที่ Admin ติ๊กส่งประมูลไว้ และยังไม่มีคนประมูลได้ (AuctionSold)
// ฟังก์ชันดิบนี้ไม่มีการเช็คสิทธิ์ ใช้เรียกจากภายในระบบเท่านั้น (เช่น getAuctionBidLiveSummary_, sendAuctionSummaryEmail_,
// หน้า "Live ประมูล"/"คัดเลือกรายการประมูล" ฝั่ง admin) — action ที่ doGet เปิดให้เรียกตรงจากสาธารณะ ให้ผ่าน
// getAuctionListingPublic_() ด้านล่างแทน ซึ่งเป็นจุดเดียวที่เช็คสวิตช์ "หน้าประมูลขายแบบสาธารณะ"
function getAuctionListing_() {
  const disposed = getDisposedAssetStatus_();
  const saleAuctionChannel = getSaleAuctionChannelMap_();
  const rows = getAssetsRaw_();
  const biddedAssetIds = getBiddedAssetIdSet_(rows);
  return rows
    .filter(r => {
      const status = disposed[String(r.AssetID)];
      const eligible = status === 'WrittenOff' || (status === 'Sold' && saleAuctionChannel[String(r.AssetID)]);
      return eligible && String(r.SendToAuction).toLowerCase() === 'true' && String(r.AuctionSold).toLowerCase() !== 'true';
    })
    .map(r => ({
      AssetID: r.AssetID,
      AssetName: r.AssetName,
      Department: r.Department,
      Custodian: r.Custodian || '',
      Location: r.Location || '',
      DisplayImage: r.DisplayImage,
      BookValue: r.BookValue || 0,
      AssetStatus: disposed[String(r.AssetID)],
      ReferencePrice: computeEffectiveReferencePrice_(r.AuctionReferencePrice, r.BookValue),
      InterestCount: parseInt(r.AuctionInterestCount, 10) || 0,
      HasBids: biddedAssetIds.has(String(r.AssetID))
    }));
}

// จุดเดียวที่ action='getAuctionListing' จาก doGet เรียกถึง — บังคับเช็คสวิตช์ "หน้าประมูลขายแบบสาธารณะ" จริง
// (auctionPublicEnabled) และสวิตช์ "แสดงปุ่มเข้าดูรายการสินค้า" (showListing) ก่อนคืนข้อมูล ถ้าปิดสวิตช์ใดสวิตช์หนึ่งไว้
// ผู้เข้าชมที่ไม่ได้ล็อกอินจะไม่เห็นรายการเลย แต่พนักงาน/Admin ที่ล็อกอินอยู่ (มีรหัสผ่านผู้ใช้ที่ถูกต้อง ไม่จำกัด role)
// ยังเข้าดูได้ตามปกติเสมอ ไม่ต้องพึ่งสวิตช์นี้
// คนละเรื่องกับ "Live ประมูล" (getAuctionBidLiveSummaryPublic_) ซึ่งมีสวิตช์ของตัวเองแยกต่างหาก (showLive)
function getAuctionListingPublic_(password) {
  if (!getAuctionPublicEnabled_() && !isValidUserPassword_(password)) {
    return { ok: false, error: 'หน้าประมูลขายสาธารณะยังไม่เปิดใช้งาน กรุณาเข้าสู่ระบบ' };
  }
  if (!getAuctionIntroButtonsSettings_().showListing && !isValidUserPassword_(password)) {
    return { ok: false, error: 'ยังไม่เปิดให้ดูรายการสินค้าในขณะนี้ กรุณาเข้าสู่ระบบ' };
  }
  return { ok: true, data: getAuctionListing_() };
}

// รายการทรัพย์สินที่ขายผ่านประมูลสำเร็จแล้ว (AuctionSold=true) — แยกแท็บต่างหากจาก "รายการเปิดประมูล" ในหน้าประมูลขาย
// เพื่อให้ยังดูประวัติราคาที่ขายได้/ผู้ประมูลได้ย้อนหลังได้ แม้จะหลุดจากรายการที่เปิดประมูลอยู่แล้วก็ตาม
// อ่านได้โดยไม่ต้องรหัสผ่านตั้งใจ เปิดดูได้โดยไม่ต้องล็อกอินเหมือนรายการเปิดประมูล
function getAuctionSoldListing_() {
  const disposed = getDisposedAssetStatus_();
  const rows = getAssetsRaw_();
  return rows
    .filter(r => {
      const status = disposed[String(r.AssetID)];
      // เดิมเช็ค saleAuctionChannel (getSaleAuctionChannelMap_) ประกอบด้วยสำหรับกรณี status==='Sold' แต่ map นั้นมา
      // จากการไล่ใบขายออกที่อนุมัติแล้วเท่านั้น ทรัพย์สินที่ขายผ่านประมูลได้จริงโดยไม่เคยมีใบขายออกมาก่อนเลย (Admin
      // สร้างใบประมูล/Confirm ตรงๆ ผ่าน adminCreateAuctionBid_) จะไม่อยู่ใน map นั้น ทำให้ตกหล่นไม่โผล่ในตารางนี้ทั้งที่
      // ขายผ่านประมูลจริง (บั๊กที่พบจริง: CA-00-56-030) — AuctionSold=true ที่เช็คคู่ด้านล่างอยู่แล้วเป็นสัญญาณที่เชื่อถือ
      // ได้เพียงพอว่าขายผ่านประมูลจริง ไม่ต้องเช็ค saleAuctionChannel ซ้ำอีก
      const eligible = status === 'WrittenOff' || status === 'Sold';
      return eligible && String(r.AuctionSold).toLowerCase() === 'true';
    })
    .map(r => ({
      AssetID: r.AssetID,
      AssetName: r.AssetName,
      Department: r.Department,
      DisplayImage: r.DisplayImage,
      BookValue: r.BookValue || 0,
      AssetStatus: disposed[String(r.AssetID)],
      ReferencePrice: computeEffectiveReferencePrice_(r.AuctionReferencePrice, r.BookValue),
      AuctionBuyer: r.AuctionBuyer || '',
      AuctionSoldPrice: r.AuctionSoldPrice || 0,
      AuctionSoldAt: r.AuctionSoldAt || ''
    }))
    .sort((a, b) => new Date(b.AuctionSoldAt) - new Date(a.AuctionSoldAt));
}

// รายการทรัพย์สินที่ขายออกโดยตรง (ช่องทาง "ขาย" ปกติ ไม่ใช่ประมูล) และ Admin กดยืนยัน "ขายแล้ว" แล้ว (SaleConfirmedAt
// — ดู adminConfirmSale_) แสดงคู่กับ getAuctionSoldListing_ ในหน้า "ทรัพย์สินที่ขายแล้ว" แยกเป็นกลุ่ม "ขาย"
// ต่างหากจากกลุ่ม "ขายจากการประมูล" — อ่านได้โดยไม่ต้องรหัสผ่านตั้งใจ เปิดดูได้เหมือนรายการขายผ่านประมูล
function getDirectSoldListing_() {
  const saleDocSh = getSS_().getSheetByName(SHEETS.SALES);
  const saleDocValues = saleDocSh.getDataRange().getValues();
  const saleDocIdx = indexMap_(saleDocValues.shift());
  const confirmedSaleDocs = {};
  saleDocValues.forEach(r => {
    if (r[saleDocIdx.Status] === STATUS.APPROVED && String(r[saleDocIdx.Channel]) !== 'ประมูล' && r[saleDocIdx.SaleConfirmedAt]) {
      confirmedSaleDocs[String(r[saleDocIdx.SaleID])] = {
        buyer: String(r[saleDocIdx.Buyer] || ''),
        confirmedAt: r[saleDocIdx.SaleConfirmedAt]
      };
    }
  });

  const saleItemSh = getSS_().getSheetByName(SHEETS.SALE_ITEMS);
  const saleItemValues = saleItemSh.getDataRange().getValues();
  const saleItemIdx = indexMap_(saleItemValues.shift());
  const infoByAsset = {};
  saleItemValues.forEach(r => {
    const voided = saleItemIdx.Voided !== undefined && String(r[saleItemIdx.Voided]).toLowerCase() === 'true';
    if (voided) return;
    const doc = confirmedSaleDocs[String(r[saleItemIdx.SaleID])];
    if (!doc) return;
    infoByAsset[String(r[saleItemIdx.AssetID])] = {
      buyer: doc.buyer,
      soldAt: doc.confirmedAt,
      salePrice: parseFloat(r[saleItemIdx.SalePrice]) || 0
    };
  });

  const assetById = {};
  getAssetsRaw_().forEach(a => { assetById[String(a.AssetID)] = a; });

  return Object.keys(infoByAsset)
    .map(assetId => {
      const asset = assetById[assetId] || {};
      const info = infoByAsset[assetId];
      return {
        AssetID: assetId,
        AssetName: asset.AssetName || '',
        Department: asset.Department || '',
        DisplayImage: asset.DisplayImage || '',
        BookValue: asset.BookValue || 0,
        Buyer: info.buyer,
        SalePrice: info.salePrice,
        SoldAt: info.soldAt
      };
    })
    .sort((a, b) => new Date(b.SoldAt) - new Date(a.SoldAt));
}

// รวบรวมรหัสทรัพย์สินที่มีผู้ยื่นประมูลที่ "ยังมีผล" อยู่อย่างน้อย 1 ราย (ดู getValidAuctionBidItems_ — ไม่นับรอบที่ถูก
// CC/ยกเลิกไปแล้ว) ใช้ติดแท็ก "มีผู้ประมูลแล้ว" ในหน้าประมูลขายหลัก โดยไม่ต้องเปิดดูราคา/ชื่อผู้ยื่น
// (ต่างจากแท็บ Employee Live ที่เห็นราคาสูงสุดได้)
// assetsRaw (ถ้าระบุ) = ชุดข้อมูล getAssetsRaw_() ที่ผู้เรียกอ่านไว้แล้ว ส่งต่อให้ getValidAuctionBidItems_ ใช้ซ้ำ
// กันไม่ให้อ่านชีต Assets ซ้ำสองรอบในคำขอเดียว (ดู getAssetListBundle_/getAuctionListing_) — ไม่ระบุ = อ่านเองตามเดิม
function getBiddedAssetIdSet_(assetsRaw) {
  const set = new Set();
  getValidAuctionBidItems_(getAuctionCurrentRound_(), assetsRaw).forEach(it => set.add(it.assetId));
  return set;
}

// ราคากลาง: ใช้ค่าที่ Admin ระบุไว้ตรงๆ ถ้ามี ถ้ายังไม่ได้ระบุ ให้ดึงตามช่วงราคากลาง (getAuctionPriceBrackets_)
// จากมูลค่าตามบัญชีของทรัพย์สินแทน — ตรรกะเดียวกับ effectiveReferencePrice()/suggestedReferencePrice() ฝั่งหน้าเว็บ
// (หน้าประมูลขายคำนวณเองอยู่แล้วที่ฝั่ง client แต่จุดอื่น เช่น Employee Live และอีเมลต่างๆ ต้องได้ค่าที่คำนวณแล้วจาก server)
function computeEffectiveReferencePrice_(explicitPrice, bookValue) {
  const explicit = parseFloat(explicitPrice);
  if (!isNaN(explicit) && explicit !== 0) return explicit;
  const bv = parseFloat(bookValue) || 0;
  const bracket = getAuctionPriceBrackets_().find(b => bv > b.min && (b.max == null || bv <= b.max));
  return (bracket && bracket.defaultPrice != null) ? bracket.defaultPrice : 0;
}

// ผู้เข้าชมหน้าประมูลขาย (ไม่ต้องล็อกอิน) กด "สนใจ" ทรัพย์สินรายการหนึ่ง — เพิ่มตัวนับ AuctionInterestCount ทีละ 1
// ไม่ต้องใช้รหัสผ่านตั้งใจ เพราะเป็นฟีเจอร์สาธารณะ ล็อกด้วย withLock_ กันหลายคนกดพร้อมกันแล้วนับตกหล่น
// ฝั่งหน้าเว็บกันกดซ้ำจากเบราว์เซอร์เดียวกันด้วย localStorage (ไม่ใช่การยืนยันตัวตนที่รัดกุม แค่กันสแปมเบื้องต้น)
function markAuctionInterest_(body) {
  const assetId = String(body.assetId || '').trim();
  if (!assetId) return { ok: false, error: 'กรุณาระบุรหัสทรัพย์สิน' };
  return withLock_(() => {
    const sh = getSS_().getSheetByName(SHEETS.ASSETS);
    const values = sh.getDataRange().getValues();
    const idx = indexMap_(values[0]);
    if (idx.AuctionInterestCount === undefined) {
      return { ok: false, error: 'ไม่พบคอลัมน์ AuctionInterestCount ในชีต Assets กรุณาให้ Admin รันฟังก์ชัน setup() ใหม่ใน Apps Script ก่อน' };
    }
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][idx.AssetID]) === assetId) {
        const next = (parseInt(values[i][idx.AuctionInterestCount], 10) || 0) + 1;
        sh.getRange(i + 1, idx.AuctionInterestCount + 1).setValue(next);
        return { ok: true, data: { count: next } };
      }
    }
    return { ok: false, error: 'ไม่พบทรัพย์สินนี้' };
  });
}

// ============================================================
// AUCTION ROUND — รองรับการประมูลหลายรอบ (เช่น รอบ 1 ปิดแล้ว รายการที่ยังไม่ขายให้ Admin เลือกเข้ารอบ 2 เอง)
// ใบประมูลทุกใบที่บันทึกใหม่จะถูกประทับเลขรอบปัจจุบันไว้เสมอ (ดู adminCreateAuctionBid_) ใช้แยกผลประมูลรายรอบ
// ที่หน้าประกาศผล (มีตัวกรองรอบ) และกันไม่ให้ราคาจากรอบเก่ามานับรวมเป็นผู้ประมูลได้/มีผู้ประมูลแล้วของรอบใหม่
// ============================================================
const AUCTION_CURRENT_ROUND_PROP = 'AUCTION_CURRENT_ROUND';
const AUCTION_ROUND_STARTED_AT_PROP = 'AUCTION_ROUND_STARTED_AT';
const AUCTION_LAST_ROUND_REMOVED_IDS_PROP = 'AUCTION_LAST_ROUND_REMOVED_IDS'; // JSON array ของ AssetID ที่ถูกถอดออกตอนปิดรอบล่าสุด ใช้คืนค่าตอน "ยกเลิกเริ่มรอบใหม่"
function getAuctionCurrentRound_() {
  const v = parseInt(PropertiesService.getScriptProperties().getProperty(AUCTION_CURRENT_ROUND_PROP), 10);
  return (v && v > 0) ? v : 1;
}

// currentRound + roundStartedAt (เวลาที่ Admin กด "ปิดรอบและเริ่มรอบใหม่" ล่าสุด, ว่าง = ยังไม่เคยปิดรอบเลยตั้งแต่ใช้
// ฟีเจอร์นี้ ยังเป็นรอบ 1 มาตั้งแต่ต้น) — หน้าประมูลขายใช้แสดงแถบประกาศ "เริ่มรอบใหม่แล้ว" ให้คนเห็นชัดเจน
function getAuctionRoundInfo_() {
  return {
    currentRound: getAuctionCurrentRound_(),
    roundStartedAt: PropertiesService.getScriptProperties().getProperty(AUCTION_ROUND_STARTED_AT_PROP) || ''
  };
}

// แปลงค่า round ที่ frontend ส่งมาเป็นตัวกรองที่ใช้จริงใน buildAuctionWinnersList_/getValidAuctionBidItems_:
// 'all' = ไม่กรอง (ดูทุกรอบ), ไม่ส่งมา/ค่าไม่ถูกต้อง = default เป็นรอบปัจจุบัน, เลขรอบ = กรองเฉพาะรอบนั้น
function resolveAuctionRoundFilter_(roundParam) {
  if (roundParam === 'all') return null;
  const n = parseInt(roundParam, 10);
  if (n > 0) return n;
  return getAuctionCurrentRound_();
}

// Admin กด "ปิดรอบและเริ่มรอบใหม่" — ถอดรายการที่ยังไม่ขาย (SendToAuction=true แต่ยัง AuctionSold ไม่ true) ออกจาก
// รายการเปิดประมูลทั้งหมดก่อน (กลับไปอยู่ในรายการ "คัดเลือกรายการประมูล" ให้ Admin เลือกเข้ารอบใหม่เองทีละรายการ ไม่ auto
// carry-over) แล้วขยับเลขรอบปัจจุบันขึ้น 1 — ใบประมูลที่บันทึกหลังจากนี้นับเป็นรอบใหม่ทันที ส่วนใบประมูล/ผลของรอบเก่า
// ยังเก็บไว้เป็นประวัติครบ ดูย้อนหลังได้ที่หน้าประกาศผล (เลือกตัวกรองรอบ)
function adminStartNewAuctionRound_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const auctionClosedErr = requireAuctionSystemOpen_();
  if (auctionClosedErr) return auctionClosedErr;
  const currentRound = getAuctionCurrentRound_();
  const nextRound = currentRound + 1;

  const sh = getSS_().getSheetByName(SHEETS.ASSETS);
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  let removedCount = 0;
  const removedAssetIds = [];
  if (idx.SendToAuction !== undefined && idx.AuctionSold !== undefined) {
    for (let i = 1; i < values.length; i++) {
      const sendToAuction = String(values[i][idx.SendToAuction]).toLowerCase() === 'true';
      const auctionSold = String(values[i][idx.AuctionSold]).toLowerCase() === 'true';
      if (sendToAuction && !auctionSold) {
        sh.getRange(i + 1, idx.SendToAuction + 1).setValue('FALSE');
        removedAssetIds.push(String(values[i][idx.AssetID]));
        removedCount++;
      }
    }
  }

  const props = PropertiesService.getScriptProperties();
  props.setProperty(AUCTION_CURRENT_ROUND_PROP, String(nextRound));
  props.setProperty(AUCTION_ROUND_STARTED_AT_PROP, new Date().toISOString());
  props.setProperty(AUCTION_LAST_ROUND_REMOVED_IDS_PROP, JSON.stringify(removedAssetIds));
  invalidateDisposedAssetStatusCache_();
  logActivity_('', 'ADMIN_START_AUCTION_ROUND', 'admin', 'ปิดรอบประมูลที่ ' + currentRound + ' และเริ่มรอบที่ ' + nextRound + ' (ถอดรายการที่ยังไม่ขาย ' + removedCount + ' รายการออกจากรายการเปิดประมูล รอ Admin เลือกเข้ารอบใหม่)');
  return { ok: true, data: { previousRound: currentRound, currentRound: nextRound, removedCount: removedCount } };
}

// Admin กด "ยกเลิกเริ่มรอบใหม่" (เผื่อกดปิดรอบผิด) — ย้อนกลับ adminStartNewAuctionRound_ ครั้งล่าสุด: คืนค่า
// SendToAuction=TRUE ให้รายการที่เพิ่งถูกถอดออก (เก็บรายชื่อไว้ใน AUCTION_LAST_ROUND_REMOVED_IDS_PROP ตอนปิดรอบ)
// แล้วลดเลขรอบปัจจุบันกลับ 1 — บล็อกไม่ให้ยกเลิกถ้ามีการบันทึกใบประมูลเข้ารอบปัจจุบันไปแล้ว (เพราะใบประมูลเหล่านั้น
// จะกลายเป็นของรอบที่ไม่มีอยู่จริงอีกต่อไป) และยกเลิกได้แค่ "ครั้งล่าสุด" เท่านั้น (ไม่รองรับย้อนหลายรอบพร้อมกัน)
function adminUndoStartAuctionRound_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const auctionClosedErr = requireAuctionSystemOpen_();
  if (auctionClosedErr) return auctionClosedErr;
  const currentRound = getAuctionCurrentRound_();
  if (currentRound <= 1) return { ok: false, error: 'ยังไม่เคยกด "ปิดรอบและเริ่มรอบใหม่" ไม่มีอะไรให้ยกเลิก' };

  const bidSh = getSS_().getSheetByName(SHEETS.AUCTION_BIDS);
  const bidValues = bidSh.getDataRange().getValues();
  const bidIdx = indexMap_(bidValues[0]);
  let bidsInCurrentRound = 0;
  if (bidIdx.Round !== undefined) {
    for (let i = 1; i < bidValues.length; i++) {
      if (parseInt(bidValues[i][bidIdx.Round], 10) === currentRound) bidsInCurrentRound++;
    }
  }
  if (bidsInCurrentRound > 0) {
    return { ok: false, error: 'มีการบันทึกใบประมูลเข้ารอบที่ ' + currentRound + ' แล้ว ' + bidsInCurrentRound + ' ใบ ไม่สามารถยกเลิกเริ่มรอบใหม่ได้ (ต้องลบใบประมูลเหล่านั้นก่อน)' };
  }

  const props = PropertiesService.getScriptProperties();
  const removedAssetIds = JSON.parse(props.getProperty(AUCTION_LAST_ROUND_REMOVED_IDS_PROP) || '[]');
  const sh = getSS_().getSheetByName(SHEETS.ASSETS);
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  let restoredCount = 0;
  if (idx.SendToAuction !== undefined && idx.AuctionSold !== undefined && removedAssetIds.length) {
    const idSet = new Set(removedAssetIds);
    for (let i = 1; i < values.length; i++) {
      const auctionSold = String(values[i][idx.AuctionSold]).toLowerCase() === 'true';
      if (idSet.has(String(values[i][idx.AssetID])) && !auctionSold) {
        sh.getRange(i + 1, idx.SendToAuction + 1).setValue('TRUE');
        restoredCount++;
      }
    }
  }

  const previousRound = currentRound - 1;
  props.setProperty(AUCTION_CURRENT_ROUND_PROP, String(previousRound));
  if (previousRound <= 1) props.deleteProperty(AUCTION_ROUND_STARTED_AT_PROP);
  props.deleteProperty(AUCTION_LAST_ROUND_REMOVED_IDS_PROP);
  invalidateDisposedAssetStatusCache_();
  logActivity_('', 'ADMIN_UNDO_START_AUCTION_ROUND', 'admin', 'ยกเลิกการเริ่มรอบที่ ' + currentRound + ' กลับไปเป็นรอบที่ ' + previousRound + ' (คืนรายการเปิดประมูล ' + restoredCount + ' รายการ)');
  return { ok: true, data: { previousRound: currentRound, currentRound: previousRound, restoredCount: restoredCount } };
}

// Admin รวมรอบประมูล 2 รอบเข้าด้วยกัน (เช่น กด "ปิดรอบและเริ่มรอบใหม่" ไปแล้วแต่ภายหลังอยากรวมกลับเป็นรอบเดียว และ
// adminUndoStartAuctionRound_ ใช้ไม่ได้แล้วเพราะมีการบันทึกใบประมูลเข้ารอบใหม่ไปแล้ว) — ย้ายใบประมูลทั้งหมดของ
// "รอบต้นทาง" (fromRound) ไปเป็นของ "รอบปลายทาง" (toRound) โดย:
// 1) เปลี่ยนคอลัมน์ Round ของทุกใบประมูลในรอบต้นทางเป็นรอบปลายทาง
// 2) ตัด "รายการซ้ำ" — กรณีทรัพย์สินชิ้นเดียวกันมีผู้ยื่นคนเดียวกันยื่นราคาไว้ทั้ง 2 รอบเดิม (ก่อนรวม) จะเหลือไว้
//    แค่ใบที่ราคาสูงสุด ลบรายการที่ราคาต่ำกว่าทิ้ง (ผู้ยื่นคนละคนสำหรับทรัพย์สินเดียวกัน ไม่ถือเป็นรายการซ้ำ — ยัง
//    เก็บไว้ทั้งคู่ตามปกติ ราคาสูงสุดชนะเหมือนเดิมอยู่แล้วโดยไม่ต้องตัดอะไร)
// 3) ถ้า "รอบปัจจุบัน" ของระบบตรงกับรอบต้นทาง ให้ปรับกลับไปเป็นรอบปลายทาง พร้อมคืนสถานะ "ส่งประมูล" ให้ทรัพย์สินที่
//    เคยถูกถอดออกตอนกด "ปิดรอบและเริ่มรอบใหม่" ครั้งนั้น (เหมือนที่ adminUndoStartAuctionRound_ ทำ)
function adminMergeAuctionRounds_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const auctionClosedErr = requireAuctionSystemOpen_();
  if (auctionClosedErr) return auctionClosedErr;
  const fromRound = parseInt(body.fromRound, 10);
  const toRound = parseInt(body.toRound, 10);
  if (!fromRound || fromRound <= 0 || !toRound || toRound <= 0 || fromRound === toRound) {
    return { ok: false, error: 'กรุณาระบุรอบต้นทาง/ปลายทางให้ถูกต้อง (ต้องเป็นคนละรอบกัน)' };
  }

  const bidSh = getSS_().getSheetByName(SHEETS.AUCTION_BIDS);
  const bidValues = bidSh.getDataRange().getValues();
  const bidIdx = indexMap_(bidValues[0]);
  if (bidIdx.Round === undefined) {
    return { ok: false, error: 'ไม่พบคอลัมน์ Round ในชีต AuctionBids กรุณาให้ Admin รันฟังก์ชัน setup() ใหม่ก่อน' };
  }

  // เก็บผู้ยื่น + รอบเดิม (ก่อนย้าย) ของทุกใบประมูลไว้ก่อน ใช้หารายการซ้ำข้ามรอบในขั้นตอนถัดไป
  const bidderById = {};
  const originalRoundById = {};
  const rowsToReassign = [];
  for (let i = 1; i < bidValues.length; i++) {
    const bidId = String(bidValues[i][bidIdx.BidID]);
    bidderById[bidId] = String(bidValues[i][bidIdx.BidderName] || '');
    const round = bidValues[i][bidIdx.Round] ? (parseInt(bidValues[i][bidIdx.Round], 10) || 1) : 1;
    originalRoundById[bidId] = round;
    if (round === fromRound) rowsToReassign.push(i);
  }
  if (!rowsToReassign.length) return { ok: false, error: 'ไม่พบใบประมูลในรอบที่ ' + fromRound + ' ให้รวม' };
  rowsToReassign.forEach(i => { bidSh.getRange(i + 1, bidIdx.Round + 1).setValue(toRound); });

  // ตัดรายการซ้ำข้ามรอบ: กลุ่มตามรหัสทรัพย์สิน+ชื่อผู้ยื่น เฉพาะที่เดิมอยู่คนละรอบ (fromRound/toRound) กัน
  const itemSh = getSS_().getSheetByName(SHEETS.AUCTION_BID_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemIdx = indexMap_(itemValues[0]);
  const groups = {};
  for (let i = 1; i < itemValues.length; i++) {
    const bidId = String(itemValues[i][itemIdx.BidID]);
    const origRound = originalRoundById[bidId];
    if (origRound !== fromRound && origRound !== toRound) continue;
    const assetId = String(itemValues[i][itemIdx.AssetID]);
    const key = assetId + '::' + (bidderById[bidId] || '');
    if (!groups[key]) groups[key] = [];
    groups[key].push({ rowNum: i + 1, price: parseFloat(itemValues[i][itemIdx.Price]) || 0, origRound: origRound });
  }
  const rowsToDelete = [];
  Object.keys(groups).forEach(key => {
    const items = groups[key];
    const hasFrom = items.some(it => it.origRound === fromRound);
    const hasTo = items.some(it => it.origRound === toRound);
    if (items.length < 2 || !hasFrom || !hasTo) return; // ไม่ใช่รายการซ้ำข้ามรอบจริงๆ ไม่ต้องตัด
    items.sort((a, b) => b.price - a.price); // เก็บราคาสูงสุดไว้ ลบที่เหลือ
    items.slice(1).forEach(it => rowsToDelete.push(it.rowNum));
  });
  rowsToDelete.sort((a, b) => b - a); // ลบจากแถวล่างขึ้นบน กันเลขแถวเพี้ยนระหว่างลบ
  rowsToDelete.forEach(rowNum => itemSh.deleteRow(rowNum));

  // ถ้ารอบปัจจุบันตรงกับรอบต้นทาง ให้ปรับกลับไปเป็นรอบปลายทาง พร้อมคืนสถานะ "ส่งประมูล" ให้ทรัพย์สินที่เคยถูกถอด
  // ออกตอนกด "ปิดรอบและเริ่มรอบใหม่" ครั้งนั้น (เหมือน adminUndoStartAuctionRound_) — ถ้ารอบปัจจุบันไม่ใช่รอบต้นทาง
  // (เช่น รวมรอบเก่าๆ ที่ปิดไปนานแล้วเข้าด้วยกัน) ไม่ต้องยุ่งกับรอบปัจจุบันเลย
  const currentRound = getAuctionCurrentRound_();
  let currentRoundUpdated = false;
  let restoredCount = 0;
  if (currentRound === fromRound) {
    const props = PropertiesService.getScriptProperties();
    const removedAssetIds = JSON.parse(props.getProperty(AUCTION_LAST_ROUND_REMOVED_IDS_PROP) || '[]');
    if (removedAssetIds.length) {
      const sh = getSS_().getSheetByName(SHEETS.ASSETS);
      const values = sh.getDataRange().getValues();
      const idx = indexMap_(values[0]);
      if (idx.SendToAuction !== undefined && idx.AuctionSold !== undefined) {
        const idSet = new Set(removedAssetIds);
        for (let i = 1; i < values.length; i++) {
          const auctionSold = String(values[i][idx.AuctionSold]).toLowerCase() === 'true';
          if (idSet.has(String(values[i][idx.AssetID])) && !auctionSold) {
            sh.getRange(i + 1, idx.SendToAuction + 1).setValue('TRUE');
            restoredCount++;
          }
        }
      }
    }
    props.setProperty(AUCTION_CURRENT_ROUND_PROP, String(toRound));
    props.deleteProperty(AUCTION_ROUND_STARTED_AT_PROP);
    props.deleteProperty(AUCTION_LAST_ROUND_REMOVED_IDS_PROP);
    currentRoundUpdated = true;
  }

  invalidateDisposedAssetStatusCache_();
  logActivity_('', 'ADMIN_MERGE_AUCTION_ROUNDS', 'admin', 'รวมรอบประมูลที่ ' + fromRound + ' เข้ากับรอบที่ ' + toRound + ' (' + rowsToReassign.length + ' ใบประมูล, ตัดรายการซ้ำ ' + rowsToDelete.length + ' รายการ)' + (currentRoundUpdated ? ' และปรับรอบปัจจุบันกลับเป็นรอบที่ ' + toRound + ' (คืนรายการเปิดประมูล ' + restoredCount + ' รายการ)' : ''));

  return {
    ok: true,
    data: {
      bidDocsMoved: rowsToReassign.length,
      duplicatesRemoved: rowsToDelete.length,
      currentRoundUpdated: currentRoundUpdated,
      currentRound: currentRoundUpdated ? toRound : currentRound,
      restoredCount: restoredCount
    }
  };
}

// ============================================================
// AUCTION BIDS — "Live ประมูล": Admin คีย์ใบประมูลที่ผู้ยื่นแต่ละคนส่งมา (เก็บทุกใบ/ทุกราคาที่เสนอ)
// ส่วนพนักงานทุกคนดูสรุปแบบ Live ได้ที่หน้าเดียวกัน เห็นเฉพาะราคาสูงสุดต่อรหัสสินค้า ไม่เห็นชื่อผู้ยื่น
// ราคาสูงสุดคำนวณสดจากทุกใบที่บันทึกไว้เสมอ (ดู getAuctionBidLiveSummary_) ไม่ได้เก็บแยกไว้ต่างหาก
// ============================================================

// Admin บันทึกใบประมูล 1 ใบจากผู้ยื่น 1 คน (มีได้หลายรายการสินค้าในใบเดียว) — ไม่บังคับว่ารหัสสินค้าต้องอยู่ใน
// รายการที่เปิดประมูลอยู่ตอนนี้ (เผื่อกรณีคีย์ย้อนหลัง/สินค้าถูกถอนออกไปแล้ว) ฝั่งหน้าเว็บจะดึงรายการมาช่วยเลือกให้เอง
function adminCreateAuctionBid_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const auctionClosedErr = requireAuctionSystemOpen_();
  if (auctionClosedErr) return auctionClosedErr;
  const bidderName = String(body.bidderName || '').trim();
  if (!bidderName) return { ok: false, error: 'กรุณาระบุชื่อผู้ยื่นประมูล' };
  const items = Array.isArray(body.items) ? body.items : [];
  if (!items.length) return { ok: false, error: 'ต้องมีรายการสินค้าอย่างน้อย 1 รายการ' };

  const cleanItems = [];
  const seenAssetIds = {};
  for (const it of items) {
    const assetId = String(it.assetId || '').trim();
    const price = parseFloat(it.price);
    if (!assetId) return { ok: false, error: 'กรุณาระบุรหัสสินค้าให้ครบทุกรายการ' };
    if (isNaN(price) || price < 0) return { ok: false, error: 'กรุณาระบุราคาที่เสนอให้ถูกต้อง (รหัสสินค้า ' + assetId + ')' };
    // กันคีย์รหัสสินค้าซ้ำภายในใบประมูลใบเดียวกัน (พิมพ์/แนบซ้ำโดยไม่ได้ตั้งใจ)
    if (seenAssetIds[assetId]) return { ok: false, error: 'มีรหัสสินค้า ' + assetId + ' ซ้ำกันในใบประมูลนี้ กรุณาลบรายการที่ซ้ำออกก่อนบันทึก' };
    seenAssetIds[assetId] = true;
    cleanItems.push({ assetId: assetId, assetName: String(it.assetName || ''), price: price });
  }

  return withLock_(() => {
    const currentRound = getAuctionCurrentRound_();

    // กันบันทึกซ้ำ: ผู้ยื่นประมูลคนเดียวกัน (เทียบชื่อไม่สนตัวพิมพ์เล็ก/ใหญ่และช่องว่างหัวท้าย) ยื่นประมูลรายการ
    // ทรัพย์สินชิ้นเดียวกันซ้ำอีกใบ — นับเฉพาะใบประมูลที่ "ยังมีผลอยู่ในรอบปัจจุบัน" เท่านั้น (ดู getValidAuctionBidItems_)
    // เพราะถ้ารายการนั้นถูก Admin กด CC ไปแล้ว หรือขึ้นรอบใหม่แล้ว ผู้ประมูลคนเดิมต้องยื่นใหม่ได้ตามปกติ
    const bidderKey = bidderName.toLowerCase();
    const existingAssetIdsByBidder = {};
    getValidAuctionBidItems_(currentRound).forEach(it => {
      if (String(it.bidderName || '').trim().toLowerCase() === bidderKey) existingAssetIdsByBidder[it.assetId] = true;
    });
    const dupAssetIds = cleanItems.filter(it => existingAssetIdsByBidder[it.assetId]).map(it => it.assetId);
    if (dupAssetIds.length) {
      return { ok: false, error: 'ผู้ประมูล "' + bidderName + '" เคยยื่นประมูลรหัสสินค้า ' + dupAssetIds.join(', ') + ' ไว้แล้วในรอบนี้ ไม่สามารถบันทึกซ้ำได้ (ถ้าต้องการแก้ไขราคา กรุณาลบใบประมูลเดิมก่อน)' };
    }

    const bidId = Utilities.getUuid();
    const runningNo = getNextRunningNo_('PB', SHEETS.AUCTION_BIDS);

    const sh = getSS_().getSheetByName(SHEETS.AUCTION_BIDS);
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const idx = indexMap_(headers);
    const newRow = headers.map(() => '');
    newRow[idx.BidID] = bidId;
    newRow[idx.RunningNo] = runningNo;
    newRow[idx.CreatedAt] = new Date();
    newRow[idx.BidderName] = bidderName;
    if (idx.BidderContact !== undefined) newRow[idx.BidderContact] = String(body.bidderContact || '');
    if (idx.Remark !== undefined) newRow[idx.Remark] = String(body.remark || '');
    if (idx.CreatedBy !== undefined) newRow[idx.CreatedBy] = 'admin';
    if (idx.Round !== undefined) newRow[idx.Round] = currentRound;
    sh.appendRow(newRow);

    const itemSh = getSS_().getSheetByName(SHEETS.AUCTION_BID_ITEMS);
    const itemHeaders = itemSh.getRange(1, 1, 1, itemSh.getLastColumn()).getValues()[0];
    const itemIdx = indexMap_(itemHeaders);
    const itemRows = cleanItems.map((it, i) => {
      const row = itemHeaders.map(() => '');
      row[itemIdx.BidID] = bidId;
      row[itemIdx.LineNo] = i + 1;
      row[itemIdx.AssetID] = it.assetId;
      row[itemIdx.AssetName] = it.assetName;
      row[itemIdx.Price] = it.price;
      return row;
    });
    itemSh.getRange(itemSh.getLastRow() + 1, 1, itemRows.length, itemHeaders.length).setValues(itemRows);

    logActivity_('', 'ADMIN_CREATE_AUCTION_BID', 'admin', 'บันทึกใบประมูล ' + runningNo + ' จาก ' + bidderName + ' (' + cleanItems.length + ' รายการ)');
    return { ok: true, data: { bidId: bidId, runningNo: runningNo } };
  });
}

// Admin ลบใบประมูลทั้งใบ (แก้ไขรายการคีย์ผิด) — ลบทั้งแถวหลักและรายการสินค้าในใบนั้นทั้งหมด
function adminDeleteAuctionBid_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const auctionClosedErr = requireAuctionSystemOpen_();
  if (auctionClosedErr) return auctionClosedErr;
  const bidId = String(body.bidId || '').trim();
  if (!bidId) return { ok: false, error: 'กรุณาระบุใบประมูลที่ต้องการลบ' };

  const sh = getSS_().getSheetByName(SHEETS.AUCTION_BIDS);
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  let rowNum = -1, bidderName = '', runningNo = '';
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.BidID]) === bidId) {
      rowNum = i + 1;
      bidderName = values[i][idx.BidderName];
      runningNo = values[i][idx.RunningNo];
      break;
    }
  }
  if (rowNum === -1) return { ok: false, error: 'ไม่พบใบประมูลนี้' };
  sh.deleteRow(rowNum);

  const itemSh = getSS_().getSheetByName(SHEETS.AUCTION_BID_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemIdx = indexMap_(itemValues[0]);
  for (let i = itemValues.length - 1; i >= 1; i--) {
    if (String(itemValues[i][itemIdx.BidID]) === bidId) itemSh.deleteRow(i + 1);
  }

  logActivity_('', 'ADMIN_DELETE_AUCTION_BID', 'admin', 'ลบใบประมูล ' + runningNo + ' ของ ' + bidderName);
  return { ok: true };
}

// แก้ไขราคาที่เสนอของรายการสินค้า 1 รายการในใบประมูล (ระบุด้วย BidID+LineNo) — แก้คีย์ผิดได้โดยไม่ต้องลบทั้งใบ
function adminUpdateAuctionBidItem_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const auctionClosedErr = requireAuctionSystemOpen_();
  if (auctionClosedErr) return auctionClosedErr;
  const bidId = String(body.bidId || '').trim();
  const lineNo = parseInt(body.lineNo, 10);
  const price = parseFloat(body.price);
  if (!bidId || isNaN(lineNo)) return { ok: false, error: 'ข้อมูลรายการไม่ถูกต้อง' };
  if (isNaN(price) || price < 0) return { ok: false, error: 'กรุณาระบุราคาที่เสนอให้ถูกต้อง' };

  const sh = getSS_().getSheetByName(SHEETS.AUCTION_BID_ITEMS);
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.BidID]) === bidId && Number(values[i][idx.LineNo]) === lineNo) {
      sh.getRange(i + 1, idx.Price + 1).setValue(price);
      logActivity_('', 'ADMIN_UPDATE_AUCTION_BID_ITEM', 'admin', 'แก้ไขราคาที่เสนอในใบประมูล ' + bidId + ' รายการที่ ' + lineNo + ' เป็น ' + price);
      return { ok: true };
    }
  }
  return { ok: false, error: 'ไม่พบรายการนี้' };
}

// ลบรายการสินค้า 1 รายการออกจากใบประมูล (ไม่ลบทั้งใบ) — ใช้แก้ไขตอนคีย์ผิดแค่บางรายการในใบที่มีหลายรายการ
function adminDeleteAuctionBidItem_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const auctionClosedErr = requireAuctionSystemOpen_();
  if (auctionClosedErr) return auctionClosedErr;
  const bidId = String(body.bidId || '').trim();
  const lineNo = parseInt(body.lineNo, 10);
  if (!bidId || isNaN(lineNo)) return { ok: false, error: 'ข้อมูลรายการไม่ถูกต้อง' };

  const sh = getSS_().getSheetByName(SHEETS.AUCTION_BID_ITEMS);
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.BidID]) === bidId && Number(values[i][idx.LineNo]) === lineNo) {
      sh.deleteRow(i + 1);
      logActivity_('', 'ADMIN_DELETE_AUCTION_BID_ITEM', 'admin', 'ลบรายการสินค้าในใบประมูล ' + bidId + ' รายการที่ ' + lineNo);
      return { ok: true };
    }
  }
  return { ok: false, error: 'ไม่พบรายการนี้' };
}

// ประกอบรายการใบประมูลทั้งหมดพร้อมรายการสินค้าในแต่ละใบ (เรียงใหม่สุดก่อน) — ใช้ร่วมกันทั้งฝั่ง Admin (ดูทุกฟิลด์)
// และฝั่งสาธารณะ (ดูเฉพาะฟิลด์ที่เปิดเผยได้ ดู getAuctionBidPublicList_)
function buildAuctionBidDocuments_() {
  const sh = getSS_().getSheetByName(SHEETS.AUCTION_BIDS);
  const values = sh.getDataRange().getValues();
  const headers = values.shift();
  const idx = indexMap_(headers);
  const rows = values.map(r => rowToObj_(r, idx));

  const itemSh = getSS_().getSheetByName(SHEETS.AUCTION_BID_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemHeaders = itemValues.shift();
  const itemIdx = indexMap_(itemHeaders);
  const itemsByBid = {};
  itemValues.forEach(r => {
    const bidId = String(r[itemIdx.BidID]);
    (itemsByBid[bidId] = itemsByBid[bidId] || []).push({
      LineNo: r[itemIdx.LineNo],
      AssetID: r[itemIdx.AssetID],
      AssetName: r[itemIdx.AssetName],
      Price: r[itemIdx.Price]
    });
  });
  rows.forEach(r => { r.Items = itemsByBid[String(r.BidID)] || []; });
  rows.sort((a, b) => new Date(b.CreatedAt) - new Date(a.CreatedAt));
  return rows;
}

// Admin ดูรายการใบประมูลทั้งหมด (ทุกฟิลด์ รวมเบอร์ติดต่อผู้ยื่น) — ใช้ตรวจสอบย้อนหลัง
function getAuctionBidDocuments_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  return { ok: true, data: buildAuctionBidDocuments_() };
}

// เปิด/ปิดเผยแพร่ "รายการใบประมูล" ให้สาธารณะดูได้ — Admin เปิดเองภายหลัง (เช่นหลังปิดประมูลแล้ว) เพื่อความโปร่งใส
// ให้เห็นว่าใครเสนอราคาเท่าไหร่บ้าง คนละเรื่องกับ AUCTION_PUBLIC_ENABLED_PROP ที่คุมการเข้าดูหน้าประมูลขายทั้งหน้า
const AUCTION_BID_LIST_PUBLIC_PROP = 'AUCTION_BID_LIST_PUBLIC';
function getAuctionBidListPublicEnabled_() {
  return PropertiesService.getScriptProperties().getProperty(AUCTION_BID_LIST_PUBLIC_PROP) === '1';
}
function adminSaveAuctionBidListPublicSetting_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const enabled = !!body.enabled;
  PropertiesService.getScriptProperties().setProperty(AUCTION_BID_LIST_PUBLIC_PROP, enabled ? '1' : '0');
  logActivity_('', 'ADMIN_SET_AUCTION_BID_LIST_PUBLIC', 'admin', (enabled ? 'เปิด' : 'ปิด') + 'การเผยแพร่รายการใบประมูลต่อสาธารณะ');
  return { ok: true };
}

// เวอร์ชันสาธารณะของรายการใบประมูล — ใช้ได้เฉพาะเมื่อ Admin เปิดเผยแพร่ไว้เท่านั้น ไม่ต้องรหัสผ่านโดยตั้งใจ แต่ตัดฟิลด์
// ที่ไม่ควรเปิดเผย (เบอร์ติดต่อผู้ยื่น/หมายเหตุ/BidID ภายใน) ออก เหลือแค่ชื่อผู้ยื่นและรายการที่เสนอราคา
function getAuctionBidPublicList_() {
  if (!getAuctionBidListPublicEnabled_()) return { ok: false, error: 'ยังไม่เปิดเผยแพร่รายการใบประมูลต่อสาธารณะ' };
  const rows = buildAuctionBidDocuments_().map(r => ({
    RunningNo: r.RunningNo,
    CreatedAt: r.CreatedAt,
    BidderName: r.BidderName,
    Items: r.Items
  }));
  return { ok: true, data: rows };
}

// ============================================================
// AUCTION WINNERS — "ประกาศผล": สรุปผู้ประมูลได้ (ราคาสูงสุด) ต่อรหัสสินค้า 1 รายการ "ต่อรอบ" จากทุกใบประมูลที่เคยบันทึกไว้
// (ไม่จำกัดเฉพาะรายการที่ยังเปิดประมูลอยู่ตอนนี้ ต่างจาก getAuctionBidLiveSummary_ เพราะใช้ตอนปิดประมูลแล้วก็ยังดูผลได้)
// roundFilter: เลขรอบ = กรองเฉพาะรอบนั้น, null/undefined = ทุกรอบ (แต่ละรอบที่รายการนั้นมีผู้เสนอราคาจะแยกเป็นคนละแถว)
// ============================================================
function buildAuctionWinnersList_(roundFilter) {
  const currentRound = getAuctionCurrentRound_();
  // ราคาทรัพย์สิน (ราคาซื้อ), ราคากลางประมูล และมูลค่าทางบัญชี ดึงจากชีต Assets ตามรหัสทรัพย์สิน เพื่อแนบไปกับผลประมูลได้
  const assetsRaw = getAssetsRaw_();
  const assetById = {};
  assetsRaw.forEach(a => { assetById[String(a.AssetID)] = a; });
  // สถานะ Confirm/CC ของรายการนอกฐาน/off-listing (ไม่มีทะเบียน — ไม่มีแถวในชีต Assets) เก็บแยกไว้ในชีต AuctionOffListing
  const offListingById = getAuctionOffListingMap_();

  // รวมทุกใบเสนอราคาที่ "ยังมีผล" (ไม่รวมรอบที่ถูก CC/ยกเลิกไปแล้ว — ดู getValidAuctionBidItems_) แยกกลุ่มตาม
  // "รหัสสินค้า+รอบ" ก่อน (รายการเดียวกันที่ประมูลหลายรอบ แต่ละรอบถือเป็นผลแยกกันคนละแถว) แล้วค่อยหาราคาสูงสุด +
  // รายชื่อผู้เสนอราคาสูงสุดทุกคนที่เสนอเท่ากัน (กรณีเสมอ)
  const byKey = {};
  getValidAuctionBidItems_(roundFilter != null ? roundFilter : null, assetsRaw).forEach(it => {
    const key = it.assetId + '::' + it.round;
    if (!byKey[key]) byKey[key] = { assetId: it.assetId, round: it.round, assetName: it.assetName, bids: [] };
    byKey[key].bids.push({ price: it.price, bidderName: it.bidderName });
  });

  // ถ้า Admin ถอดทรัพย์สินออกจากรายการประมูล (SendToAuction=false) และยังไม่ได้ขายผ่านประมูล (AuctionSold ไม่ใช่ true)
  // ให้หายไปจากประกาศผลด้วย เหมือนที่หายจากหน้า Live ประมูล — แต่ถ้าขายผ่านประมูลไปแล้ว (AuctionSold=true) ยังต้องคงอยู่
  // ในประกาศผลต่อไป เพราะเป็นผลลัพธ์ที่เกิดขึ้นจริงแล้ว แม้จะหลุดจากรายการที่ "กำลังเปิดประมูลอยู่" ก็ตาม — กติกานี้ใช้เฉพาะ
  // "รอบปัจจุบัน" เท่านั้น เพราะรอบที่ปิดไปแล้วทุกรายการจะถูกถอด SendToAuction ออกเป็นปกติตอนเริ่มรอบใหม่ (ดู
  // adminStartNewAuctionRound_) ไม่ถือว่าถูก "ถอดออกจากรายการ" แบบเดียวกัน ต้องยังแสดงผลของรอบนั้นครบตามประวัติจริง
  const winners = Object.keys(byKey)
    .filter(key => {
      const { assetId, round } = byKey[key];
      if (round !== currentRound) return true;
      const asset = assetById[assetId];
      // ไม่มีทรัพย์สินนี้ในชีต Assets เลย (เช่น รายการนอกฐาน/off-listing ที่ Admin คีย์บันทึกเอง) — ไม่เคยมี
      // สถานะ SendToAuction ให้ถอดตั้งแต่แรก จึงยังคงแสดงในประกาศผลต่อไปเหมือนเดิม ไม่ถือว่าถูก "ถอดออกจากรายการ"
      if (!asset) return true;
      return String(asset.SendToAuction).toLowerCase() === 'true' || String(asset.AuctionSold).toLowerCase() === 'true';
    })
    .map(key => {
      const { assetId, round, assetName, bids } = byKey[key];
      const maxPrice = Math.max.apply(null, bids.map(b => b.price));
      const topBidderNames = [];
      bids.forEach(b => {
        if (b.price === maxPrice && topBidderNames.indexOf(b.bidderName) === -1) topBidderNames.push(b.bidderName);
      });
      const asset = assetById[assetId] || offListingById[assetId] || {};
      const referencePrice = computeEffectiveReferencePrice_(asset.AuctionReferencePrice, asset.BookValue);
      return {
        AssetID: assetId, Round: round, AssetName: assetName, MaxPrice: maxPrice, BidderName: topBidderNames.join(', '), BidCount: bids.length,
        PurchasePrice: asset.PurchasePrice || '', ReferencePrice: referencePrice, BookValue: asset.BookValue || '',
        // คำนวณสำเร็จรูปไว้เสมอ (ไม่ต้องพึ่ง ReferencePrice ดิบที่อาจถูกซ่อนจากสาธารณะ — ดู maskAuctionWinnersForPublic_)
        BelowReferencePrice: referencePrice > 0 && maxPrice < referencePrice,
        Custodian: asset.Custodian || '', Location: asset.Location || '',
        DisplayImage: asset.DisplayImage || '',
        Sold: String(asset.AuctionSold).toLowerCase() === 'true',
        // มีทะเบียน = รหัสสินค้านี้มีแถวตรงกันจริงในชีต Assets (ทรัพย์สินที่ลงทะเบียนไว้ในระบบ)
        // ไม่มีทะเบียน = รายการนอกฐาน/off-listing ที่ Admin คีย์บันทึกเข้ามาเองตอนกรอกใบประมูล ไม่มีทรัพย์สินคู่กันในระบบ
        // (สถานะ Confirm/CC ของรายการเหล่านี้อ่านจาก offListingById แทน ดู getAuctionOffListingMap_)
        HasAssetRecord: !!assetById[assetId],
        OffSystemSale: false
      };
    });

  // รวมรายการ "ขายนอกระบบ" (ดู adminRecordOffSystemSale_) เข้ากับผลประมูลจริงด้วย — ทรัพย์สินตัดชำรุด/รอขายที่ขายได้
  // นอกระบบ (ไม่ผ่านการประมูลในแอปเลย) แต่ Admin ต้องการให้ไปรวมยอดเงิน/แสดงอยู่ในหน้าประกาศผลของรอบที่เลือกด้วย
  const offSystemSales = getOffSystemAuctionSales_(assetById).filter(w => roundFilter == null || w.Round === roundFilter);
  const winnersAll = winners.concat(offSystemSales);
  return winnersAll.sort((a, b) => (b.Round - a.Round) || String(a.AssetID).localeCompare(String(b.AssetID)));
}

// ทรัพย์สินที่ Admin บันทึก "ขายนอกระบบ" ไว้ (ผ่านใบขายออกที่สร้าง+อนุมัติอัตโนมัติ Channel='นอกระบบ' — ดู
// adminRecordOffSystemSale_) แปลงเป็นแถวแบบเดียวกับผลประมูลจริง เพื่อเอาไปรวมในหน้า/อีเมล "ประกาศผล" ได้
// OffSystemSale:true ใช้แยกฝั่ง frontend ไม่ให้มีปุ่ม Confirm/CC/ยกเลิก Confirm (ขายเสร็จสมบูรณ์แล้วผ่านใบขายออก
// ไม่ได้ผูกกับกลไก AuctionSold ของการประมูลจริง)
function getOffSystemAuctionSales_(assetById) {
  const saleSh = getSS_().getSheetByName(SHEETS.SALES);
  const saleValues = saleSh.getDataRange().getValues();
  const saleIdx = indexMap_(saleValues.shift());
  if (saleIdx.Channel === undefined || saleIdx.OffSystemRound === undefined) return [];
  const offSales = {};
  saleValues.forEach(r => {
    if (r[saleIdx.Status] === STATUS.APPROVED && String(r[saleIdx.Channel]) === 'นอกระบบ') {
      offSales[String(r[saleIdx.SaleID])] = {
        Buyer: r[saleIdx.Buyer] || '',
        Round: parseInt(r[saleIdx.OffSystemRound], 10) || 1
      };
    }
  });
  if (!Object.keys(offSales).length) return [];

  const itemSh = getSS_().getSheetByName(SHEETS.SALE_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemIdx = indexMap_(itemValues.shift());
  const rows = [];
  itemValues.forEach(r => {
    const saleId = String(r[itemIdx.SaleID]);
    const sale = offSales[saleId];
    if (!sale) return;
    const assetId = String(r[itemIdx.AssetID]);
    const asset = assetById[assetId] || {};
    const salePrice = Number(r[itemIdx.SalePrice]) || 0;
    const referencePrice = computeEffectiveReferencePrice_(asset.AuctionReferencePrice, asset.BookValue);
    rows.push({
      AssetID: assetId, Round: sale.Round, AssetName: r[itemIdx.AssetName] || asset.AssetName || '',
      MaxPrice: salePrice, BidderName: sale.Buyer, BidCount: 0,
      PurchasePrice: asset.PurchasePrice || '', ReferencePrice: referencePrice, BookValue: asset.BookValue || '',
      BelowReferencePrice: false,
      Custodian: asset.Custodian || '', Location: asset.Location || '',
      DisplayImage: asset.DisplayImage || r[itemIdx.ImageURL] || '',
      Sold: true,
      HasAssetRecord: !!assetById[assetId],
      OffSystemSale: true
    });
  });
  return rows;
}

// รายชื่อทรัพย์สินที่ค้นหาได้สำหรับ "บันทึกขายนอกระบบ" — รวม 2 กลุ่ม: (1) ทรัพย์สินที่มีทะเบียนในชีต Assets และยัง
// ไม่ถูกขาย/ตัดชำรุด (เหมือนเดิม) และ (2) รายการนอกฐาน/off-listing ที่ไม่มีแถวคู่กันในชีต Assets เลย แต่มีรายการประมูล
// (แถวใน AuctionBidItems) อยู่ — เช่น Admin คีย์เข้ามาเองตอนกรอกใบประมูลโดยไม่มีทะเบียนทรัพย์สิน — ก่อนหน้านี้ค้นหาไม่
// เจอเลยเพราะดึงจากชีต Assets อย่างเดียว ทำให้บันทึกขายนอกระบบให้รายการกลุ่มนี้ไม่ได้ (ดู CLAUDE.md pattern ของ
// off-listing ที่ใช้ร่วมกันใน buildAuctionWinnersList_/getValidAuctionBidItems_)
// เงื่อนไข "ยังบันทึกขายนอกระบบได้" คือ "ยังไม่เคยขาย" เท่านั้น (disposed[id]==='Sold') — ไม่ใช่ "ยังไม่ถูกขาย/ตัดชำรุด"
// ตามที่ข้อความอธิบายฟีเจอร์บอกไว้เฉยๆ เพราะทรัพย์สินที่ "ตัดชำรุดแล้ว" (disposed[id]==='WrittenOff') คือกลุ่มเป้าหมาย
// หลักของฟีเจอร์นี้เลย (ตัดชำรุด/รอขายใดๆ ที่ขายได้จริงนอกระบบ — ดู adminRecordOffSystemSale_) ถ้ากันออกไปด้วยจะทำให้
// ค้นหาทรัพย์สินตัดชำรุดที่ต้องการบันทึกขายไม่เจอเลย (บั๊กที่พบจริง — ผู้ใช้ยืนยันว่ารหัสทรัพย์สินมีอยู่จริงแต่ค้นไม่เจอ)
function getOffSystemSaleCandidates_(q) {
  const qq = (q || '').toString().trim().toLowerCase();
  const disposed = getDisposedAssetStatus_();
  // channelByAsset ถูกตั้งไว้ทุกครั้งที่มีใบขายออกอนุมัติแล้วของทรัพย์สินนั้น (ไม่ว่า status สุดท้ายจะโดน WriteOff
  // ทับเป็น 'WrittenOff' หรือไม่ก็ตาม — ดู computeDisposalData_) ใช้เช็คแยกจาก disposed เพื่อกันทรัพย์สินตัดชำรุดที่
  // บันทึกขายนอกระบบไปแล้วครั้งหนึ่ง (status ยังคงเป็น WrittenOff ไม่ใช่ Sold) ขึ้นมาให้เลือกขายซ้ำได้อีก
  const lifecycleMeta = getAssetLifecycleMeta_();
  const assetsRaw = getAssetsRaw_();
  const registeredIds = {};
  assetsRaw.forEach(a => { registeredIds[String(a.AssetID)] = true; });

  // AuctionSold (คอลัมน์ดิบในชีต Assets) ต้องเช็คแยกไว้ด้วย เพราะ "Confirm" ที่หน้า Live ประมูล/ประกาศผล
  // (adminConfirmAuctionWinner_ → adminSetAuctionSold_) ปักค่านี้ตรงๆ โดยไม่สร้างใบขายออกเลย — ไม่เข้า disposed
  // หรือ lifecycleMeta.channelByAsset ข้างบนเลยสักทาง ถ้าไม่เช็คตรงนี้ด้วยจะบันทึกขายนอกระบบซ้ำให้ทรัพย์สินที่ Confirm
  // ว่าขายผ่านประมูลไปแล้วได้อีก (บั๊กที่พบระหว่างทบทวนระบบ)
  const registered = getAssetsRaw_(q)
    .filter(a => disposed[String(a.AssetID)] !== 'Sold' && !lifecycleMeta.channelByAsset[String(a.AssetID)] && String(a.AuctionSold).toLowerCase() !== 'true')
    .map(a => ({ AssetID: a.AssetID, AssetName: a.AssetName, Department: a.Department || '', HasAssetRecord: true }));

  const offListingById = getAuctionOffListingMap_();
  const itemSh = getSS_().getSheetByName(SHEETS.AUCTION_BID_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemIdx = indexMap_(itemValues.shift());
  const seen = {};
  const offListing = [];
  itemValues.forEach(r => {
    const assetId = String(r[itemIdx.AssetID] || '').trim();
    if (!assetId || registeredIds[assetId] || seen[assetId]) return;
    seen[assetId] = true;
    if (disposed[assetId] === 'Sold' || lifecycleMeta.channelByAsset[assetId]) return;
    const off = offListingById[assetId];
    if (off && String(off.AuctionSold).toLowerCase() === 'true') return;
    const assetName = String(r[itemIdx.AssetName] || '');
    if (qq && assetId.toLowerCase().indexOf(qq) === -1 && assetName.toLowerCase().indexOf(qq) === -1) return;
    offListing.push({ AssetID: assetId, AssetName: assetName, Department: '', HasAssetRecord: false });
  });

  const items = registered.concat(offListing);

  // ค้นหาแล้วไม่เจอเลย (และพิมพ์คำค้นหามา) — เช็คว่ามีทรัพย์สินที่ตรงกับคำค้นหาอยู่จริงในระบบหรือไม่ (ทั้งในชีต Assets
  // และรายการนอกฐานที่เคยมีในใบประมูล แบบไม่กรองสถานะ) เพื่อแจ้งสถานะจริงกลับไปแทนให้ Admin เดาเอาเอง ("ไม่พบ" เฉยๆ
  // ไม่บอกว่าเพราะพิมพ์ผิด หรือเพราะทรัพย์สินนี้ถูกบันทึกขายไปแล้วจริง)
  let excludedInfo = null;
  if (qq && !items.length) {
    const matchFn = (id, name) => String(id).toLowerCase().indexOf(qq) !== -1 || String(name || '').toLowerCase().indexOf(qq) !== -1;
    const matchedAsset = assetsRaw.find(a => matchFn(a.AssetID, a.AssetName));
    if (matchedAsset) {
      const id = String(matchedAsset.AssetID);
      // ถ้าไม่มีใบขายออกอนุมัติแล้ว (SaleInfo null) แต่ AuctionSold ดิบในชีต Assets เป็น true — แสดงว่าขายผ่าน
      // Confirm ที่หน้า Live ประมูล/ประกาศผล (adminSetAuctionSold_) ซึ่งไม่สร้างใบขายออกเลย ใช้ AuctionBuyer/
      // AuctionSoldPrice ที่ปักไว้ตรงนั้นแทน ไม่ให้ Admin เห็นแค่สถานะเฉยๆ โดยไม่รู้รายละเอียดการขาย
      const saleInfo = findApprovedSaleInfoForAsset_(id) ||
        (String(matchedAsset.AuctionSold).toLowerCase() === 'true'
          ? { Buyer: matchedAsset.AuctionBuyer || '', Channel: 'ประมูล', SalePrice: matchedAsset.AuctionSoldPrice || '' }
          : null);
      excludedInfo = { AssetID: id, AssetName: matchedAsset.AssetName, Status: disposed[id] || 'Active', SaleInfo: saleInfo };
    } else {
      const matchedRow = itemValues.find(r => { const id = String(r[itemIdx.AssetID] || '').trim(); return id && matchFn(id, r[itemIdx.AssetName]); });
      if (matchedRow) {
        const id = String(matchedRow[itemIdx.AssetID]).trim();
        excludedInfo = { AssetID: id, AssetName: String(matchedRow[itemIdx.AssetName] || ''), Status: disposed[id] || (lifecycleMeta.channelByAsset[id] ? 'Sold' : 'Active'), SaleInfo: findApprovedSaleInfoForAsset_(id) };
      }
    }
  }

  return { items: items, excludedInfo: excludedInfo };
}

// หาใบขายออกที่อนุมัติแล้ว (ยังไม่ถูก void) ล่าสุดของทรัพย์สิน assetId ถ้ามี — ใช้แสดงรายละเอียด (ผู้ซื้อ/ราคา/ช่องทาง)
// ประกอบข้อความแจ้งเตือนตอนค้นหาไม่พบใน getOffSystemSaleCandidates_ เพื่อให้ Admin เห็นเหตุผลที่แท้จริงว่าทรัพย์สินนี้
// ถูกขายไปแล้วเมื่อไหร่/ให้ใคร แทนที่จะต้องไปไล่หาเองในหน้าอื่น
function findApprovedSaleInfoForAsset_(assetId) {
  const saleSh = getSS_().getSheetByName(SHEETS.SALES);
  const saleValues = saleSh.getDataRange().getValues();
  const saleIdx = indexMap_(saleValues.shift());
  const approvedSaleDocs = {};
  saleValues.forEach(r => {
    if (r[saleIdx.Status] === STATUS.APPROVED) {
      approvedSaleDocs[String(r[saleIdx.SaleID])] = {
        Buyer: r[saleIdx.Buyer] || '',
        Channel: saleIdx.Channel !== undefined ? String(r[saleIdx.Channel] || '') : ''
      };
    }
  });
  if (!Object.keys(approvedSaleDocs).length) return null;

  const itemSh = getSS_().getSheetByName(SHEETS.SALE_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemIdx = indexMap_(itemValues.shift());
  for (let i = 0; i < itemValues.length; i++) {
    const r = itemValues[i];
    if (String(r[itemIdx.AssetID]) !== assetId) continue;
    const voided = itemIdx.Voided !== undefined && String(r[itemIdx.Voided]).toLowerCase() === 'true';
    if (voided) continue;
    const sale = approvedSaleDocs[String(r[itemIdx.SaleID])];
    if (sale) return { Buyer: sale.Buyer, Channel: sale.Channel, SalePrice: r[itemIdx.SalePrice] || '' };
  }
  return null;
}

// บันทึกขายนอกระบบ — สำหรับทรัพย์สินตัดชำรุด/รอขายใดๆ (ไม่จำกัดว่าเคยส่งประมูลหรือไม่) ที่ขายได้จริงนอกระบบ
// (เช่น เจรจาซื้อขายโดยตรง ไม่ผ่านการประมูลในแอป) Admin กรอกแค่ผู้ซื้อ+ราคาขายแล้วบันทึกได้เลย โดยสร้างใบขายออก
// (Sales/SaleItems) ที่อนุมัติอัตโนมัติทันทีเบื้องหลัง (Channel='นอกระบบ') เพื่อให้ AssetStatus/Tag/คิวที่ค้างอยู่ของ
// ทรัพย์สินนี้ถูกต้องตรงกันทั้งระบบเหมือนใบขายออกปกติทุกประการ (ดู CLAUDE.md: AssetStatus คำนวณสดจากใบขายออกที่
// อนุมัติแล้วเท่านั้น) แล้วค่อยให้ buildAuctionWinnersList_ ดึงไปรวมแสดง/รวมยอดในหน้า "ประกาศผล" ของรอบที่เลือกอีกที
function adminRecordOffSystemSale_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const auctionClosedErr = requireAuctionSystemOpen_();
  if (auctionClosedErr) return auctionClosedErr;
  const assetId = String(body.assetId || '').trim();
  const buyer = String(body.buyer || '').trim();
  const price = parseFloat(body.price);
  if (!assetId) return { ok: false, error: 'กรุณาระบุรหัสทรัพย์สิน' };
  if (!buyer) return { ok: false, error: 'กรุณาระบุชื่อผู้ซื้อ' };
  if (isNaN(price) || price < 0) return { ok: false, error: 'กรุณาระบุราคาขายที่ถูกต้อง' };

  const assetsRaw = getAssetsRaw_();
  // ไม่พบทรัพย์สินนี้ในชีต Assets เลย — อาจเป็นรายการนอกฐาน/off-listing ที่ไม่มีทะเบียน แต่มีรายการประมูล (ดู
  // getOffSystemSaleCandidates_) ยังอนุญาตให้บันทึกขายนอกระบบได้เหมือนรายการที่มีทะเบียน เพียงแต่ต้องรับชื่อทรัพย์สิน
  // จาก body มาเอง (asset.AssetName ไม่มีให้ใช้)
  const asset = assetsRaw.find(a => String(a.AssetID) === assetId);
  const assetName = asset ? (asset.AssetName || '') : String(body.assetName || '').trim();
  if (!asset && !assetName) return { ok: false, error: 'กรุณาระบุชื่อทรัพย์สิน' };
  const disposed = getDisposedAssetStatus_();
  // บล็อกเฉพาะที่ "ขายไปแล้ว" (disposed[id]==='Sold') หรือมีใบขายออกอนุมัติแล้วของทรัพย์สินนี้อยู่ก่อนแล้วจริงๆ
  // (lifecycleMeta.channelByAsset — ดู getOffSystemSaleCandidates_) เท่านั้น — ทรัพย์สิน "ตัดชำรุดแล้ว"
  // (disposed[id]==='WrittenOff') ที่ยังไม่เคยมีใบขายออกมาก่อน ยังต้องบันทึกขายนอกระบบได้ตามปกติ เพราะเป็นกลุ่ม
  // เป้าหมายหลักของฟีเจอร์นี้ — เช็ค channelByAsset แยกไว้ด้วยเพราะ computeDisposalData_ ให้ WriteOff ทับ status
  // เป็น WrittenOff เสมอแม้จะมีใบขายออกอนุมัติแล้วซ้อนอยู่ ถ้าเช็คแค่ disposed[assetId]==='Sold' เฉยๆ จะกันการขาย
  // ซ้ำทรัพย์สินตัดชำรุดที่บันทึกขายนอกระบบไปแล้วไม่ได้เลย
  const lifecycleMeta = getAssetLifecycleMeta_();
  // เช็ค AuctionSold ดิบของชีต Assets แยกไว้ด้วย (เหมือน getOffSystemSaleCandidates_) เพราะ Confirm ที่หน้า Live
  // ประมูล/ประกาศผลปักค่านี้ตรงๆ โดยไม่สร้างใบขายออกเลย ไม่เข้า disposed/channelByAsset ข้างบนสักทาง
  const alreadyAuctionSold = asset && String(asset.AuctionSold).toLowerCase() === 'true';
  if (disposed[assetId] === 'Sold' || lifecycleMeta.channelByAsset[assetId] || alreadyAuctionSold) {
    return { ok: false, error: 'ทรัพย์สินนี้ถูกขายไปแล้ว ไม่สามารถบันทึกขายนอกระบบซ้ำได้' };
  }

  const round = parseInt(body.round, 10) || getAuctionCurrentRound_();
  const fromDeptCode = getCodeForDept_(asset ? asset.Department : '') || 'GEN';
  const dept = asset ? getDeptByName_(asset.Department) : null;
  const saleId = Utilities.getUuid();
  const now = new Date();

  const runningNo = withLock_(() => {
    const rn = getNextRunningNo_(fromDeptCode + 'S', SHEETS.SALES, dept && dept.StartSeqSale);
    const sSheet = getSS_().getSheetByName(SHEETS.SALES);
    const sValues = sSheet.getDataRange().getValues();
    const sIdx = indexMap_(sValues[0]);
    if (sIdx.Channel === undefined || sIdx.OffSystemRound === undefined) {
      throw new Error('ไม่พบคอลัมน์ Channel/OffSystemRound ในชีต Sales กรุณาให้ Admin รันฟังก์ชัน setup() ใหม่ก่อน');
    }
    const newRow = sValues[0].map(() => '');
    newRow[sIdx.SaleID] = saleId;
    newRow[sIdx.RunningNo] = rn;
    newRow[sIdx.CreatedAt] = now;
    newRow[sIdx.FromDept] = asset ? (asset.Department || '') : '';
    newRow[sIdx.FromDeptCode] = fromDeptCode;
    newRow[sIdx.Buyer] = buyer;
    newRow[sIdx.Remark] = body.remark || 'บันทึกขายนอกระบบ';
    newRow[sIdx.Status] = STATUS.APPROVED;
    newRow[sIdx.ApprovedAt] = now;
    newRow[sIdx.ApproverComment] = 'บันทึกขายนอกระบบโดย Admin';
    newRow[sIdx.CreatedBy] = 'admin';
    newRow[sIdx.Channel] = 'นอกระบบ';
    newRow[sIdx.OffSystemRound] = round;
    sSheet.appendRow(newRow);
    return rn;
  });

  const iSheet = getSS_().getSheetByName(SHEETS.SALE_ITEMS);
  const iHeaders = iSheet.getRange(1, 1, 1, iSheet.getLastColumn()).getValues()[0];
  const iIdx = indexMap_(iHeaders);
  const itemRow = iHeaders.map(() => '');
  itemRow[iIdx.SaleID] = saleId;
  itemRow[iIdx.LineNo] = 1;
  itemRow[iIdx.AssetID] = assetId;
  itemRow[iIdx.AssetName] = assetName;
  itemRow[iIdx.ScrapPrice] = asset ? (asset.ScrapPrice || 0) : 0;
  itemRow[iIdx.SalePrice] = price;
  itemRow[iIdx.Remark] = body.remark || '';
  itemRow[iIdx.ImageURL] = imagesToCell_(asset && asset.DisplayImage ? [asset.DisplayImage] : []);
  iSheet.getRange(iSheet.getLastRow() + 1, 1, 1, iHeaders.length).setValues([itemRow]);

  purgeAssetFromAllQueues_([assetId]);
  // ทรัพย์สินที่มีทะเบียน (ไม่ใช่รายการนอกฐาน) ต้องปักหมุด AuctionSold=true ด้วย (ใช้ adminSetAuctionSold_ ตัวเดียวกับ
  // ที่หน้า "Live ประมูล"/"คัดเลือกรายการประมูล" ใช้ — ฟังก์ชันนี้เขียน Tag ให้ตรงกับสถานะที่คำนวณสดใหม่เองด้วยแล้ว
  // ไม่ต้องเรียก setAssetsTag_ แยกตรงนี้อีก) ไม่งั้นถ้าทรัพย์สินนี้เคยติ๊กส่งประมูล (SendToAuction=true) ไว้ก่อนหน้า
  // จะยังค้างแสดงอยู่ในหน้าประมูลขายสาธารณะและตาราง "รายการที่ส่งประมูลแล้ว" ต่อไปทั้งที่ขายไปแล้วจริง (บั๊กที่พบจริง
  // — ผู้ใช้รายงานว่ารายการที่บันทึกขายนอกระบบแล้วไม่ถูกเอาออกจากรายการคัดเลือกประมูล) รายการนอกฐาน (ไม่มีทะเบียน)
  // ไม่ต้องทำเพราะไม่เคยปรากฏในหน้าคัดเลือกประมูล/ประมูลขายสาธารณะอยู่แล้ว (getAuctionCandidates_/getAuctionListing_
  // อ่านจากชีต Assets ล้วนๆ) และสถานะขายนอกระบบของรายการเหล่านี้แสดงถูกต้องอยู่แล้วผ่าน getOffSystemAuctionSales_ แยก
  if (asset) {
    adminSetAuctionSold_({ password: body.password, assetId: assetId, assetName: assetName, sold: true, buyer: buyer, soldPrice: price });
  }
  invalidateDisposedAssetStatusCache_();
  exportDocToSharePointSafe_('sale', getSaleFull_(saleId));
  logActivity_(saleId, 'ADMIN_RECORD_OFFSYSTEM_SALE', 'admin', 'บันทึกขายนอกระบบ ' + assetId + ' ผู้ซื้อ ' + buyer + ' ราคา ' + price + ' (รอบที่ ' + round + ')');

  return { ok: true, data: { saleId: saleId, runningNo: runningNo, assetId: assetId, round: round } };
}

// รวมใบเสนอราคาทุกใบที่ "ยังมีผล" อยู่ (BidID + AssetID + ราคา + ชื่อผู้เสนอ + เวลาที่ยื่น + รอบ) — ไม่รวมรายการที่ถูก Admin
// กด "CC" (ยกเลิกผลผู้ประมูลได้เดิม เข้าสถานะประมูลใหม่) ไปแล้ว: ใบเสนอราคาที่ยื่นก่อนหรือเท่ากับเวลาที่ถูกยกเลิก (AuctionCancelledAt
// ของทรัพย์สินนั้น) จะไม่ถูกนับอีกต่อไป — แต่แถวข้อมูลจริงในชีต AuctionBidItems/AuctionBids ยังคงอยู่ครบ (เก็บประวัติไว้)
// ใช้ร่วมกันทั้ง buildAuctionWinnersList_, getAuctionBidLiveSummary_ และ getBiddedAssetIdSet_ เพื่อให้ทุกหน้าที่เกี่ยวข้องตรงกัน
// roundFilter (ถ้าระบุ) = กรองเฉพาะใบประมูลของรอบนั้น (ดู AUCTION ROUND ด้านบน) — ไม่ระบุ = คืนทุกรอบ (ใช้ตอนต้องการประวัติ)
// assetsRaw (ถ้าระบุ) = ชุดข้อมูล getAssetsRaw_() ที่ผู้เรียกอ่านไว้แล้ว (กันอ่านชีต Assets ซ้ำ) — ไม่ระบุ = อ่านเอง
function getValidAuctionBidItems_(roundFilter, assetsRaw) {
  const itemSh = getSS_().getSheetByName(SHEETS.AUCTION_BID_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemHeaders = itemValues.shift();
  const itemIdx = indexMap_(itemHeaders);

  const bidSh = getSS_().getSheetByName(SHEETS.AUCTION_BIDS);
  const bidValues = bidSh.getDataRange().getValues();
  const bidHeaders = bidValues.shift();
  const bidIdx = indexMap_(bidHeaders);
  const bidderById = {};
  const bidCreatedAtById = {};
  const bidRoundById = {};
  bidValues.forEach(r => {
    const bidId = String(r[bidIdx.BidID]);
    bidderById[bidId] = String(r[bidIdx.BidderName] || '');
    bidCreatedAtById[bidId] = r[bidIdx.CreatedAt];
    // ใบประมูลเก่าก่อนมีคอลัมน์ Round (หรือ setup() ยังไม่ได้รันใหม่) ให้ถือว่าเป็นรอบ 1 เสมอ
    bidRoundById[bidId] = (bidIdx.Round !== undefined && r[bidIdx.Round]) ? parseInt(r[bidIdx.Round], 10) || 1 : 1;
  });

  const cancelledAtByAsset = {};
  (assetsRaw || getAssetsRaw_()).forEach(a => {
    if (a.AuctionCancelledAt) cancelledAtByAsset[String(a.AssetID)] = new Date(a.AuctionCancelledAt).getTime();
  });
  // รวม CC ของรายการนอกฐาน/off-listing (ไม่มีทะเบียน) ที่เก็บแยกไว้ในชีต AuctionOffListing ด้วย
  const offListingById = getAuctionOffListingMap_();
  Object.keys(offListingById).forEach(assetId => {
    const c = offListingById[assetId].AuctionCancelledAt;
    if (c) cancelledAtByAsset[assetId] = new Date(c).getTime();
  });

  return itemValues
    .map(r => {
      const bidId = String(r[itemIdx.BidID]);
      return {
        assetId: String(r[itemIdx.AssetID]),
        assetName: r[itemIdx.AssetName],
        price: parseFloat(r[itemIdx.Price]) || 0,
        bidderName: bidderById[bidId] || '',
        createdAt: bidCreatedAtById[bidId],
        round: bidRoundById[bidId] || 1
      };
    })
    .filter(it => {
      if (roundFilter != null && it.round !== roundFilter) return false;
      const cutoff = cancelledAtByAsset[it.assetId];
      if (!cutoff) return true;
      const createdAt = it.createdAt ? new Date(it.createdAt).getTime() : null;
      return !!createdAt && createdAt > cutoff;
    });
}

// Admin ดูผลประกาศทั้งหมด (เห็นชื่อผู้ประมูลได้เสมอ ไม่ขึ้นกับสวิตช์เปิดเผยแพร่สาธารณะ)
// body.round: เลขรอบ (กรองเฉพาะรอบนั้น), 'all' (ทุกรอบ), หรือไม่ระบุ (default รอบปัจจุบัน — ดู resolveAuctionRoundFilter_)
function getAuctionWinnersAdmin_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  return { ok: true, data: buildAuctionWinnersList_(resolveAuctionRoundFilter_(body.round)) };
}

// เปิด/ปิดประกาศผลผู้ประมูลได้ต่อสาธารณะ — Admin เปิดเองเมื่อพร้อมประกาศผล คนละสวิตช์กับการเผยแพร่รายการใบประมูล
// (AUCTION_BID_LIST_PUBLIC_PROP ด้านบน ซึ่งโชว์ทุกใบที่เคยยื่น ไม่ใช่แค่ผู้ชนะ)
const AUCTION_WINNERS_PUBLIC_PROP = 'AUCTION_WINNERS_PUBLIC';
function getAuctionWinnersPublicEnabled_() {
  return PropertiesService.getScriptProperties().getProperty(AUCTION_WINNERS_PUBLIC_PROP) === '1';
}
function adminSaveAuctionWinnersPublicSetting_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const enabled = !!body.enabled;
  PropertiesService.getScriptProperties().setProperty(AUCTION_WINNERS_PUBLIC_PROP, enabled ? '1' : '0');
  logActivity_('', 'ADMIN_SET_AUCTION_WINNERS_PUBLIC', 'admin', (enabled ? 'เปิด' : 'ปิด') + 'การประกาศผลผู้ประมูลได้ต่อสาธารณะ');
  return { ok: true };
}

// ============================================================
// AUCTION PUBLIC SETTINGS — Admin ควบคุมสิ่งที่สาธารณะ (ผู้ไม่ได้ล็อกอิน) เห็นที่หน้าประกาศผลได้ละเอียดขึ้น:
// 1) "ปักหมุดรอบ" (publicRound) — บังคับให้สาธารณะเห็นเฉพาะรอบที่ Admin กำหนดเท่านั้น ไม่ให้เลือกรอบเองผ่านตัวกรอง
//    (ค่าว่าง/ไม่ตั้ง = ตามรอบปัจจุบันเสมอ เหมือนเดิม) ฝั่ง Admin เองยังดูรอบไหนก็ได้ตามปกติ ไม่ถูกจำกัดด้วยค่านี้
// 2) "ซ่อนคอลัมน์ราคาที่อ่อนไหว" (showPrices=false) — ซ่อนราคาทรัพย์สิน/ราคากลาง/มูลค่าทางบัญชีจากสาธารณะ
//    (ยังเห็นราคาที่ประมูลได้ตามปกติ เพราะเป็นผลลัพธ์หลักของการประกาศผล ไม่ใช่ข้อมูลบัญชีภายใน)
// ============================================================
const AUCTION_PUBLIC_ROUND_PROP = 'AUCTION_PUBLIC_ROUND';
const AUCTION_PUBLIC_SHOW_PRICES_PROP = 'AUCTION_PUBLIC_SHOW_PRICES';

function getAuctionPublicSettings_() {
  const props = PropertiesService.getScriptProperties();
  const pinnedRaw = parseInt(props.getProperty(AUCTION_PUBLIC_ROUND_PROP), 10);
  return {
    publicRound: (pinnedRaw && pinnedRaw > 0) ? pinnedRaw : null,
    showPrices: props.getProperty(AUCTION_PUBLIC_SHOW_PRICES_PROP) !== '0' // ค่าเริ่มต้น = แสดง (เหมือนพฤติกรรมเดิมก่อนมีสวิตช์นี้)
  };
}

function adminGetAuctionWinnersPublicSettings_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  return { ok: true, data: getAuctionPublicSettings_() };
}

function adminSaveAuctionWinnersPublicSettings_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const props = PropertiesService.getScriptProperties();
  const publicRound = parseInt(body.publicRound, 10);
  if (publicRound > 0) props.setProperty(AUCTION_PUBLIC_ROUND_PROP, String(publicRound));
  else props.deleteProperty(AUCTION_PUBLIC_ROUND_PROP);
  const showPrices = body.showPrices !== false;
  props.setProperty(AUCTION_PUBLIC_SHOW_PRICES_PROP, showPrices ? '1' : '0');
  logActivity_('', 'ADMIN_SAVE_AUCTION_PUBLIC_SETTINGS', 'admin',
    'ตั้งค่าการแสดงผลต่อสาธารณะ: รอบที่ให้เห็น=' + (publicRound > 0 ? ('รอบที่ ' + publicRound) : 'ตามรอบปัจจุบันเสมอ') +
    ', แสดงราคาทรัพย์สิน/ราคากลาง/มูลค่าทางบัญชี=' + (showPrices ? 'เปิด' : 'ปิด'));
  return { ok: true };
}

// ซ่อนค่าราคาที่อ่อนไหว (ราคาทรัพย์สิน/ราคากลาง/มูลค่าทางบัญชี) ก่อนส่งให้สาธารณะ เมื่อ Admin ปิดสวิตช์ showPrices ไว้
// เก็บ BelowReferencePrice ไว้เป็น boolean ที่คำนวณสำเร็จรูปเสมอ (ไม่ต้องพึ่ง ReferencePrice ดิบที่อาจถูกซ่อน)
function maskAuctionWinnersForPublic_(winners, showPrices) {
  if (showPrices) return winners;
  return winners.map(w => Object.assign({}, w, { PurchasePrice: '', ReferencePrice: '', BookValue: '' }));
}

// เวอร์ชันสาธารณะของประกาศผล — ใช้ได้เฉพาะเมื่อ Admin เปิดไว้เท่านั้น ไม่ต้องรหัสผ่านโดยตั้งใจ
function getAuctionWinnersPublicList_(round) {
  if (!getAuctionWinnersPublicEnabled_()) return { ok: false, error: 'ยังไม่เปิดประกาศผลต่อสาธารณะ' };
  const settings = getAuctionPublicSettings_();
  // ถ้า Admin ปักหมุดรอบที่ให้สาธารณะเห็นไว้ บังคับใช้รอบนั้นเสมอ ไม่ให้สาธารณะเลือกรอบเองผ่านพารามิเตอร์ที่ส่งมา
  const roundFilter = settings.publicRound != null ? settings.publicRound : resolveAuctionRoundFilter_(round);
  const winners = buildAuctionWinnersList_(roundFilter);
  return { ok: true, data: maskAuctionWinnersForPublic_(winners, settings.showPrices), meta: { publicRoundPinned: settings.publicRound, showPrices: settings.showPrices } };
}

// สร้างไฟล์ Excel (.xlsx) ชั่วคราวจากชุดข้อมูล [{name, headers, rows}] แล้วคืนเป็น Blob สำหรับแนบอีเมล
// อาศัย SpreadsheetApp.create() สร้าง Google Sheet ชั่วคราว แล้วดึงออกมาเป็น xlsx ผ่าน export URL ของ Google Sheets
// (DriveApp.getAs(MICROSOFT_EXCEL) แปลงจาก native Google Sheet ไม่ได้โดยตรง — ต้องใช้ export endpoint แทน)
// จากนั้นลบไฟล์ Google Sheet ชั่วคราวทิ้งทันที
function buildXlsxBlob_(fileName, sheets) {
  const ss = SpreadsheetApp.create(fileName);
  const fileId = ss.getId();
  try {
    sheets.forEach((s, i) => {
      const sh = i === 0 ? ss.getSheets()[0].setName(s.name) : ss.insertSheet(s.name);
      const data = [s.headers].concat(s.rows);
      if (data.length && data[0] && data[0].length) {
        sh.getRange(1, 1, data.length, data[0].length).setValues(data);
      }
    });
    SpreadsheetApp.flush();
    const exportUrl = 'https://docs.google.com/spreadsheets/d/' + fileId + '/export?format=xlsx';
    const resp = UrlFetchApp.fetch(exportUrl, {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() !== 200) {
      throw new Error('ดาวน์โหลดไฟล์ Excel ไม่สำเร็จ (HTTP ' + resp.getResponseCode() + ')');
    }
    return resp.getBlob().setName(fileName + '.xlsx');
  } finally {
    DriveApp.getFileById(fileId).setTrashed(true); // ลบไฟล์ Google Sheet ชั่วคราวทิ้ง เหลือแค่ xlsx ที่แนบอีเมล
  }
}

// Admin กรอกอีเมลผู้รับ + ข้อความเอง แล้วกดส่งประกาศผลผู้ประมูลได้ทั้งหมดเป็นตารางในอีเมล พร้อมแนบไฟล์ Excel
function sendAuctionWinnersEmail_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const recipients = String(body.recipients || '').split(',').map(s => s.trim()).filter(Boolean);
  if (!recipients.length) return { ok: false, error: 'กรุณาระบุอีเมลผู้รับอย่างน้อย 1 รายการ' };

  const roundFilter = resolveAuctionRoundFilter_(body.round);
  const winners = buildAuctionWinnersList_(roundFilter);
  if (!winners.length) return { ok: false, error: 'ยังไม่มีข้อมูลผลการประมูล' };

  const message = String(body.message || '').trim();
  const belowReferenceLabel = 'ไม่เข้าเงื่อนไขประมูล ต้องประมูลไม่ต่ำกว่าราคากลาง ประมูลใหม่';
  const isBelowReference = w => Number(w.ReferencePrice) > 0 && Number(w.MaxPrice) < Number(w.ReferencePrice);
  const registeredLabel = w => w.OffSystemSale ? 'ขายนอกระบบ' : (w.HasAssetRecord ? 'มีทะเบียน' : 'ไม่มีทะเบียน');
  const roundLabel = roundFilter != null ? ('รอบที่ ' + roundFilter) : 'ทุกรอบ';
  // รวมจำนวนเงินของ "ราคาประมูลได้" (ยอดที่ขายได้จริงต่อรายการ) ทุกรายการในผลที่ส่ง — ใช้ทั้งในตัวเลขหัวข้อ, แถวรวม
  // ท้ายตารางของอีเมล และหน้า "ประกาศผล" ในแอป (ไม่รวมราคากลาง/มูลค่าทางบัญชี เพราะนั่นไม่ใช่เงินที่เก็บได้จริง)
  const totalMaxPrice = winners.reduce((sum, w) => sum + (Number(w.MaxPrice) || 0), 0);
  const rowsHtml = winners.map((w, i) => (
    '<tr>' +
    '<td style="border:1px solid #ddd;padding:6px;text-align:center;">' + (i + 1) + '</td>' +
    '<td style="border:1px solid #ddd;padding:4px;text-align:center;">' + (w.DisplayImage ? '<img src="' + escapeHtml_(String(w.DisplayImage)) + '" width="34" style="border-radius:3px;object-fit:cover;">' : '-') + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(w.AssetID) + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(w.AssetName) + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;text-align:center;">' + w.Round + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(registeredLabel(w)) + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(w.Custodian || '-') + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(w.Location || '-') + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(w.BidderName) + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;text-align:right;">' + fmtMoneyServer_(w.PurchasePrice) + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;text-align:right;">' + fmtMoneyServer_(w.ReferencePrice) + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;text-align:right;">' + fmtMoneyServer_(w.BookValue) + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;text-align:right;">' + fmtMoneyServer_(w.MaxPrice) + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;color:' + (w.OffSystemSale ? '#1a7d3c' : '#c0392b') + ';font-weight:600;">' + (w.OffSystemSale ? 'ขายนอกระบบ' : (isBelowReference(w) ? escapeHtml_(belowReferenceLabel) : '')) + '</td>' +
    '</tr>'
  )).join('');
  const totalRowHtml =
    '<tr style="background:#f7f9fc;font-weight:700;">' +
    '<td colspan="12" style="border:1px solid #ddd;padding:6px;text-align:right;">รวมจำนวนเงิน (ราคาประมูลได้)</td>' +
    '<td style="border:1px solid #ddd;padding:6px;text-align:right;">' + fmtMoneyServer_(totalMaxPrice) + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;"></td>' +
    '</tr>';

  const tableHeadHtml =
    '<tr style="background:#f0f4f8;"><th style="border:1px solid #ddd;padding:6px;">#</th><th style="border:1px solid #ddd;padding:6px;">รูป</th><th style="border:1px solid #ddd;padding:6px;">รหัส</th><th style="border:1px solid #ddd;padding:6px;">รายการ</th><th style="border:1px solid #ddd;padding:6px;">รอบ</th><th style="border:1px solid #ddd;padding:6px;">ประเภท</th><th style="border:1px solid #ddd;padding:6px;">ผู้ดูแล</th><th style="border:1px solid #ddd;padding:6px;">สถานที่</th><th style="border:1px solid #ddd;padding:6px;">ผู้ประมูลได้</th><th style="border:1px solid #ddd;padding:6px;">ราคาทรัพย์สิน</th><th style="border:1px solid #ddd;padding:6px;">ราคากลาง</th><th style="border:1px solid #ddd;padding:6px;">มูลค่าทางบัญชี</th><th style="border:1px solid #ddd;padding:6px;">ราคาประมูลได้</th><th style="border:1px solid #ddd;padding:6px;">สถานะ</th></tr>';

  const html =
    '<div style="font-family:Sarabun,Arial,sans-serif;max-width:680px;margin:auto;">' +
    '<h2 style="color:#1a3c6e;">' + escapeHtml_(CONFIG.COMPANY_NAME) + '</h2>' +
    '<h3>ประกาศผลผู้ประมูลได้ — ' + escapeHtml_(roundLabel) + ' (' + winners.length + ' รายการ รวม ' + fmtMoneyServer_(totalMaxPrice) + ' บาท)</h3>' +
    (message ? '<p style="white-space:pre-wrap;">' + escapeHtml_(message) + '</p>' : '') +
    '<table style="border-collapse:collapse;width:100%;font-size:13px;">' +
    tableHeadHtml +
    rowsHtml +
    totalRowHtml +
    '</table>' +
    '</div>';

  try {
    const xlsxBlob = buildXlsxBlob_('ประกาศผลผู้ประมูลได้', [{
      name: 'ประกาศผล',
      headers: ['รหัส', 'รายการ', 'รอบ', 'ประเภท', 'ผู้ดูแล', 'สถานที่', 'ผู้ประมูลได้', 'ราคาทรัพย์สิน', 'ราคากลาง', 'มูลค่าทางบัญชี', 'ราคาประมูลได้', 'สถานะ'],
      rows: winners.map(w => [w.AssetID, w.AssetName, w.Round, registeredLabel(w), w.Custodian || '', w.Location || '', w.BidderName || '', Number(w.PurchasePrice) || 0, Number(w.ReferencePrice) || 0, Number(w.BookValue) || 0, Number(w.MaxPrice) || 0, w.OffSystemSale ? 'ขายนอกระบบ' : (isBelowReference(w) ? belowReferenceLabel : '')])
        .concat([['', '', '', '', '', '', 'รวมจำนวนเงิน (ราคาประมูลได้)', '', '', '', totalMaxPrice, '']])
    }]);

    const attachments = [xlsxBlob];
    // แนบ PDF ไปด้วย (เพิ่มเติมจาก xlsx เดิม) — ใช้ htmlToPdfBlob_ ตัวเดียวกับที่ export เอกสารขึ้น SharePoint
    // ต้องเปิด Advanced Service "Drive API" ไว้ก่อน ถ้าแปลงไม่สำเร็จ (เช่นยังไม่เปิด Drive API) ให้ข้ามไปเงียบๆ
    // ส่งแค่ xlsx ต่อ ไม่ทำให้การส่งอีเมลทั้งฉบับล้มเหลว
    try {
      // @page landscape ไว้เฉพาะ PDF ฉบับนี้เท่านั้น (ไม่ใส่ใน pdfDocStyle_ ที่ใช้ร่วมกับ PDF เอกสารโอนย้าย/ขายออก/
      // ตัดชำรุดแบบ portrait ปกติ) เพราะตารางมีถึง 14 คอลัมน์ (รวมคอลัมน์รูปที่เพิ่งเพิ่ม) กว้างเกินหน้ากระดาษ A4
      // แนวตั้งปกติจนล้น/ตัดขอบ — วาง <style> ไว้หลัง pdfDocStyle_() เพื่อให้ override ลำดับ CSS เดียวกันได้
      const pdfHtml =
        '<html><head><meta charset="UTF-8">' + pdfDocStyle_() +
        '<style>@page{size:A4 landscape;margin:12mm 8mm;}body{font-size:11px;}table.doc-table{font-size:10.5px;}</style>' +
        '</head><body>' +
        '<div class="doc-header">' + escapeHtml_(CONFIG.COMPANY_NAME) + '</div>' +
        '<div class="doc-title">ประกาศผลผู้ประมูลได้ — ' + escapeHtml_(roundLabel) + '</div>' +
        '<div class="doc-field"><b>จำนวน</b> ' + winners.length + ' รายการ &nbsp;&nbsp;&nbsp; <b>รวมจำนวนเงิน</b> ' + fmtMoneyServer_(totalMaxPrice) + ' บาท</div>' +
        (message ? '<div class="doc-field">' + escapeHtml_(message) + '</div>' : '') +
        '<table class="doc-table"><tr>' +
        '<th>#</th><th>รูป</th><th>รหัส</th><th>รายการ</th><th>รอบ</th><th>ประเภท</th><th>ผู้ดูแล</th><th>สถานที่</th><th>ผู้ประมูลได้</th><th>ราคาทรัพย์สิน</th><th>ราคากลาง</th><th>มูลค่าทางบัญชี</th><th>ราคาประมูลได้</th><th>สถานะ</th>' +
        '</tr>' + rowsHtml + totalRowHtml + '</table>' +
        '</body></html>';
      attachments.push(htmlToPdfBlob_(pdfHtml, 'ประกาศผลผู้ประมูลได้_' + roundLabel));
    } catch (pdfErr) {
      logActivity_('', 'AUCTION_WINNERS_PDF_FAILED', 'admin', String(pdfErr));
    }

    MailApp.sendEmail({ to: recipients.join(','), subject: 'ประกาศผลผู้ประมูลได้ (' + roundLabel + ') — รวม ' + fmtMoneyServer_(totalMaxPrice) + ' บาท — ' + CONFIG.COMPANY_NAME, htmlBody: html, attachments: attachments });
    logActivity_('', 'ADMIN_SEND_AUCTION_WINNERS_EMAIL', 'admin', 'ส่งอีเมลประกาศผลผู้ประมูลได้ (' + roundLabel + ') ' + winners.length + ' รายการ รวม ' + fmtMoneyServer_(totalMaxPrice) + ' บาท ให้ ' + recipients.join(', '));
    return { ok: true, data: { count: winners.length, totalAmount: totalMaxPrice, recipients: recipients } };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

// สรุปแบบ Live — แสดงเฉพาะรหัสสินค้าที่ยังเปิดประมูลอยู่ตอนนี้ (ดู getAuctionListing_) "และ" มีคนยื่นประมูลแล้วเท่านั้น
// พร้อมราคาสูงสุด "ไม่แสดงชื่อผู้ยื่น" — ฟังก์ชันดิบนี้ไม่มีการเช็คสิทธิ์ ใช้เรียกจากภายในระบบเท่านั้น action ที่ doGet
// เปิดให้เรียกตรงจากสาธารณะ ให้ผ่าน getAuctionBidLiveSummaryPublic_() ด้านล่างแทน
function getAuctionBidLiveSummary_() {
  const listing = getAuctionListing_();
  const listingByAsset = {};
  listing.forEach(a => { listingByAsset[String(a.AssetID)] = a; });

  const byAsset = {};
  getValidAuctionBidItems_(getAuctionCurrentRound_()).forEach(it => {
    if (!listingByAsset[it.assetId]) return;
    if (!byAsset[it.assetId]) byAsset[it.assetId] = { maxPrice: it.price, bidCount: 0 };
    byAsset[it.assetId].bidCount++;
    if (it.price > byAsset[it.assetId].maxPrice) byAsset[it.assetId].maxPrice = it.price;
  });

  const items = Object.keys(byAsset).map(assetId => {
    const a = listingByAsset[assetId];
    return {
      AssetID: assetId,
      AssetName: a.AssetName,
      Department: a.Department,
      DisplayImage: a.DisplayImage,
      ReferencePrice: a.ReferencePrice,
      MaxPrice: byAsset[assetId].maxPrice,
      BidCount: byAsset[assetId].bidCount
    };
  });

  return {
    totalCount: listing.length,
    bidCount: items.length,
    openCount: listing.length - items.length,
    items: items
  };
}

// จุดเดียวที่ action='getAuctionBidLiveSummary' จาก doGet เรียกถึง — เช็คสวิตช์ "แสดงปุ่ม Live ประมูล" (showLive) ก่อน
// คืนข้อมูล ผู้เข้าชมที่ไม่ได้ล็อกอินจะไม่เห็นเลยถ้าปิดสวิตช์ไว้ แต่พนักงาน/Admin ที่ล็อกอินอยู่ยังเข้าดูได้เสมอ
// นอกจากนี้ยังเช็คสวิตช์ "แสดงราคากลางใน Live" (showLiveRefPrice) แยกต่างหาก — ถ้าปิดไว้ ซ่อน ReferencePrice ออกจาก
// รายการสำหรับผู้ที่ไม่ได้ล็อกอิน (ราคาสูงสุดที่ประมูลได้ยังคงแสดงเสมอ เพราะเป็นผลประมูลจริง ไม่ใช่ข้อมูลภายใน)
function getAuctionBidLiveSummaryPublic_(password) {
  const settings = getAuctionIntroButtonsSettings_();
  const loggedIn = isValidUserPassword_(password);
  if (!settings.showLive && !loggedIn) {
    return { ok: false, error: 'ยังไม่เปิดหน้า Live ประมูลในขณะนี้ กรุณาเข้าสู่ระบบ' };
  }
  const summary = getAuctionBidLiveSummary_();
  if (!settings.showLiveRefPrice && !loggedIn) {
    summary.items = summary.items.map(it => Object.assign({}, it, { ReferencePrice: '' }));
  }
  return { ok: true, data: summary };
}

// Admin กรอกอีเมลผู้บริหาร + ข้อความ/หมายเหตุเอง แล้วกดส่ง — ระบบดึงรายการที่กำลังเปิดประมูลอยู่ (เหมือนหน้า
// "ประมูลขาย" สาธารณะ ณ ขณะนั้น) มาแนบเป็นตารางในอีเมลให้อัตโนมัติ
function sendAuctionSummaryEmail_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const recipients = String(body.recipients || '').split(',').map(s => s.trim()).filter(Boolean);
  if (!recipients.length) return { ok: false, error: 'กรุณาระบุอีเมลผู้บริหารอย่างน้อย 1 รายการ' };

  const listing = getAuctionListing_();
  if (!listing.length) return { ok: false, error: 'ยังไม่มีรายการที่เปิดประมูลอยู่ในขณะนี้' };

  const message = String(body.message || '').trim();
  const rowsHtml = listing.map((a, i) => (
    '<tr>' +
    '<td style="border:1px solid #ddd;padding:6px;text-align:center;">' + (i + 1) + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(a.AssetID) + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(a.AssetName) + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(a.Department) + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;text-align:right;">' + fmtMoneyServer_(a.ReferencePrice) + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px;text-align:right;">' + fmtMoneyServer_(a.BookValue) + '</td>' +
    '</tr>'
  )).join('');

  const html =
    '<div style="font-family:Sarabun,Arial,sans-serif;max-width:680px;margin:auto;">' +
    '<h2 style="color:#1a3c6e;">' + escapeHtml_(CONFIG.COMPANY_NAME) + '</h2>' +
    '<h3>สรุปรายการประมูลขาย (' + listing.length + ' รายการ)</h3>' +
    (message ? '<p style="white-space:pre-wrap;">' + escapeHtml_(message) + '</p>' : '') +
    '<table style="border-collapse:collapse;width:100%;font-size:13px;">' +
    '<tr style="background:#f0f4f8;"><th style="border:1px solid #ddd;padding:6px;">#</th><th style="border:1px solid #ddd;padding:6px;">รหัส</th><th style="border:1px solid #ddd;padding:6px;">รายการ</th><th style="border:1px solid #ddd;padding:6px;">หน่วยงาน</th><th style="border:1px solid #ddd;padding:6px;">ราคากลาง</th><th style="border:1px solid #ddd;padding:6px;">มูลค่าตามบัญชี</th></tr>' +
    rowsHtml +
    '</table>' +
    '</div>';

  try {
    const xlsxBlob = buildXlsxBlob_('สรุปรายการประมูลขาย', [{
      name: 'ประมูลขาย',
      headers: ['รหัส', 'รายการ', 'หน่วยงาน', 'ราคากลาง', 'มูลค่าตามบัญชี'],
      rows: listing.map(a => [a.AssetID, a.AssetName, a.Department, Number(a.ReferencePrice) || 0, Number(a.BookValue) || 0])
    }]);
    MailApp.sendEmail({
      to: recipients.join(','),
      subject: 'สรุปรายการประมูลขาย — ' + CONFIG.COMPANY_NAME,
      htmlBody: html,
      attachments: [xlsxBlob]
    });
    logActivity_('', 'ADMIN_SEND_AUCTION_SUMMARY', 'admin', 'ส่งอีเมลสรุปรายการประมูลขาย ' + listing.length + ' รายการ ให้ ' + recipients.join(', '));
    return { ok: true, data: { count: listing.length, recipients } };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

// ช่วงราคากลาง (rank) สำหรับหน้าประมูลขาย — Admin กำหนดเองได้ที่หน้าตั้งค่า เก็บเป็น JSON ใน Script Properties
// การอ่านค่านี้ (getAuctionPriceBrackets) ไม่ต้องใช้รหัสผ่านตั้งใจ เพราะหน้าประมูลขายเปิดดูได้โดยไม่ต้องล็อกอิน
// ทุกคนที่เห็นหน้านี้ต้องเห็นช่วงราคาเดียวกันเพื่อจัดกลุ่มรายการได้ถูกต้อง
const AUCTION_PRICE_BRACKETS_PROP = 'AUCTION_PRICE_BRACKETS';
const DEFAULT_AUCTION_PRICE_BRACKETS = [
  { label: '1 - 1,000', min: 0, max: 1000, defaultPrice: 100 },
  { label: '1,000 - 5,000', min: 1000, max: 5000, defaultPrice: 1000 },
  { label: '5,000 - 10,000', min: 5000, max: 10000, defaultPrice: 5000 },
  { label: 'มากกว่า 10,000', min: 10000, max: null, defaultPrice: null }
];
function getAuctionPriceBrackets_() {
  const raw = PropertiesService.getScriptProperties().getProperty(AUCTION_PRICE_BRACKETS_PROP);
  if (!raw) return DEFAULT_AUCTION_PRICE_BRACKETS;
  try {
    const parsed = JSON.parse(raw);
    if (Array.isArray(parsed) && parsed.length) return parsed;
  } catch (err) { /* ข้อมูลเสีย ใช้ค่าเริ่มต้นแทน */ }
  return DEFAULT_AUCTION_PRICE_BRACKETS;
}
function adminSaveAuctionPriceBrackets_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const brackets = body.brackets;
  if (!Array.isArray(brackets) || !brackets.length) return { ok: false, error: 'กรุณาระบุช่วงราคาอย่างน้อย 1 ช่วง' };
  const cleaned = [];
  for (const b of brackets) {
    const min = parseFloat(b.min);
    const max = (b.max === '' || b.max === null || b.max === undefined) ? null : parseFloat(b.max);
    if (isNaN(min) || min < 0) return { ok: false, error: 'ค่าต่ำสุดของช่วงราคาต้องเป็นตัวเลขไม่ติดลบ' };
    if (max !== null && (isNaN(max) || max <= min)) return { ok: false, error: 'ค่าสูงสุดของช่วงราคาต้องมากกว่าค่าต่ำสุด' };
    let defaultPrice = (b.defaultPrice === '' || b.defaultPrice === null || b.defaultPrice === undefined) ? null : parseFloat(b.defaultPrice);
    if (defaultPrice !== null && isNaN(defaultPrice)) defaultPrice = null;
    cleaned.push({
      label: String(b.label || '').trim() || (max !== null ? (min + ' - ' + max) : ('มากกว่า ' + min)),
      min: min, max: max, defaultPrice: defaultPrice
    });
  }
  cleaned.sort((a, b) => a.min - b.min);
  PropertiesService.getScriptProperties().setProperty(AUCTION_PRICE_BRACKETS_PROP, JSON.stringify(cleaned));
  logActivity_('', 'ADMIN_SET_AUCTION_BRACKETS', 'admin', 'ตั้งค่าช่วงราคากลางหน้าประมูลขาย ' + cleaned.length + ' ช่วง');
  return { ok: true };
}

// เนื้อหาหน้าแรกของ "ประมูลขาย" (ก่อนเข้าดูรายการสินค้า) — Admin แก้ไขได้ทั้งหมดที่หน้าตั้งค่า
// (หัวข้อ, คำอธิบายประเภทสินค้าทั้ง 2 แบบ, ข้อความวิธีร่วมประมูล+ไทม์ไลน์) ยกเว้นตารางเกณฑ์ราคา Rank
// (เข้าประมูลได้ 2 ทาง: ตัดชำรุดอนุมัติแล้วทุกรายการ หรือขายออกที่เลือกช่องทาง 'ประมูล' ตอนสร้างใบขายออก — ดู getSaleAuctionChannelMap_)
// ซึ่งดึงจากช่วงราคากลางที่ตั้งไว้แยกต่างหากอยู่แล้ว (ดู getAuctionPriceBrackets)
// อ่านได้โดยไม่ต้องรหัสผ่าน เพราะหน้าประมูลขายเปิดดูได้โดยไม่ต้องล็อกอิน เหมือน getAuctionPublicEnabled/getAuctionPriceBrackets
const AUCTION_INTRO_TITLE_PROP = 'AUCTION_INTRO_TITLE';
const DEFAULT_AUCTION_INTRO_TITLE = 'สรุปขั้นตอนการประมูลสินค้า';
const AUCTION_SALE_NOTE_PROP = 'AUCTION_SALE_NOTE';
const DEFAULT_AUCTION_SALE_NOTE = 'ทรัพย์สินขายออกที่เลือกช่องทางประมูล';
const AUCTION_WRITEOFF_NOTE_PROP = 'AUCTION_WRITEOFF_NOTE';
const DEFAULT_AUCTION_WRITEOFF_NOTE = 'สินค้าชำรุด';
const AUCTION_INTRO_NOTE_PROP = 'AUCTION_INTRO_NOTE';
const DEFAULT_AUCTION_INTRO_NOTE =
  'ผู้ที่สนใจให้จัดส่งข้อมูลต่อไปนี้มาที่ ฝ่ายจัดซื้อ\n' +
  '- รหัสสินค้า\n' +
  '- ชื่อสินค้า\n' +
  '- ราคาที่ต้องการประมูล (ต้องไม่ต่ำกว่าราคาเริ่มต้นตาม Rank)\n\n' +
  'ไทม์ไลน์สำคัญ\n' +
  '- ส่งใบประมูลมาที่ฝ่ายจัดซื้อ ภายใน 15 กันยายน 2569\n' +
  '- ประกาศผลผู้ชนะการประมูล 18 กันยายน 2569\n' +
  '- ชำระเงิน & รับสินค้า ภายใน 25 กันยายน 2569\n\n' +
  'การชำระเงินและรับสินค้าในวัน-เวลาทำการเท่านั้น';
function getAuctionIntroContent_() {
  const props = PropertiesService.getScriptProperties();
  return {
    title: props.getProperty(AUCTION_INTRO_TITLE_PROP) || DEFAULT_AUCTION_INTRO_TITLE,
    saleNote: props.getProperty(AUCTION_SALE_NOTE_PROP) || DEFAULT_AUCTION_SALE_NOTE,
    writeoffNote: props.getProperty(AUCTION_WRITEOFF_NOTE_PROP) || DEFAULT_AUCTION_WRITEOFF_NOTE,
    note: props.getProperty(AUCTION_INTRO_NOTE_PROP) || DEFAULT_AUCTION_INTRO_NOTE
  };
}
function adminSaveAuctionIntroContent_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const props = PropertiesService.getScriptProperties();
  props.setProperty(AUCTION_INTRO_TITLE_PROP, String(body.title || '').trim() || DEFAULT_AUCTION_INTRO_TITLE);
  props.setProperty(AUCTION_SALE_NOTE_PROP, String(body.saleNote || '').trim() || DEFAULT_AUCTION_SALE_NOTE);
  props.setProperty(AUCTION_WRITEOFF_NOTE_PROP, String(body.writeoffNote || '').trim() || DEFAULT_AUCTION_WRITEOFF_NOTE);
  props.setProperty(AUCTION_INTRO_NOTE_PROP, String(body.note || ''));
  logActivity_('', 'ADMIN_SET_AUCTION_INTRO_CONTENT', 'admin', 'แก้ไขเนื้อหาหน้าแรกประมูลขาย');
  return { ok: true };
}

// ราคาซาก (ScrapPrice) ถูกบังคับให้เท่ากับมูลค่าตามบัญชี (BookValue) เสมอ (ดู adminSaveAsset_/adminSyncFromSource_)
// ใช้ adminSyncScrapPriceToBookValue_ เพื่อไล่แก้ข้อมูลเก่าที่ยังไม่ตรงกันย้อนหลัง
function adminSyncScrapPriceToBookValue_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const sh = getSS_().getSheetByName(SHEETS.ASSETS);
  const values = sh.getDataRange().getValues();
  const headers = values[0];
  const idx = indexMap_(headers);
  if (idx.ScrapPrice === undefined || idx.BookValue === undefined) {
    return { ok: false, error: 'ไม่พบคอลัมน์ ScrapPrice หรือ BookValue ในชีต Assets กรุณารัน setup() ใหม่' };
  }
  // เขียนคอลัมน์ ScrapPrice กลับทีเดียวทั้งคอลัมน์ด้วย setValues แทน setValue ทีละแถวในลูป
  // (แต่ละ setValue คือ 1 API call — ชีตที่มีทรัพย์สินหลักพันรายการจะช้ามากถ้าเขียนทีละเซลล์)
  let fixedCount = 0;
  const scrapCol = [];
  for (let i = 1; i < values.length; i++) {
    const bookValue = values[i][idx.BookValue] || 0;
    const scrapPrice = values[i][idx.ScrapPrice] || 0;
    if (String(bookValue) !== String(scrapPrice) && parseFloat(bookValue) !== parseFloat(scrapPrice)) {
      scrapCol.push([bookValue]);
      fixedCount++;
    } else {
      scrapCol.push([scrapPrice]);
    }
  }
  if (fixedCount) sh.getRange(2, idx.ScrapPrice + 1, scrapCol.length, 1).setValues(scrapCol);
  logActivity_('', 'ADMIN_SYNC_SCRAPPRICE', 'admin', 'ซิงค์ราคาซาก = มูลค่าตามบัญชีย้อนหลัง ' + fixedCount + ' รายการ');
  return { ok: true, data: { fixedCount } };
}

// setAssetsTag_ เขียนแท็ก "ขาย"/"ชำรุด" ให้อัตโนมัติเฉพาะตอนใบขาย/ตัดชำรุดอนุมัติใหม่นับจากตอนที่เพิ่มฟีเจอร์นี้
// (ดู createSale_/createWriteOff_/decideSale_/decideWriteOff_) — รายการที่ขาย/ตัดชำรุดไปแล้ว "ก่อนหน้านั้น" ไม่ถูกไล่ย้อนหลังให้
// ฟังก์ชันนี้ให้ Admin กดครั้งเดียวเพื่อไล่เช็คสถานะจริง (ตามเอกสารที่อนุมัติแล้วทั้งหมด) แล้วปรับ Tag ในชีต Assets ให้ตรงกันย้อนหลัง
function adminBackfillAssetTags_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const disposed = getDisposedAssetStatus_();
  const soldIds = [];
  const writtenOffIds = [];
  Object.keys(disposed).forEach(assetId => {
    if (disposed[assetId] === 'Sold') soldIds.push(assetId);
    else if (disposed[assetId] === 'WrittenOff') writtenOffIds.push(assetId);
  });
  setAssetsTag_(soldIds, 'ขาย');
  setAssetsTag_(writtenOffIds, 'ชำรุด');
  logActivity_('', 'ADMIN_BACKFILL_TAGS', 'admin', 'ซิงค์แท็กสถานะย้อนหลัง: ขาย ' + soldIds.length + ' รายการ ตัดชำรุด ' + writtenOffIds.length + ' รายการ');
  return { ok: true, data: { soldCount: soldIds.length, writtenOffCount: writtenOffIds.length } };
}

// ก่อนแก้บั๊ก adminRecordOffSystemSale_ (ดูประวัติ git) ฟังก์ชันบันทึกขายนอกระบบสร้างใบขายออกอย่างเดียว ไม่เคยปัก
// AuctionSold=true ในชีต Assets เลย ทำให้ทรัพย์สินที่บันทึกขายนอกระบบไปแล้ว "ก่อนหน้า" ที่แก้บั๊ก ยังค้างแสดงอยู่ใน
// หน้าประมูลขายสาธารณะ/ตาราง "รายการที่ส่งประมูลแล้ว" ต่อไปทั้งที่ขายไปแล้วจริง (ซิงค์แท็กสถานะย้อนหลังด้านบนแก้ได้
// แค่ Tag ไม่ได้แก้ AuctionSold) ฟังก์ชันนี้ไล่หาเฉพาะทรัพย์สินที่มีใบขายออกอนุมัติแล้วช่องทาง "นอกระบบ" แต่ AuctionSold
// ยังไม่ true แล้วปักให้ถูกต้องย้อนหลัง — เจาะจงเฉพาะช่องทาง "นอกระบบ" เท่านั้น (ไม่แตะช่องทาง "ประมูล" ที่ SendToAuction
// =true/AuctionSold=false เป็นสถานะปกติของรายการที่ "กำลังรอผลประมูลอยู่จริง" ไม่ใช่บั๊ก — ถ้าไปปักผิดจะเท่ากับลบ
// รายการที่ยังเปิดประมูลอยู่จริงออกจากหน้าประมูลขายสาธารณะโดยไม่ตั้งใจ)
function adminBackfillOffSystemAuctionSold_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const assetsRaw = getAssetsRaw_();
  const fixedIds = [];
  assetsRaw.forEach(a => {
    const assetId = String(a.AssetID);
    if (String(a.AuctionSold).toLowerCase() === 'true') return; // ถูกต้องอยู่แล้ว ไม่ต้องแก้
    const saleInfo = findApprovedSaleInfoForAsset_(assetId);
    if (!saleInfo || saleInfo.Channel !== 'นอกระบบ') return; // เจาะจงเฉพาะใบขายออกช่องทาง "นอกระบบ" เท่านั้น
    const buyer = saleInfo.Buyer || 'ไม่ระบุ';
    const soldPrice = Number(saleInfo.SalePrice) || 0;
    adminSetAuctionSold_({ password: body.password, assetId: assetId, assetName: a.AssetName, sold: true, buyer: buyer, soldPrice: soldPrice });
    fixedIds.push(assetId);
  });
  logActivity_('', 'ADMIN_BACKFILL_OFFSYSTEM_AUCTIONSOLD', 'admin', 'ซิงค์สถานะขายแล้วย้อนหลังสำหรับรายการขายนอกระบบเก่า: ' + fixedIds.length + ' รายการ' + (fixedIds.length ? ' (' + fixedIds.join(', ') + ')' : ''));
  return { ok: true, data: { fixedCount: fixedIds.length, fixedIds: fixedIds } };
}

// ก่อนแก้ adminMoveSaleToDirect_ (ดูประวัติ git) ปุ่ม "ส่งกลับไปรอขาย" ที่หน้า "คัดเลือกรายการประมูล" เคยสร้างใบขายออก
// ใหม่ช่องทาง "ขาย" ให้อัตโนมัติทันที (อนุมัติอัตโนมัติ ผู้ซื้อว่างเปล่า ราคาดึงมาจากใบเดิม) แทนที่จะคืนสถานะทรัพย์สิน
// กลับเป็น "ใช้งานปกติ" แบบปัจจุบัน — ทรัพย์สินที่เคยถูกย้ายด้วยปุ่มนี้ "ก่อนแก้บั๊ก" จึงค้างเป็นใบขายออกที่อนุมัติแล้ว
// (สถานะ "ขายแล้ว") โดยไม่มีผู้ซื้อ/ราคาจริงเลย ไม่โผล่ที่หน้า "รายการทรัพย์สิน" ให้กำหนดราคา/ผู้ซื้อต่อ — ฟังก์ชันนี้
// ไล่หาเฉพาะใบขายออกที่สร้างจากปุ่มนี้ "ก่อน" แก้บั๊ก (เจาะจงด้วยข้อความ Remark/ApproverComment ที่ปุ่มเก่าเขียนไว้
// ตรงตัว + ต้องยังไม่มีผู้ซื้อ — ปุ่มใหม่ไม่เขียนข้อความแบบนี้แล้ว และใบที่มีผู้ซื้อแล้วแปลว่า Admin กรอกข้อมูลเพิ่ม
// เองแล้วจริง จึงไม่แตะ) แล้วยกเลิกใบเหล่านั้น คืนสถานะทรัพย์สินกลับเป็น "ใช้งานปกติ" ให้ตรงกับพฤติกรรมที่ถูกต้องตอนนี้
function adminBackfillMoveSaleToDirectDocs_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };

  const saleSh = getSS_().getSheetByName(SHEETS.SALES);
  const saleValues = saleSh.getDataRange().getValues();
  const saleIdx = indexMap_(saleValues[0]);
  const targetSaleIdRows = {}; // saleId -> rowNum
  for (let i = 1; i < saleValues.length; i++) {
    const r = saleValues[i];
    if (r[saleIdx.Status] !== STATUS.APPROVED) continue;
    if (saleIdx.Channel === undefined || String(r[saleIdx.Channel]) !== 'ขาย') continue;
    if (saleIdx.Buyer !== undefined && String(r[saleIdx.Buyer] || '').trim() !== '') continue; // มีผู้ซื้อแล้วจริง ไม่ใช่ของค้าง ไม่แตะ
    const remark = saleIdx.Remark !== undefined ? String(r[saleIdx.Remark] || '') : '';
    const approverComment = saleIdx.ApproverComment !== undefined ? String(r[saleIdx.ApproverComment] || '') : '';
    if (remark.indexOf('ย้ายมาจากใบขายออกช่องทางประมูล') !== 0) continue;
    if (approverComment.indexOf('Admin ย้ายช่องทางจากประมูลเป็นขายตรง') === -1) continue;
    targetSaleIdRows[String(r[saleIdx.SaleID])] = i + 1;
  }
  if (!Object.keys(targetSaleIdRows).length) return { ok: true, data: { fixedCount: 0, fixedIds: [] } };

  const itemSh = getSS_().getSheetByName(SHEETS.SALE_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemIdx = indexMap_(itemValues[0]);
  if (itemIdx.Voided === undefined) return { ok: false, error: 'ไม่พบคอลัมน์ Voided ในชีตใบขายออก กรุณาให้ Admin รันฟังก์ชัน setup() ใหม่ก่อน' };
  const fixedAssetIds = [];
  for (let i = 1; i < itemValues.length; i++) {
    const r = itemValues[i];
    const saleId = String(r[itemIdx.SaleID]);
    if (!targetSaleIdRows[saleId]) continue;
    const voided = String(r[itemIdx.Voided]).toLowerCase() === 'true';
    if (voided) continue;
    itemSh.getRange(i + 1, itemIdx.Voided + 1).setValue('TRUE');
    fixedAssetIds.push(String(r[itemIdx.AssetID]));
  }

  Object.keys(targetSaleIdRows).forEach(saleId => {
    saleSh.getRange(targetSaleIdRows[saleId], saleIdx.Status + 1).setValue(STATUS.VOIDED);
  });

  if (fixedAssetIds.length) {
    const assetsSh = getSS_().getSheetByName(SHEETS.ASSETS);
    const assetsValues = assetsSh.getDataRange().getValues();
    const assetsIdx = indexMap_(assetsValues[0]);
    const fixSet = {};
    fixedAssetIds.forEach(id => { fixSet[id] = true; });
    const auctionFieldCols = ['SendToAuction', 'AuctionReferencePrice', 'AuctionSold', 'AuctionBuyer', 'AuctionSoldPrice', 'AuctionSoldAt']
      .filter(f => assetsIdx[f] !== undefined)
      .map(f => ({ col: assetsIdx[f] + 1, value: f === 'SendToAuction' || f === 'AuctionSold' ? 'FALSE' : '' }));
    for (let i = 1; i < assetsValues.length; i++) {
      const assetId = String(assetsValues[i][assetsIdx.AssetID]);
      if (!fixSet[assetId]) continue;
      auctionFieldCols.forEach(f => { assetsSh.getRange(i + 1, f.col).setValue(f.value); });
    }
    setAssetsTag_(fixedAssetIds, 'ใช้งาน');
    invalidateDisposedAssetStatusCache_();
  }

  logActivity_('', 'ADMIN_BACKFILL_MOVE_SALE_TO_DIRECT', 'admin',
    'ยกเลิกใบขายออกที่สร้างอัตโนมัติจากปุ่ม "ส่งกลับไปรอขาย" รุ่นเก่า (ก่อนแก้บั๊ก) และคืนสถานะทรัพย์สินกลับเป็นใช้งานปกติ: ' +
    fixedAssetIds.length + ' รายการ' + (fixedAssetIds.length ? ' (' + fixedAssetIds.join(', ') + ')' : ''));

  return { ok: true, data: { fixedCount: fixedAssetIds.length, fixedIds: fixedAssetIds } };
}

// adminMoveSaleToDirect_/adminBackfillMoveSaleToDirectDocs_ เคยแค่คืนสถานะทรัพย์สินเป็น "ใช้งานปกติ" เฉยๆ (ไม่ได้
// เข้าคิวรอขายด้วย) ทำให้ทรัพย์สินกลุ่มนี้ปนกับทรัพย์สินใช้งานทั่วไปในหน้า "รายการทรัพย์สิน" มองไม่ออกว่าเป็นรายการที่
// เพิ่งส่งกลับมารอขาย — ตอนนี้ adminMoveSaleToDirect_ เข้าคิวรอขาย (Purpose='Sale') ให้อัตโนมัติแล้วไปในตัว ไม่ต้องใช้
// ฟังก์ชันนี้อีกสำหรับการย้ายครั้งใหม่ — ฟังก์ชันนี้มีไว้แก้ไขย้อนหลังเฉพาะรายการที่ถูกคืนสถานะไปแล้ว "ก่อน" แก้ไขนี้
// เท่านั้น: ไล่หา AssetID จาก ActivityLog เฉพาะ action ที่ทำไปแล้วก่อนหน้า (ADMIN_MOVE_SALE_TO_PENDING/
// ADMIN_BACKFILL_MOVE_SALE_TO_DIRECT) แล้วเพิ่มเข้าคิวรอขายให้ย้อนหลัง เฉพาะที่ยังเป็น "ใช้งานอยู่" จริง (ไม่ได้ขาย/
// ตัดชำรุดไปแล้วหลังจากนั้น) และยังไม่ได้อยู่ในคิวรอใดๆ อยู่ก่อนแล้ว (กันไปแตะคิวที่ Admin ตั้งใจเลือกเองภายหลัง)
function adminBackfillQueuePendingSaleAssets_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };

  const logSh = getSS_().getSheetByName(SHEETS.LOG);
  const logValues = logSh.getDataRange().getValues();
  const logIdx = indexMap_(logValues[0]);
  const targetActions = { ADMIN_MOVE_SALE_TO_PENDING: true, ADMIN_BACKFILL_MOVE_SALE_TO_DIRECT: true };
  const candidateAssetIds = {};
  for (let i = 1; i < logValues.length; i++) {
    const action = String(logValues[i][logIdx.Action] || '');
    if (!targetActions[action]) continue;
    const detail = String(logValues[i][logIdx.Detail] || '');
    // รายชื่อ AssetID อยู่ท้ายสุดของข้อความเสมอ คั่นด้วย ", " (อยู่ในวงเล็บหรือหลัง : ท้ายสุด แล้วแต่ข้อความของแต่ละ
    // action) — จับช่วงท้ายสุดที่ไม่มี : ( ) ปนมาเองแบบยืดหยุ่น แทนที่จะ hard-code รูปแบบตายตัว
    const match = detail.match(/[:(]\s*([^:()]+)\)?\s*$/);
    if (!match) continue;
    match[1].split(',').map(s => s.trim().replace(/\)+$/, '')).forEach(id => { if (id) candidateAssetIds[id] = true; });
  }
  if (!Object.keys(candidateAssetIds).length) return { ok: true, data: { queuedCount: 0, queuedIds: [], skippedIds: [] } };

  const disposed = getDisposedAssetStatus_();
  const validAssetIds = {};
  getAssetsRaw_().forEach(a => { validAssetIds[String(a.AssetID)] = true; });

  const queueSh = getSS_().getSheetByName(SHEETS.TRANSFER_QUEUE);
  const queueValues = queueSh.getDataRange().getValues();
  const queueIdx = indexMap_(queueValues[0]);
  if (queueIdx.Purpose === undefined) return { ok: false, error: 'ชีต TransferQueue ยังไม่มีคอลัมน์ Purpose กรุณาให้ Admin รันฟังก์ชัน setup() ใหม่ก่อน' };
  const alreadyQueuedAssetIds = {};
  for (let i = 1; i < queueValues.length; i++) { alreadyQueuedAssetIds[String(queueValues[i][queueIdx.AssetID])] = true; }

  const queuedIds = [];
  const skippedIds = [];
  const newQueueRows = [];
  Object.keys(candidateAssetIds).forEach(assetId => {
    if (!validAssetIds[assetId]) return; // ไม่ใช่ AssetID จริง (ข้อความ log ที่ parse คลาดเคลื่อน) ข้ามเงียบๆ
    if (disposed[assetId]) { skippedIds.push(assetId); return; } // ขาย/ตัดชำรุดไปแล้วหลังจากนั้น ไม่แตะ
    if (alreadyQueuedAssetIds[assetId]) { skippedIds.push(assetId); return; } // อยู่ในคิวรอใดคิวหนึ่งอยู่แล้ว ไม่แตะ
    const row = queueValues[0].map(() => '');
    row[queueIdx.AssetID] = assetId;
    row[queueIdx.Purpose] = QUEUE_PURPOSES.SALE;
    row[queueIdx.AddedBy] = 'admin (แก้ไขย้อนหลัง - เข้าคิวรอขาย)';
    row[queueIdx.AddedAt] = new Date();
    newQueueRows.push(row);
    queuedIds.push(assetId);
  });

  if (newQueueRows.length) {
    queueSh.getRange(queueSh.getLastRow() + 1, 1, newQueueRows.length, queueValues[0].length).setValues(newQueueRows);
  }

  logActivity_('', 'ADMIN_BACKFILL_QUEUE_PENDING_SALE', 'admin',
    'เพิ่มทรัพย์สินเข้าคิวรอขายย้อนหลัง (จากรายการที่เคยส่งกลับไปรอขาย/แก้ไขย้อนหลังก่อนหน้านี้): ' + queuedIds.length + ' รายการ' +
    (queuedIds.length ? ' (' + queuedIds.join(', ') + ')' : '') +
    (skippedIds.length ? ' — ข้าม ' + skippedIds.length + ' รายการ (ขาย/ตัดชำรุดไปแล้ว หรืออยู่ในคิวอื่นแล้ว)' : ''));

  return { ok: true, data: { queuedCount: queuedIds.length, queuedIds: queuedIds, skippedIds: skippedIds } };
}

// ตรวจสอบหาทรัพย์สินที่มี "สถานะซ้ำซ้อน/ขัดแย้งกัน" ทั่วทั้งระบบ — เครื่องมือตรวจสอบเฉยๆ (ไม่แก้ไขข้อมูลให้อัตโนมัติ
// ยกเว้นข้อ 4 ที่แนะนำให้ไปกดปุ่มซิงค์แท็กต่อ) ใช้ตรวจจับความผิดปกติที่ไม่ควรเกิดขึ้นได้ตามกติกาปกติของระบบ แต่เกิดขึ้น
// ได้จากข้อมูลเก่าก่อนแก้บั๊ก หรือจากการแก้ไขชีตตรงๆ นอกแอป:
// 1) ทรัพย์สินชิ้นเดียวกันมีใบขายออกที่อนุมัติแล้ว (ไม่ถูก void) มากกว่า 1 ใบพร้อมกัน — ขายซ้ำซ้อนจริง
// 2) ทรัพย์สินชิ้นเดียวกันมีใบตัดชำรุดที่อนุมัติแล้ว (ไม่ถูก void) มากกว่า 1 ใบพร้อมกัน
// 3) ทรัพย์สินชิ้นเดียวกันอยู่ในคิวรอ (TransferQueue) มากกว่า 1 ประเภทพร้อมกัน (โอนย้าย/ขาย/ตัดชำรุด) ทั้งที่กติกา
//    ปกติเลือกได้ทีละประเภทเดียวเท่านั้น (ดู addToAssetQueue_)
// 4) Tag ในชีต Assets ไม่ตรงกับสถานะที่คำนวณสดจริง (เหมือนที่ "ซิงค์แท็กสถานะย้อนหลัง" แก้ให้ แต่ตัวนี้แค่รายงาน
//    ให้เห็นก่อนว่ามีกี่รายการและเป็นรายการไหนบ้าง)
// 5) ทรัพย์สินที่สถานะจริงยัง "ใช้งานปกติ" (ไม่มีใบขาย/ตัดชำรุดอนุมัติแล้วเลย) แต่ยังมีธงประมูล (SendToAuction/
//    AuctionSold) ค้างอยู่ — ปกติควรถูกล้างไปแล้วตอนคืนสถานะ (clearAuctionSelection_) ถ้ายังเจอแปลว่าผิดปกติ
function adminCheckDuplicateAssetStatus_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const issues = [];

  const saleSh = getSS_().getSheetByName(SHEETS.SALES);
  const saleValues = saleSh.getDataRange().getValues();
  const saleIdx = indexMap_(saleValues.shift());
  const approvedSaleDocs = {};
  saleValues.forEach(r => {
    if (r[saleIdx.Status] === STATUS.APPROVED) {
      approvedSaleDocs[String(r[saleIdx.SaleID])] = {
        RunningNo: r[saleIdx.RunningNo] || '',
        Buyer: r[saleIdx.Buyer] || '',
        Channel: saleIdx.Channel !== undefined ? String(r[saleIdx.Channel] || '') : ''
      };
    }
  });
  const saleItemSh = getSS_().getSheetByName(SHEETS.SALE_ITEMS);
  const saleItemValues = saleItemSh.getDataRange().getValues();
  const saleItemIdx = indexMap_(saleItemValues.shift());
  const saleHitsByAsset = {};
  saleItemValues.forEach(r => {
    const voided = saleItemIdx.Voided !== undefined && String(r[saleItemIdx.Voided]).toLowerCase() === 'true';
    if (voided) return;
    const doc = approvedSaleDocs[String(r[saleItemIdx.SaleID])];
    if (!doc) return;
    const assetId = String(r[saleItemIdx.AssetID]);
    if (!saleHitsByAsset[assetId]) saleHitsByAsset[assetId] = [];
    saleHitsByAsset[assetId].push(doc.RunningNo + (doc.Buyer ? ' (ผู้ซื้อ ' + doc.Buyer + ')' : '') + (doc.Channel ? ' [' + doc.Channel + ']' : ''));
  });
  Object.keys(saleHitsByAsset).forEach(assetId => {
    const hits = saleHitsByAsset[assetId];
    if (hits.length > 1) issues.push({ AssetID: assetId, Type: 'DuplicateSale', Detail: 'มีใบขายออกที่อนุมัติแล้ว ' + hits.length + ' ใบพร้อมกัน: ' + hits.join(', ') });
  });

  const woSh = getSS_().getSheetByName(SHEETS.WRITEOFFS);
  const woValues = woSh.getDataRange().getValues();
  const woIdx = indexMap_(woValues.shift());
  const approvedWoDocs = {};
  woValues.forEach(r => {
    if (r[woIdx.Status] === STATUS.APPROVED) approvedWoDocs[String(r[woIdx.WriteOffID])] = r[woIdx.RunningNo] || '';
  });
  const woItemSh = getSS_().getSheetByName(SHEETS.WRITEOFF_ITEMS);
  const woItemValues = woItemSh.getDataRange().getValues();
  const woItemIdx = indexMap_(woItemValues.shift());
  const woHitsByAsset = {};
  woItemValues.forEach(r => {
    const voided = woItemIdx.Voided !== undefined && String(r[woItemIdx.Voided]).toLowerCase() === 'true';
    if (voided) return;
    const runningNo = approvedWoDocs[String(r[woItemIdx.WriteOffID])];
    if (runningNo === undefined) return;
    const assetId = String(r[woItemIdx.AssetID]);
    if (!woHitsByAsset[assetId]) woHitsByAsset[assetId] = [];
    woHitsByAsset[assetId].push(runningNo);
  });
  Object.keys(woHitsByAsset).forEach(assetId => {
    const hits = woHitsByAsset[assetId];
    if (hits.length > 1) issues.push({ AssetID: assetId, Type: 'DuplicateWriteOff', Detail: 'มีใบตัดชำรุดที่อนุมัติแล้ว ' + hits.length + ' ใบพร้อมกัน: ' + hits.join(', ') });
  });

  const tqSh = getSS_().getSheetByName(SHEETS.TRANSFER_QUEUE);
  const tqValues = tqSh.getDataRange().getValues();
  const tqIdx = indexMap_(tqValues.shift());
  const queuePurposesByAsset = {};
  tqValues.forEach(r => {
    const assetId = String(r[tqIdx.AssetID]);
    if (!assetId) return;
    const purpose = (tqIdx.Purpose !== undefined && r[tqIdx.Purpose]) ? String(r[tqIdx.Purpose]) : QUEUE_PURPOSES.TRANSFER;
    if (!queuePurposesByAsset[assetId]) queuePurposesByAsset[assetId] = new Set();
    queuePurposesByAsset[assetId].add(purpose);
  });
  Object.keys(queuePurposesByAsset).forEach(assetId => {
    const purposes = Array.from(queuePurposesByAsset[assetId]);
    if (purposes.length > 1) {
      issues.push({ AssetID: assetId, Type: 'MultipleQueues', Detail: 'อยู่ในคิวรอพร้อมกันหลายประเภท: ' + purposes.map(p => QUEUE_PURPOSE_LABEL_TH[p] || p).join(', ') + ' (ใช้ปุ่ม "ล้างคิวซ้ำ" ที่หน้ารายการทรัพย์สินแก้ได้)' });
    }
  });

  const disposed = getDisposedAssetStatus_();
  const assetsRaw = getAssetsRaw_();
  assetsRaw.forEach(a => {
    const assetId = String(a.AssetID);
    const status = disposed[assetId] || 'Active';
    const expectedTag = tagForDisposedStatus_(status);
    if (a.Tag && a.Tag !== expectedTag) {
      issues.push({ AssetID: assetId, Type: 'TagMismatch', Detail: 'แท็กปัจจุบันคือ "' + a.Tag + '" แต่สถานะจริงควรเป็น "' + expectedTag + '" (กด "ซิงค์แท็กสถานะย้อนหลัง" เพื่อแก้)' });
    }
    if (status === 'Active' && (String(a.SendToAuction).toLowerCase() === 'true' || String(a.AuctionSold).toLowerCase() === 'true')) {
      issues.push({ AssetID: assetId, Type: 'OrphanedAuctionFlag', Detail: 'สถานะจริงเป็น "ใช้งานปกติ" (ไม่มีใบขาย/ตัดชำรุดอนุมัติแล้วเลย) แต่ยังมีธงประมูลค้างอยู่ (SendToAuction=' + a.SendToAuction + ', AuctionSold=' + a.AuctionSold + ')' });
    }
  });

  return { ok: true, data: { issues: issues, count: issues.length } };
}

function findSourceSheet_(srcSs) {
  const sheets = srcSs.getSheets();
  const matches = sheets.filter(function (s) { return s.getName().indexOf(SOURCE_SHEET_TAB_PREFIX) === 0; });
  if (matches.length) {
    matches.sort(function (a, b) { return b.getName().localeCompare(a.getName()); });
    return matches[0];
  }
  return srcSs.getSheetByName('ViewData') || sheets[0];
}

function adminGetSettings_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const notifyEmails = getNotifyEmails_();
  return { ok: true, data: { sourceSheetUrl: getSourceSheetUrl_(), accountingEmail: notifyEmails.accounting, gaEmail: notifyEmails.ga, auctionPublicEnabled: getAuctionPublicEnabled_() } };
}

// รวมข้อมูลตั้งค่าทั้งหมดที่หน้า "ตั้งค่า" ต้องใช้ตอนโหลดครั้งแรกไว้ใน request เดียว — เดิมหน้านี้ยิง ~13
// request แยกกัน (getDeptCodes, adminGetUsers, adminGetSettings, getNavVisibilitySettings, adminGetOnlineUsers,
// getAuctionPriceBrackets, getAuctionIntroContent, getAuctionClosedNotice, getAuctionBidListPublicEnabled,
// getAuctionWinnersPublicEnabled, getAuctionRoundInfo, adminGetAuctionWinnersPublicSettings,
// getAuctionIntroButtonsSettings) ตอนโหลดหน้า ทำให้ช้าเพราะแต่ละ request มี overhead ของตัวเอง (เปิด/ตรวจสอบสิทธิ์)
// ซึ่งกินเวลามากกว่าการคำนวณจริงฝั่ง backend เสียอีก — ฟังก์ชันนี้เรียกฟังก์ชันเดิมทุกตัวซ้ำ (ไม่เขียน logic ใหม่
// กันพฤติกรรมคลาดเคลื่อน) แค่รวมผลลัพธ์ไว้ใน response เดียว action เดิมของแต่ละตัวยังคงอยู่ตามปกติ (ใช้ตอนโหลด
// ซ้ำหลังบันทึกค่าแต่ละจุด ไม่ต้องโหลดทั้งหน้าใหม่)
function getSettingsBundle_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };

  const usersRes = getUsers_(body);
  const settingsRes = adminGetSettings_(body);
  const onlineRes = adminGetOnlineUsers_(body);
  const winnersPublicSettingsRes = adminGetAuctionWinnersPublicSettings_(body);

  return {
    ok: true,
    data: {
      deptCodes: getDeptCodes_(),
      users: usersRes.ok ? usersRes.data : [],
      settings: settingsRes.ok ? settingsRes.data : {},
      navVisibility: getNavVisibilitySettings_(),
      onlineUsers: onlineRes.ok ? onlineRes.data : { online: [] },
      auctionPriceBrackets: { brackets: getAuctionPriceBrackets_() },
      auctionIntroContent: getAuctionIntroContent_(),
      auctionClosedNotice: getAuctionClosedNotice_(),
      auctionSystemStatus: getAuctionSystemStatus_(),
      auctionBidListPublicEnabled: { enabled: getAuctionBidListPublicEnabled_() },
      auctionWinnersPublicEnabled: { enabled: getAuctionWinnersPublicEnabled_() },
      auctionRoundInfo: getAuctionRoundInfo_(),
      auctionWinnersPublicSettings: winnersPublicSettingsRes.ok ? winnersPublicSettingsRes.data : {},
      auctionIntroButtonsSettings: getAuctionIntroButtonsSettings_()
    }
  };
}

function adminSaveSourceSheetLink_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const url = String(body.url || '').trim();
  if (url && !/^https:\/\/docs\.google\.com\/spreadsheets\//.test(url)) {
    return { ok: false, error: 'กรุณาระบุลิงก์ Google Sheets ที่ถูกต้อง (https://docs.google.com/spreadsheets/...)' };
  }
  PropertiesService.getScriptProperties().setProperty(SOURCE_SHEET_URL_PROP, url);
  logActivity_('', 'ADMIN_SET_SOURCE_LINK', 'admin', 'ตั้งค่าลิงก์ข้อมูลต้นทาง');
  return { ok: true };
}

// ============================================================
// NOTIFY ACCOUNTING/GA — ปุ่ม "แจ้งบัญชี/GA" ในตารางรายการใบโอนย้าย/ขายออก/ตัดชำรุด แสดงเฉพาะเอกสารที่อนุมัติแล้ว
// อีเมลปลายทางตั้งค่าได้จากหน้า "ตั้งค่า" (ไม่ผูกกับ ApproverEmail ของหน่วยงานใดหน่วยงานหนึ่ง เพราะฝ่ายบัญชี/GA
// ต้องได้รับแจ้งทุกเอกสารโดยไม่ขึ้นกับว่าใครเป็นผู้อนุมัติ)
const ACCOUNTING_NOTIFY_EMAIL_PROP = 'ACCOUNTING_NOTIFY_EMAIL';
const GA_NOTIFY_EMAIL_PROP = 'GA_NOTIFY_EMAIL';

function getNotifyEmails_() {
  const props = PropertiesService.getScriptProperties();
  return {
    accounting: props.getProperty(ACCOUNTING_NOTIFY_EMAIL_PROP) || '',
    ga: props.getProperty(GA_NOTIFY_EMAIL_PROP) || ''
  };
}

function adminSaveNotifyEmails_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const accounting = String(body.accountingEmail || '').trim();
  const ga = String(body.gaEmail || '').trim();
  PropertiesService.getScriptProperties().setProperty(ACCOUNTING_NOTIFY_EMAIL_PROP, accounting);
  PropertiesService.getScriptProperties().setProperty(GA_NOTIFY_EMAIL_PROP, ga);
  logActivity_('', 'ADMIN_SET_NOTIFY_EMAILS', 'admin', 'ตั้งค่าอีเมลแจ้งเตือนฝ่ายบัญชี/GA');
  return { ok: true };
}

const NOTIFY_DOC_LABELS_TH = { transfer: 'ใบโอนย้ายทรัพย์สิน', sale: 'ใบขายออกทรัพย์สิน', writeoff: 'ใบตัดชำรุดทรัพย์สิน' };

function notifyAccountingGA_(body) {
  const user = getRequestingUser_(body.password);
  if (!user) return { ok: false, error: 'กรุณาเข้าสู่ระบบก่อนแจ้งเตือน' };
  const docType = body.docType;
  const id = String(body.id || '').trim();
  const docLabel = NOTIFY_DOC_LABELS_TH[docType];
  if (!docLabel || !id) return { ok: false, error: 'ข้อมูลเอกสารไม่ถูกต้อง' };

  const emails = getNotifyEmails_();
  const recipients = [emails.accounting, emails.ga].filter(Boolean);
  if (!recipients.length) return { ok: false, error: 'ยังไม่ได้ตั้งค่าอีเมลฝ่ายบัญชี/GA กรุณาตั้งค่าในหน้า "ตั้งค่า" ก่อน' };

  let found, items, sheetName;
  if (docType === 'transfer') { found = findTransferRow_(id); items = found ? getTransferItems_(id) : []; sheetName = SHEETS.TRANSFERS; }
  else if (docType === 'sale') { found = findSaleRow_(id); items = found ? getSaleItems_(id) : []; sheetName = SHEETS.SALES; }
  else { found = findWriteOffRow_(id); items = found ? getWriteOffItems_(id) : []; sheetName = SHEETS.WRITEOFFS; }
  if (!found) return { ok: false, error: 'ไม่พบเอกสารนี้' };
  if (found.obj.Status !== STATUS.APPROVED) return { ok: false, error: 'แจ้งเตือนได้เฉพาะเอกสารที่อนุมัติแล้วเท่านั้น' };

  try {
    const itemsHtml = items.map((it, i) => (
      '<tr>' +
      '<td style="border:1px solid #ddd;padding:6px;text-align:center;">' + (i + 1) + '</td>' +
      '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(it.AssetID) + '</td>' +
      '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(it.AssetName) + '</td>' +
      '</tr>'
    )).join('');
    const html =
      '<div style="font-family:Sarabun,Arial,sans-serif;max-width:640px;margin:auto;">' +
      '<h2 style="color:#1a3c6e;">' + escapeHtml_(CONFIG.COMPANY_NAME) + '</h2>' +
      '<h3>' + docLabel + ' เลขที่ ' + escapeHtml_(found.obj.RunningNo) + ' — อนุมัติแล้ว</h3>' +
      '<p>เรียน ฝ่ายบัญชี และ GA เพื่อทราบ — เอกสารนี้ได้รับการอนุมัติเรียบร้อยแล้ว</p>' +
      '<p><b>หน่วยงาน:</b> ' + escapeHtml_(found.obj.FromDept || '-') + '</p>' +
      '<table style="border-collapse:collapse;width:100%;font-size:13px;">' +
      '<tr style="background:#f0f4f8;"><th style="border:1px solid #ddd;padding:6px;">#</th><th style="border:1px solid #ddd;padding:6px;">รหัส</th><th style="border:1px solid #ddd;padding:6px;">รายการ</th></tr>' +
      itemsHtml +
      '</table>' +
      '</div>';
    MailApp.sendEmail({ to: recipients.join(','), subject: '[อนุมัติแล้ว] ' + docLabel + ' ' + found.obj.RunningNo + ' — ' + CONFIG.COMPANY_NAME, htmlBody: html });

    // บันทึกเวลาที่ส่งแจ้งเตือนไว้ในชีตเอกสาร ให้หน้ารายการแสดงสถานะ "ส่งแล้ว/ยังไม่ส่ง" ได้
    // (guard idx.NotifiedAt !== undefined เผื่อยังไม่ได้รัน setup() ใหม่เพื่อเพิ่มคอลัมน์นี้)
    if (found.idx.NotifiedAt !== undefined) {
      const sh = getSS_().getSheetByName(sheetName);
      sh.getRange(found.rowNum, found.idx.NotifiedAt + 1).setValue(new Date());
    }

    logActivity_(id, 'NOTIFY_ACCOUNTING_GA', user.username, 'แจ้งเตือนฝ่ายบัญชี/GA สำหรับ' + docLabel + ' ' + found.obj.RunningNo);
    return { ok: true };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

// ดึงข้อมูลจากชีตต้นทาง จับคู่คอลัมน์ตามชื่อหัวตาราง: อัปเดตแถวที่มี AssetID ตรงกับที่มีอยู่แล้ว
// และเพิ่มแถวใหม่ให้กับ AssetID ที่ยังไม่มีในระบบ (ไม่ลบแถวเดิมที่ไม่พบในต้นทาง เพื่อไม่ทับรายการที่ Admin เพิ่ม/แก้ไขเองในระบบ)
// ป้ายกำกับฟิลด์ (ภาษาไทย) สำหรับสรุปรายละเอียดความไม่ตรงกันให้ผู้ใช้อ่านง่าย
const SYNC_FIELD_LABELS_TH = {
  AssetName: 'ชื่อทรัพย์สิน', Department: 'หน่วยงาน', Division: 'ฝ่าย', WorkGroup: 'กลุ่มงาน',
  PurchaseDate: 'วันที่ซื้อ', PurchasePrice: 'ราคาซื้อ', BookValue: 'มูลค่าตามบัญชี',
  Custodian: 'ผู้ดูแล', Location: 'สถานที่', MinSalePrice: 'ราคาขายขั้นต่ำ', ImageURL: 'รูปภาพ'
};

function normalizeCompareValue_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  if (typeof v === 'number') return String(Math.round(v * 100) / 100);
  return String(v == null ? '' : v).trim();
}

function valuesDiffer_(a, b) {
  return normalizeCompareValue_(a) !== normalizeCompareValue_(b);
}

// ดึงข้อมูลจากชีตต้นทางมาเทียบกับข้อมูลในระบบ: AssetID ใหม่ที่ยังไม่มี -> เพิ่มเข้ามาและติดป้าย "ข้อมูลใหม่จากบัญชี"
// AssetID ที่มีอยู่แล้วแต่บางฟิลด์ไม่ตรงกับที่มีในระบบ -> "ไม่อัปเดตค่าอัตโนมัติ" แค่ติดป้าย "ไม่ตรงกับบัญชี" พร้อมสรุปรายละเอียดไว้ให้ตรวจสอบเอง
// ป้ายทั้งสองแบบจะหายไปอัตโนมัติเมื่อมีคนแก้ไข/บันทึกทรัพย์สินรายการนั้น (ดู adminSaveAsset_)
function adminSyncFromSource_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const url = getSourceSheetUrl_();
  if (!url) return { ok: false, error: 'ยังไม่ได้ตั้งค่าลิงก์ Google Sheet ต้นทาง' };

  let srcSs;
  try {
    srcSs = SpreadsheetApp.openByUrl(url);
  } catch (err) {
    return { ok: false, error: 'เปิดลิงก์ Google Sheet ไม่สำเร็จ (ตรวจสอบลิงก์และสิทธิ์การเข้าถึง): ' + err };
  }
  const srcSheet = findSourceSheet_(srcSs);
  if (!srcSheet) return { ok: false, error: 'ไม่พบชีตข้อมูลในลิงก์ที่ระบุ' };

  const srcValues = srcSheet.getDataRange().getValues();
  if (srcValues.length < 2) return { ok: false, error: 'ไม่พบข้อมูลในชีตต้นทาง' };
  const srcHeaders = srcValues.shift();
  const srcIdx = indexMap_(srcHeaders);
  if (srcIdx.AssetID === undefined) return { ok: false, error: 'ไม่พบคอลัมน์ AssetID ในชีตต้นทาง' };

  const sh = getSS_().getSheetByName(SHEETS.ASSETS);
  const values = sh.getDataRange().getValues();
  const headers = values[0];
  const idx = indexMap_(headers);
  const localRowByAssetId = {};
  for (let i = 1; i < values.length; i++) {
    localRowByAssetId[String(values[i][idx.AssetID])] = i + 1;
  }

  const canFlag = idx.SyncFlag !== undefined && idx.SyncNote !== undefined;

  let mismatchCount = 0;
  let flagsDirty = false;
  const newRows = [];
  srcValues.forEach(srcRow => {
    const assetId = String(srcRow[srcIdx.AssetID] || '').trim();
    if (!assetId) return;
    const rowNum = localRowByAssetId[assetId];
    if (!rowNum) {
      const newRow = headers.map(() => '');
      newRow[idx.AssetID] = assetId;
      SOURCE_SYNC_FIELDS.forEach(f => {
        if (srcIdx[f] === undefined || idx[f] === undefined) return;
        newRow[idx[f]] = srcRow[srcIdx[f]];
      });
      // ราคาซาก = มูลค่าตามบัญชีเสมอ
      if (idx.ScrapPrice !== undefined) newRow[idx.ScrapPrice] = newRow[idx.BookValue];
      newRow[idx.UpdatedAt] = new Date();
      newRow[idx.SyncFlag] = 'New';
      newRows.push(newRow);
      return;
    }

    const mismatches = [];
    SOURCE_SYNC_FIELDS.forEach(f => {
      if (srcIdx[f] === undefined || idx[f] === undefined) return;
      const srcVal = srcRow[srcIdx[f]];
      const localVal = values[rowNum - 1][idx[f]];
      if (valuesDiffer_(srcVal, localVal)) {
        mismatches.push((SYNC_FIELD_LABELS_TH[f] || f) + ': บัญชีแจ้ง ' + normalizeCompareValue_(srcVal) + ' / ในระบบ ' + normalizeCompareValue_(localVal));
      }
    });

    // เขียนป้ายเตือนได้ก็ต่อเมื่อชีตมีคอลัมน์ SyncFlag/SyncNote แล้ว (รัน setup() ใหม่แล้ว) — แก้ค่าใน values ที่โหลดไว้
    // ในหน่วยความจำก่อน แล้วค่อยเขียนกลับทีเดียวทั้งคอลัมน์ด้านล่าง (setValue ทีละแถวในลูปแบบเดิมช้ามากเมื่อทรัพย์สิน
    // มีหลักร้อย/พันรายการ เพราะแต่ละ setValue คือ 1 API call ไปยัง Sheets — นี่คือสาเหตุหลักที่การซิงค์ข้อมูลช้า)
    if (mismatches.length) {
      mismatchCount++;
      if (canFlag) {
        values[rowNum - 1][idx.SyncFlag] = 'Mismatch';
        values[rowNum - 1][idx.SyncNote] = mismatches.join('; ');
        flagsDirty = true;
      }
    } else if (canFlag && String(values[rowNum - 1][idx.SyncFlag] || '') === 'Mismatch') {
      values[rowNum - 1][idx.SyncFlag] = '';
      values[rowNum - 1][idx.SyncNote] = '';
      flagsDirty = true;
    }
  });

  if (newRows.length) {
    sh.getRange(sh.getLastRow() + 1, 1, newRows.length, headers.length).setValues(newRows);
  }
  if (flagsDirty) {
    const flagCol = values.slice(1).map(r => [r[idx.SyncFlag]]);
    const noteCol = values.slice(1).map(r => [r[idx.SyncNote]]);
    sh.getRange(2, idx.SyncFlag + 1, flagCol.length, 1).setValues(flagCol);
    sh.getRange(2, idx.SyncNote + 1, noteCol.length, 1).setValues(noteCol);
  }

  logActivity_('', 'ADMIN_SYNC_SOURCE', 'admin', 'ดึงข้อมูลจากลิงก์ต้นทาง (' + srcSheet.getName() + ') พบข้อมูลใหม่ ' + newRows.length + ' รายการ พบไม่ตรงกับบัญชี ' + mismatchCount + ' รายการ');

  return { ok: true, data: { mismatchCount, addedCount: newRows.length, sourceTabName: srcSheet.getName() } };
}

// ============================================================
// ASSET COUNT ROUND — ตรวจนับทรัพย์สินในมือเทียบกับระบบประจำรอบ (เช่น ทุกไตรมาส/ทุกปี)
// ============================================================
// Admin เปิดรอบตรวจนับครั้งเดียว ครอบคลุมทุกหน่วยงานพร้อมกัน (ไม่ใช่เปิดแยกทีละหน่วยงาน) — สแนปช็อตทรัพย์สินที่ "ใช้งาน
// อยู่" ทั้งหมด ณ ตอนเปิดรอบ (ไม่รวมที่ขาย/ตัดชำรุดไปแล้ว เพราะไม่มีตัวจริงให้ตรวจแล้ว) ลงชีต AssetCountItems โดย
// denormalize คอลัมน์ Department ติดไปกับแต่ละแถวเลย ให้แต่ละหน่วยงานกรองดูเฉพาะของตัวเองได้เร็ว ไม่ต้อง join กับชีต
// Assets ทุกครั้งที่โหลดหน้า — เปิดได้ทีละ 1 รอบเท่านั้น (ต้องปิดรอบเดิมก่อนถึงจะเปิดรอบใหม่ได้ กันข้อมูลสองรอบปนกัน)
function adminOpenAssetCountRound_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };

  const roundSh = getSS_().getSheetByName(SHEETS.ASSET_COUNT_ROUNDS);
  const roundValues = roundSh.getDataRange().getValues();
  const roundIdx = indexMap_(roundValues[0]);
  for (let i = 1; i < roundValues.length; i++) {
    if (roundValues[i][roundIdx.Status] === 'Open') {
      return { ok: false, error: 'มีรอบตรวจนับที่เปิดอยู่แล้ว (เลขที่ ' + roundValues[i][roundIdx.RunningNo] + ') กรุณาปิดรอบเดิมก่อนเปิดรอบใหม่' };
    }
  }

  const disposed = getDisposedAssetStatus_();
  const activeAssets = getAssetsRaw_().filter(a => !disposed[String(a.AssetID)]);
  if (!activeAssets.length) return { ok: false, error: 'ไม่พบทรัพย์สินที่ใช้งานอยู่ให้ตรวจนับ' };

  const now = new Date();
  const roundId = Utilities.getUuid();
  const buddhistYear = now.getFullYear() + 543;
  const yy = String(buddhistYear).slice(-2);
  let maxSeq = 0;
  for (let i = 1; i < roundValues.length; i++) {
    const rn = String(roundValues[i][roundIdx.RunningNo] || '');
    const m = rn.match(/^CHK\/(\d+)\/(\d+)$/);
    if (m && m[2] === yy) { const n = parseInt(m[1], 10); if (!isNaN(n) && n > maxSeq) maxSeq = n; }
  }
  const runningNo = 'CHK/' + ('000' + (maxSeq + 1)).slice(-3) + '/' + yy;

  const newRoundRow = roundValues[0].map(() => '');
  newRoundRow[roundIdx.RoundID] = roundId;
  newRoundRow[roundIdx.RunningNo] = runningNo;
  newRoundRow[roundIdx.CreatedAt] = now;
  newRoundRow[roundIdx.CreatedBy] = 'admin';
  newRoundRow[roundIdx.Status] = 'Open';
  newRoundRow[roundIdx.TotalItems] = activeAssets.length;
  roundSh.appendRow(newRoundRow);

  const itemSh = getSS_().getSheetByName(SHEETS.ASSET_COUNT_ITEMS);
  const itemHeaders = itemSh.getRange(1, 1, 1, itemSh.getLastColumn()).getValues()[0];
  const itemIdx = indexMap_(itemHeaders);
  const newItemRows = activeAssets.map(a => {
    const row = itemHeaders.map(() => '');
    row[itemIdx.RoundID] = roundId;
    row[itemIdx.AssetID] = a.AssetID;
    row[itemIdx.AssetName] = a.AssetName || '';
    row[itemIdx.Department] = a.Department || '';
    row[itemIdx.Status] = 'ยังไม่ตรวจ';
    return row;
  });
  itemSh.getRange(itemSh.getLastRow() + 1, 1, newItemRows.length, itemHeaders.length).setValues(newItemRows);

  logActivity_('', 'ADMIN_OPEN_ASSET_COUNT_ROUND', 'admin', 'เปิดรอบตรวจนับทรัพย์สิน ' + runningNo + ' ครอบคลุม ' + activeAssets.length + ' รายการ');
  return { ok: true, data: { roundId: roundId, runningNo: runningNo, totalItems: activeAssets.length } };
}

// หารอบตรวจนับที่ "เปิดอยู่" รอบเดียว (ถ้ามี) — ใช้ร่วมกันทั้งฝั่ง Admin และผู้ใช้ทั่วไป
function findOpenAssetCountRound_() {
  const roundSh = getSS_().getSheetByName(SHEETS.ASSET_COUNT_ROUNDS);
  const roundValues = roundSh.getDataRange().getValues();
  const roundIdx = indexMap_(roundValues[0]);
  for (let i = 1; i < roundValues.length; i++) {
    if (roundValues[i][roundIdx.Status] === 'Open') {
      return { rowNum: i + 1, obj: rowToObj_(roundValues[i], roundIdx) };
    }
  }
  return null;
}

// ผู้ใช้ทั่วไปดูเฉพาะทรัพย์สินของหน่วยงานตัวเองในรอบที่เปิดอยู่ (ไม่ต้องเป็น Admin) — Admin เรียกแบบไม่ระบุ
// department filter เห็นได้ทุกหน่วยงาน (ใช้หน้าเดียวกันดูภาพรวมได้ด้วย)
function getMyAssetCountItems_(body) {
  const user = getRequestingUser_(body.password);
  if (!user) return { ok: false, error: 'รหัสผ่านไม่ถูกต้อง กรุณาเข้าสู่ระบบใหม่' };

  const round = findOpenAssetCountRound_();
  if (!round) return { ok: true, data: { round: null, items: [] } };

  const itemSh = getSS_().getSheetByName(SHEETS.ASSET_COUNT_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemIdx = indexMap_(itemValues.shift());
  const infoMap = assetInfoMap_();
  const items = itemValues
    .filter(r => String(r[itemIdx.RoundID]) === round.obj.RoundID)
    .filter(r => user.role === 'admin' || canManageDept_(user, r[itemIdx.Department]))
    .map(r => {
      const obj = rowToObj_(r, itemIdx);
      const info = infoMap[String(obj.AssetID)] || {};
      obj.DisplayImage = info.DisplayImage || '';
      obj.Custodian = info.Custodian || '';
      return obj;
    });

  return { ok: true, data: { round: round.obj, items: items } };
}

// ข้อมูลปัจจุบันของทรัพย์สิน (ดึงจาก Assets sheet สด ไม่ได้ snapshot ไว้ตอนเปิดรอบ) ใช้ให้คนตรวจนับเห็นรูปภาพ/
// ผู้ดูแลประกอบรหัส/ชื่อตอนตรวจของจริง — คืนเป็น map AssetID -> { DisplayImage, Custodian }
function assetInfoMap_() {
  const map = {};
  getAssetsRaw_().forEach(a => { map[String(a.AssetID)] = { DisplayImage: a.DisplayImage || '', Custodian: a.Custodian || '' }; });
  return map;
}

// ทำเครื่องหมาย "พบ"/"ไม่พบ" ให้ทรัพย์สินที่ระบุ — รองรับเลือกหลายรายการพร้อมกัน (assetIds array) ทุกรายการได้สถานะ/
// หมายเหตุเดียวกัน (ใช้เวลาติ๊ก "พบ" ทีละหลายชิ้นพร้อมกันตอนตรวจเสร็จไว) ตรวจสิทธิ์หน่วยงานทีละรายการ (ผู้ใช้ทั่วไปทำ
// เครื่องหมายได้เฉพาะทรัพย์สินหน่วยงานตัวเอง) เขียนเป็นชุดเดียวไม่วนทีละแถว (ดู CLAUDE.md บทเรียนจากฟีเจอร์ "ส่งกลับ
// ไปรอขาย" ที่เคยช้าจนเกิน timeout ของ Apps Script เมื่อเลือกหลายสิบรายการพร้อมกัน)
function adminMarkAssetCountItems_(body) {
  const user = getRequestingUser_(body.password);
  if (!user) return { ok: false, error: 'รหัสผ่านไม่ถูกต้อง กรุณาเข้าสู่ระบบใหม่' };
  const roundId = String(body.roundId || '').trim();
  if (!roundId) return { ok: false, error: 'กรุณาระบุรอบตรวจนับ' };
  const assetIds = Array.isArray(body.assetIds) ? body.assetIds.map(id => String(id || '').trim()).filter(Boolean) : [];
  if (!assetIds.length) return { ok: false, error: 'กรุณาระบุรายการทรัพย์สินที่ต้องการทำเครื่องหมาย' };
  const keepStatus = !!body.keepStatus; // true = แก้ไขแค่หมายเหตุ ไม่เปลี่ยนสถานะ "พบ"/"ไม่พบ" เดิม
  const status = body.status === 'ไม่พบ' ? 'ไม่พบ' : 'พบ';
  // ไม่ส่ง note มาเลย (undefined) = ไม่แตะหมายเหตุเดิม เช่นตอนกด "ทำเครื่องหมายว่าพบ" แบบ bulk เฉยๆ
  // (เดิมบั๊ก: เขียนเป็นค่าว่างทับหมายเหตุเดิมเสมอ ทำให้หมายเหตุที่เพิ่งใส่ไว้หายไปถ้าถูกติ๊กมาร์คซ้ำ)
  const noteProvided = body.note !== undefined;
  const note = noteProvided ? String(body.note || '').trim() : '';

  const round = findOpenAssetCountRound_();
  if (!round || round.obj.RoundID !== roundId) return { ok: false, error: 'รอบตรวจนับนี้ปิดไปแล้ว หรือไม่พบรอบนี้ กรุณาโหลดหน้าใหม่' };

  const itemSh = getSS_().getSheetByName(SHEETS.ASSET_COUNT_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemIdx = indexMap_(itemValues[0]);
  const askSet = {};
  assetIds.forEach(id => { askSet[id] = true; });

  const now = new Date();
  const markedIds = [];
  const deniedIds = [];
  for (let i = 1; i < itemValues.length; i++) {
    const r = itemValues[i];
    if (String(r[itemIdx.RoundID]) !== roundId) continue;
    const assetId = String(r[itemIdx.AssetID]);
    if (!askSet[assetId]) continue;
    if (user.role !== 'admin' && !canManageDept_(user, r[itemIdx.Department])) { deniedIds.push(assetId); continue; }
    if (!keepStatus) itemSh.getRange(i + 1, itemIdx.Status + 1).setValue(status);
    if (noteProvided) itemSh.getRange(i + 1, itemIdx.Note + 1).setValue(note);
    itemSh.getRange(i + 1, itemIdx.CheckedBy + 1).setValue(user.username || '');
    itemSh.getRange(i + 1, itemIdx.CheckedAt + 1).setValue(now);
    markedIds.push(assetId);
  }

  if (!markedIds.length) return { ok: false, error: deniedIds.length ? 'ไม่มีสิทธิ์ทำเครื่องหมายรายการที่เลือก (ไม่ใช่หน่วยงานของคุณ)' : 'ไม่พบรายการที่ระบุในรอบนี้' };
  const actionLabel = keepStatus ? 'แก้ไขหมายเหตุ' : 'ทำเครื่องหมาย "' + status + '"';
  logActivity_('', 'ADMIN_MARK_ASSET_COUNT', user.username || 'unknown', actionLabel + ' ให้ทรัพย์สิน ' + markedIds.length + ' รายการ ในรอบตรวจนับ ' + round.obj.RunningNo + ': ' + markedIds.join(', ') + (note ? ' (หมายเหตุ: ' + note + ')' : ''));
  return { ok: true, data: { markedCount: markedIds.length, markedIds: markedIds, deniedCount: deniedIds.length } };
}

// Admin ดูรายงานสรุปรอบตรวจนับ (ดูได้ทั้งตอนรอบยังเปิดอยู่ เป็น live progress และหลังปิดรอบแล้ว เป็นรายงานสรุปสุดท้าย)
// แบ่งตามหน่วยงาน (ทั้งหมด/พบ/ไม่พบ/ยังไม่ตรวจ) พร้อมรายชื่อรายการ "ไม่พบ" เต็มๆ ให้ Admin ไปตามสอบถามต่อ — ไม่
// เปลี่ยนสถานะทรัพย์สินอัตโนมัติใดๆ ทั้งสิ้น (แค่รายงานให้ดู Admin ไปตัดสินใจเองว่าจะดำเนินการอย่างไรต่อ) และรวมสรุป
// รายการที่ไม่ตรงกับบัญชีภายนอก (SyncFlag จาก adminSyncFromSource_ ที่มีอยู่แล้ว) มาแสดงในหน้าเดียวกันด้วย ไม่ได้
// สร้างกลไกเทียบบัญชีใหม่ซ้ำซ้อน แค่สรุปผลจากของเดิมมาให้เห็นในที่เดียวกับรายงานตรวจนับ
function adminGetAssetCountReport_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const roundId = String(body.roundId || '').trim();

  let roundObj = null;
  if (roundId) {
    const roundSh = getSS_().getSheetByName(SHEETS.ASSET_COUNT_ROUNDS);
    const roundValues = roundSh.getDataRange().getValues();
    const roundIdx = indexMap_(roundValues.shift());
    for (let i = 0; i < roundValues.length; i++) {
      if (String(roundValues[i][roundIdx.RoundID]) === roundId) { roundObj = rowToObj_(roundValues[i], roundIdx); break; }
    }
    if (!roundObj) return { ok: false, error: 'ไม่พบรอบตรวจนับนี้' };
  } else {
    const open = findOpenAssetCountRound_();
    if (!open) return { ok: false, error: 'ไม่พบรอบตรวจนับที่เปิดอยู่ กรุณาระบุ roundId ของรอบที่ต้องการดูย้อนหลัง' };
    roundObj = open.obj;
  }

  const allAssets = getAssetsRaw_();
  const assetMap = {};
  allAssets.forEach(a => { assetMap[String(a.AssetID)] = a; });

  const itemSh = getSS_().getSheetByName(SHEETS.ASSET_COUNT_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemIdx = indexMap_(itemValues.shift());
  const byDept = {};
  const notFoundItems = [];
  itemValues.forEach(r => {
    if (String(r[itemIdx.RoundID]) !== roundObj.RoundID) return;
    const dept = String(r[itemIdx.Department] || '(ไม่ระบุหน่วยงาน)');
    if (!byDept[dept]) byDept[dept] = { total: 0, found: 0, notFound: 0, unchecked: 0 };
    byDept[dept].total++;
    const status = r[itemIdx.Status];
    if (status === 'พบ') byDept[dept].found++;
    else if (status === 'ไม่พบ') {
      byDept[dept].notFound++;
      const assetInfo = assetMap[String(r[itemIdx.AssetID])] || {};
      notFoundItems.push({ AssetID: r[itemIdx.AssetID], AssetName: r[itemIdx.AssetName], Department: dept, Note: r[itemIdx.Note] || '', CheckedBy: r[itemIdx.CheckedBy] || '', CheckedAt: r[itemIdx.CheckedAt] || '', DisplayImage: assetInfo.DisplayImage || '', Custodian: assetInfo.Custodian || '' });
    } else byDept[dept].unchecked++;
  });

  const syncMismatches = allAssets
    .filter(a => a.SyncFlag === 'Mismatch' || a.SyncFlag === 'New')
    .map(a => ({ AssetID: a.AssetID, AssetName: a.AssetName, Department: a.Department, SyncFlag: a.SyncFlag, SyncNote: a.SyncNote || '', DisplayImage: a.DisplayImage || '' }));

  return { ok: true, data: { round: roundObj, byDepartment: byDept, notFoundItems: notFoundItems, syncMismatches: syncMismatches } };
}

// รายชื่อรอบตรวจนับทั้งหมด (เปิด+ปิดแล้ว) เรียงล่าสุดก่อน — ให้ Admin เลือกดูรายงานย้อนหลังของรอบที่ปิดไปแล้วได้
function adminGetAssetCountRounds_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const roundSh = getSS_().getSheetByName(SHEETS.ASSET_COUNT_ROUNDS);
  const roundValues = roundSh.getDataRange().getValues();
  const roundIdx = indexMap_(roundValues.shift());
  const rounds = roundValues.map(r => rowToObj_(r, roundIdx)).sort((a, b) => new Date(b.CreatedAt) - new Date(a.CreatedAt));
  return { ok: true, data: rounds };
}

function adminCloseAssetCountRound_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const round = findOpenAssetCountRound_();
  if (!round) return { ok: false, error: 'ไม่พบรอบตรวจนับที่เปิดอยู่' };

  const roundSh = getSS_().getSheetByName(SHEETS.ASSET_COUNT_ROUNDS);
  const roundValues = roundSh.getDataRange().getValues();
  const roundIdx = indexMap_(roundValues[0]);
  roundSh.getRange(round.rowNum, roundIdx.Status + 1).setValue('Closed');
  roundSh.getRange(round.rowNum, roundIdx.ClosedAt + 1).setValue(new Date());
  roundSh.getRange(round.rowNum, roundIdx.ClosedBy + 1).setValue('admin');

  logActivity_('', 'ADMIN_CLOSE_ASSET_COUNT_ROUND', 'admin', 'ปิดรอบตรวจนับทรัพย์สิน ' + round.obj.RunningNo);
  return { ok: true, data: { roundId: round.obj.RoundID, runningNo: round.obj.RunningNo } };
}

// ============================================================
// DEPT CODES
// ============================================================
function getDeptCodes_() {
  const sh = getSS_().getSheetByName(SHEETS.DEPT_CODES);
  const values = sh.getDataRange().getValues();
  const headers = values.shift();
  const idx = indexMap_(headers);
  return values.filter(r => r[idx.DeptName]).map(r => rowToObj_(r, idx));
}

function adminSaveDept_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const dept = body.dept || {};
  const deptName = String(dept.DeptName || '').trim();
  const code = String(dept.Code || '').trim();
  if (!deptName || !code) return { ok: false, error: 'กรุณาระบุชื่อหน่วยงานและรหัส' };
  const sh = getSS_().getSheetByName(SHEETS.DEPT_CODES);
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  let rowNum = -1;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.DeptName]) === deptName) { rowNum = i + 1; break; }
  }
  const toSeq = v => (v === undefined || v === null || v === '') ? '' : (Number(v) || '');
  const fields = {
    DeptName: deptName, Code: code,
    ApproverName: String(dept.ApproverName || ''), ApproverEmail: String(dept.ApproverEmail || ''),
    SkipApprovalEmail: !!dept.SkipApprovalEmail,
    StartSeqTransfer: toSeq(dept.StartSeqTransfer), StartSeqSale: toSeq(dept.StartSeqSale), StartSeqWriteOff: toSeq(dept.StartSeqWriteOff)
  };
  if (rowNum === -1) {
    sh.appendRow(HEADERS.DEPT_CODES.map(h => fields[h]));
    logActivity_('', 'ADMIN_SAVE_DEPT', 'admin', 'เพิ่มหน่วยงาน ' + deptName);
    return { ok: true, data: { created: true } };
  }
  Object.keys(fields).forEach(f => sh.getRange(rowNum, idx[f] + 1).setValue(fields[f]));
  logActivity_('', 'ADMIN_SAVE_DEPT', 'admin', 'แก้ไขหน่วยงาน ' + deptName);
  return { ok: true, data: { created: false } };
}

function adminDeleteDept_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const deptName = String(body.deptName || '').trim();
  if (!deptName) return { ok: false, error: 'กรุณาระบุชื่อหน่วยงาน' };
  const sh = getSS_().getSheetByName(SHEETS.DEPT_CODES);
  const values = sh.getDataRange().getValues();
  const idx = indexMap_(values[0]);
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.DeptName]) === deptName) {
      sh.deleteRow(i + 1);
      logActivity_('', 'ADMIN_DELETE_DEPT', 'admin', 'ลบหน่วยงาน ' + deptName);
      return { ok: true };
    }
  }
  return { ok: false, error: 'ไม่พบหน่วยงานนี้' };
}

// ============================================================
// TRANSFERS
// ============================================================
function getTransfers_(params) {
  const sh = getSS_().getSheetByName(SHEETS.TRANSFERS);
  const values = sh.getDataRange().getValues();
  const headers = values.shift();
  const idx = indexMap_(headers);
  let rows = values.map(r => rowToObj_(r, idx));

  if (params.status) rows = rows.filter(r => r.Status === params.status);
  if (params.dept) rows = rows.filter(r => r.FromDept === params.dept || r.ToDept === params.dept);
  if (params.from) rows = rows.filter(r => new Date(r.CreatedAt) >= new Date(params.from));
  if (params.to) rows = rows.filter(r => new Date(r.CreatedAt) <= new Date(params.to + 'T23:59:59'));
  if (params.q) {
    const qq = params.q.toLowerCase();
    rows = rows.filter(r =>
      String(r.RunningNo).toLowerCase().indexOf(qq) !== -1 ||
      String(r.Purpose).toLowerCase().indexOf(qq) !== -1
    );
  }
  rows.sort((a, b) => new Date(b.CreatedAt) - new Date(a.CreatedAt));

  // attach item count + รวมลิงก์รูปภาพของทุกรายการในเอกสารนี้ (สำหรับ export)
  const itemSh = getSS_().getSheetByName(SHEETS.ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemHeaders = itemValues.shift();
  const itemIdx = indexMap_(itemHeaders);
  const counts = {};
  const images = {};
  itemValues.forEach(r => {
    const tid = r[itemIdx.TransferID];
    counts[tid] = (counts[tid] || 0) + 1;
    const imgs = cellToImages_(r[itemIdx.ImageURL]);
    if (imgs.length) images[tid] = (images[tid] || []).concat(imgs);
  });
  rows.forEach(r => { r.ItemCount = counts[r.TransferID] || 0; r.AllImages = (images[r.TransferID] || []).join(', '); });

  return rows;
}

function getTransferFull_(transferId) {
  const t = findTransferRow_(transferId);
  if (!t) return null;
  const items = getTransferItems_(transferId);
  const obj = t.obj;
  obj.Items = items;
  delete obj.ApprovalToken; // never leak token in general reads
  return obj;
}

function getTransferItems_(transferId) {
  const sh = getSS_().getSheetByName(SHEETS.ITEMS);
  const values = sh.getDataRange().getValues();
  const headers = values.shift();
  const idx = indexMap_(headers);
  return values
    .map(r => rowToObj_(r, idx))
    .filter(r => r.TransferID === transferId)
    .sort((a, b) => a.LineNo - b.LineNo)
    .map(r => { r.Images = cellToImages_(r.ImageURL); return r; });
}

function findTransferRow_(transferId) {
  const sh = getSS_().getSheetByName(SHEETS.TRANSFERS);
  const values = sh.getDataRange().getValues();
  const headers = values[0];
  const idx = indexMap_(headers);
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.TransferID]) === String(transferId)) {
      return { rowNum: i + 1, obj: rowToObj_(values[i], idx), idx };
    }
  }
  return null;
}

function createTransfer_(body) {
  const items = body.items || [];
  if (!items.length) return { ok: false, error: 'ต้องมีรายการทรัพย์สินอย่างน้อย 1 รายการ' };

  const user = getRequestingUser_(body.password);
  if (!user) return { ok: false, error: 'รหัสผ่านไม่ถูกต้อง กรุณาเข้าสู่ระบบใหม่' };
  const categoryErr = checkCategoryEnabled_(user, QUEUE_PURPOSES.TRANSFER, 'โอนย้าย');
  if (categoryErr) return categoryErr;
  if (!canManageDept_(user, body.fromDept)) return { ok: false, error: 'ไม่มีสิทธิ์สร้างใบโอนย้ายให้หน่วยงานนี้' };

  const dept = getDeptByName_(body.fromDept);
  const skipApproval = !!(dept && dept.SkipApprovalEmail);
  // ต้องได้รับอนุมัติจากทั้ง 2 ฝ่าย (ฝ่ายโอน + ฝ่ายรับโอน) เอกสารจึงจะมีผล — บังคับกรอกอีเมลทั้งคู่
  // (ApproverEmail เดิม = ฝ่ายโอน ตามที่ frontend auto-fill จาก fromDept มาแต่แรกอยู่แล้ว)
  if (!skipApproval && !body.approverEmail) return { ok: false, error: 'ต้องระบุอีเมลผู้บริหารฝ่ายโอน' };
  if (!skipApproval && !body.toApproverEmail) return { ok: false, error: 'ต้องระบุอีเมลผู้บริหารฝ่ายรับโอน' };

  const fromDeptCode = getCodeForDept_(body.fromDept) || 'GEN';
  const transferId = Utilities.getUuid();
  const token = Utilities.getUuid();
  const toToken = Utilities.getUuid();
  const now = new Date();
  const status = skipApproval ? STATUS.APPROVED : STATUS.PENDING;

  // ล็อกช่วงออกเลขที่เอกสาร + บันทึกแถวหลัก กันเลขที่ซ้ำเมื่อมีคนสร้างเอกสารพร้อมกันหลายคน
  // เขียนตามตำแหน่งคอลัมน์จริงในชีต (headers/idx) แทนการอิง array literal ตามลำดับคงที่ใน
  // HEADERS.TRANSFERS เพื่อไม่ให้ค่าคลาดเคลื่อนคอลัมน์ถ้าชีตจริงมีลำดับต่างจากค่าคงที่ (เช่น
  // เพิ่งเพิ่มคอลัมน์ ToSignEmail แล้วชีตที่ deploy อยู่ยังไม่ได้รัน setup() ใหม่)
  const runningNo = withLock_(() => {
    const rn = getNextRunningNo_(fromDeptCode, SHEETS.TRANSFERS, dept && dept.StartSeqTransfer);
    const tSheet = getSS_().getSheetByName(SHEETS.TRANSFERS);
    const headers = tSheet.getRange(1, 1, 1, tSheet.getLastColumn()).getValues()[0];
    const idx = indexMap_(headers);
    const newRow = headers.map(() => '');
    newRow[idx.TransferID] = transferId;
    newRow[idx.RunningNo] = rn;
    newRow[idx.CreatedAt] = now;
    newRow[idx.Subject] = body.subject || 'โอนย้าย';
    newRow[idx.SubjectOther] = body.subjectOther || '';
    newRow[idx.Purpose] = body.purpose || '';
    newRow[idx.FromDept] = body.fromDept || '';
    newRow[idx.FromDeptCode] = fromDeptCode;
    newRow[idx.ToDept] = body.toDept || '';
    newRow[idx.Status] = status;
    newRow[idx.ApproverName] = body.approverName || '';
    newRow[idx.ApproverEmail] = body.approverEmail || '';
    newRow[idx.ApprovalToken] = token;
    newRow[idx.ApprovedAt] = skipApproval ? now : '';
    newRow[idx.ApproverComment] = skipApproval ? 'อนุมัติอัตโนมัติ (หน่วยงานนี้ไม่ต้องขออนุมัติ)' : '';
    newRow[idx.CreatedBy] = body.createdBy || '';
    newRow[idx.CreatedByEmail] = body.createdByEmail || '';
    if (idx.ToSignEmail !== undefined) newRow[idx.ToSignEmail] = body.toSignEmail || '';
    if (idx.FromSignEmail !== undefined) newRow[idx.FromSignEmail] = body.fromSignEmail || '';
    if (idx.ToApproverName !== undefined) newRow[idx.ToApproverName] = body.toApproverName || '';
    if (idx.ToApproverEmail !== undefined) newRow[idx.ToApproverEmail] = body.toApproverEmail || '';
    if (idx.ToApprovalToken !== undefined) newRow[idx.ToApprovalToken] = toToken;
    tSheet.appendRow(newRow);
    return rn;
  });

  const iSheet = getSS_().getSheetByName(SHEETS.ITEMS);
  const itemRows = items.map((it, i) => [
    transferId,
    i + 1,
    it.assetId || '',
    it.assetName || '',
    it.fromDeptName || body.fromDept || '',
    it.fromSignName || '',
    it.toDeptName || body.toDept || '',
    it.toSignName || '',
    it.remark || '',
    imagesToCell_(it.images)
  ]);
  if (itemRows.length) {
    iSheet.getRange(iSheet.getLastRow() + 1, 1, itemRows.length, HEADERS.ITEMS.length).setValues(itemRows);
  }

  let emailResult = { ok: true };
  if (skipApproval) {
    applyTransferToAssets_(transferId);
    const fullDoc = getTransferFull_(transferId);
    exportDocToSharePointSafe_('transfer', fullDoc);
    sendRecipientNotification_(fullDoc, fullDoc.Items);
    logActivity_(transferId, 'CREATE', body.createdBy || 'unknown', 'สร้างใบโอนย้าย ' + runningNo + ' (อนุมัติอัตโนมัติ)');
  } else {
    logActivity_(transferId, 'CREATE', body.createdBy || 'unknown', 'สร้างใบโอนย้าย ' + runningNo);
    // ต้องส่งขออนุมัติทั้ง 2 ฝ่ายแยกคนละอีเมล/ลิงก์ — เอกสารมีผลก็ต่อเมื่อทั้งคู่อนุมัติ (ดู decideTransfer_)
    const fromEmailResult = sendApprovalEmail_(transferId, runningNo, body, items, token, body.approverEmail, 'ฝ่ายโอน (' + body.fromDept + ')');
    const toEmailResult = sendApprovalEmail_(transferId, runningNo, body, items, toToken, body.toApproverEmail, 'ฝ่ายรับโอน (' + body.toDept + ')');
    emailResult = {
      ok: toEmailResult.ok && fromEmailResult.ok,
      error: [toEmailResult.error, fromEmailResult.error].filter(Boolean).join('; ') || null
    };
  }

  return { ok: true, data: { transferId, runningNo, emailSent: emailResult.ok, emailError: emailResult.error || null, autoApproved: skipApproval } };
}

function getCodeForDept_(deptName) {
  const codes = getDeptCodes_();
  const found = codes.find(c => c.DeptName === deptName);
  return found ? found.Code : null;
}

function getDeptByName_(deptName) {
  return getDeptCodes_().find(d => d.DeptName === deptName) || null;
}

// startSeq (ถ้ากำหนดไว้ใน DeptCodes) คือเลขลำดับเริ่มต้นของหน่วยงานนั้นสำหรับเอกสารประเภทนี้
// เลขที่ออกจริงจะเป็นค่ามากกว่าระหว่าง startSeq กับเลขลำดับสูงสุดที่มีอยู่แล้ว +1 เสมอ (ไม่ทับเลขที่ออกไปแล้ว)
function getNextRunningNo_(code, sheetName, startSeq) {
  const buddhistYear = new Date().getFullYear() + 543;
  const yy = String(buddhistYear).slice(-2);
  const sh = getSS_().getSheetByName(sheetName || SHEETS.TRANSFERS);
  const values = sh.getDataRange().getValues();
  const headers = values.shift();
  const idx = indexMap_(headers);
  const prefix = code + '/';
  const suffix = '/' + yy;
  let maxSeq = (startSeq && Number(startSeq) > 0) ? Number(startSeq) - 1 : 0;
  values.forEach(r => {
    const rn = String(r[idx.RunningNo] || '');
    if (rn.indexOf(prefix) === 0 && rn.indexOf(suffix) === rn.length - suffix.length) {
      const mid = rn.substring(prefix.length, rn.length - suffix.length);
      const n = parseInt(mid, 10);
      if (!isNaN(n) && n > maxSeq) maxSeq = n;
    }
  });
  const next = maxSeq + 1;
  const padded = ('000' + next).slice(-3);
  return code + '/' + padded + '/' + yy;
}

// ============================================================
// APPROVAL
// ============================================================
// ใบโอนย้ายต้องได้รับอนุมัติจากทั้ง 2 ฝ่าย (ฝ่ายโอน ผ่าน ApprovalToken เดิม + ฝ่ายรับโอน ผ่าน
// ToApprovalToken ที่เพิ่มใหม่) จึงจะมีผล — เอกสารเก่าที่สร้างก่อนฟีเจอร์นี้ (ToApprovalToken ว่าง)
// ยังคงพฤติกรรมเดิมคือรับอนุมัติฝ่ายเดียว (ผ่าน ApprovalToken) จบทันที ไม่ต้องรอฝ่ายรับโอน
function getApprovalView_(transferId, token) {
  const found = findTransferRow_(transferId);
  if (!found) return { ok: false, error: 'ไม่พบใบโอนย้ายนี้' };
  const obj = found.obj;
  const hasDualApproval = !!obj.ToApprovalToken;
  let myRole = null;
  if (String(obj.ApprovalToken) === String(token)) myRole = 'from';
  else if (hasDualApproval && String(obj.ToApprovalToken) === String(token)) myRole = 'to';
  if (!myRole) return { ok: false, error: 'ลิงก์ไม่ถูกต้องหรือหมดอายุ' };

  const items = getTransferItems_(transferId);
  const view = Object.assign({}, obj);
  delete view.ApprovalToken;
  delete view.ToApprovalToken;
  view.Items = items;
  view.MyRole = myRole;
  if (hasDualApproval) {
    view.MyDecision = myRole === 'from' ? (obj.FromDecision || '') : (obj.ToDecision || '');
    view.OtherDecision = myRole === 'from' ? (obj.ToDecision || '') : (obj.FromDecision || '');
    view.OtherApproverLabel = myRole === 'from' ? (obj.ToApproverName || obj.ToApproverEmail) : (obj.ApproverName || obj.ApproverEmail);
    view.OtherRoleLabel = myRole === 'from' ? 'ฝ่ายรับโอน' : 'ฝ่ายโอน';
  }
  return { ok: true, data: view };
}

// token = ลิงก์ที่ส่งให้ผู้อนุมัติทางอีเมล (วิธีปกติ) — หรือ Admin ส่ง password แทนได้ (isAdminOverride)
// เผื่อกรณีหาอีเมล/ลิงก์เดิมไม่เจอ หรืออยากให้ Admin ยกเลิกเอกสารที่ค้างรออนุมัติได้เองโดยตรงจากในระบบ
// สำหรับเอกสารที่ต้องอนุมัติ 2 ฝ่าย (hasDualApproval): decision='Approved' จากฝ่ายใดฝ่ายหนึ่งจะยังไม่
// finalize เอกสารจนกว่าอีกฝ่ายจะอนุมัติด้วย — แต่ decision='Rejected' จากฝ่ายใดฝ่ายหนึ่งจบเอกสารทันที
// ไม่ต้องรออีกฝ่าย (ปฏิเสธแล้วไม่มีประโยชน์จะรอ) ส่วน Admin override จบเอกสารทันทีเสมอไม่ว่ากรณีใด
function decideTransfer_(body) {
  const transferId = body.transferId;
  const token = body.token;
  const decision = body.decision; // 'Approved' | 'Rejected'
  const found = findTransferRow_(transferId);
  if (!found) return { ok: false, error: 'ไม่พบใบโอนย้ายนี้' };
  const obj = found.obj;
  const isAdminOverride = checkAdminPassword_(body.password);
  const hasDualApproval = !!obj.ToApprovalToken;

  let myRole = null;
  if (!isAdminOverride) {
    if (String(obj.ApprovalToken) === String(token)) myRole = 'from';
    else if (hasDualApproval && String(obj.ToApprovalToken) === String(token)) myRole = 'to';
    if (!myRole) return { ok: false, error: 'ลิงก์ไม่ถูกต้องหรือหมดอายุ' };
  }

  if (obj.Status !== STATUS.PENDING) {
    return { ok: false, error: 'ใบโอนย้ายนี้ถูกดำเนินการไปแล้ว (สถานะปัจจุบัน: ' + obj.Status + ')' };
  }
  if (decision !== STATUS.APPROVED && decision !== STATUS.REJECTED) {
    return { ok: false, error: 'decision ไม่ถูกต้อง' };
  }
  if (!isAdminOverride && hasDualApproval) {
    const myExistingDecision = myRole === 'from' ? obj.FromDecision : obj.ToDecision;
    if (myExistingDecision) return { ok: false, error: 'ท่านได้พิจารณาเอกสารนี้ไปแล้ว (' + myExistingDecision + ')' };
  }

  const sh = getSS_().getSheetByName(SHEETS.TRANSFERS);
  const idx = found.idx;
  const rowNum = found.rowNum;

  function recordMySide(d) {
    if (myRole === 'from') {
      if (idx.FromDecision !== undefined) sh.getRange(rowNum, idx.FromDecision + 1).setValue(d);
      if (idx.FromDecidedAt !== undefined) sh.getRange(rowNum, idx.FromDecidedAt + 1).setValue(new Date());
      sh.getRange(rowNum, idx.ApproverComment + 1).setValue(body.comment || '');
    } else {
      if (idx.ToDecision !== undefined) sh.getRange(rowNum, idx.ToDecision + 1).setValue(d);
      if (idx.ToDecidedAt !== undefined) sh.getRange(rowNum, idx.ToDecidedAt + 1).setValue(new Date());
      if (idx.ToApproverComment !== undefined) sh.getRange(rowNum, idx.ToApproverComment + 1).setValue(body.comment || '');
    }
  }

  let finalize = true;
  if (!isAdminOverride && hasDualApproval) {
    recordMySide(decision);
    if (decision === STATUS.APPROVED) {
      const otherDecision = myRole === 'from' ? obj.ToDecision : obj.FromDecision;
      finalize = (otherDecision === STATUS.APPROVED);
    }
  } else {
    sh.getRange(rowNum, idx.ApproverComment + 1).setValue(body.comment || (isAdminOverride ? 'ดำเนินการโดย Admin' : ''));
  }

  if (!finalize) {
    logActivity_(transferId, 'TRANSFER_PARTIAL_APPROVE', myRole === 'from' ? (obj.ApproverName || obj.ApproverEmail) : (obj.ToApproverName || obj.ToApproverEmail), 'อนุมัติฝั่ง' + (myRole === 'from' ? 'โอน' : 'รับโอน') + 'แล้ว รออีกฝ่ายอนุมัติเพิ่ม');
    return { ok: true, data: { transferId, status: STATUS.PENDING, partial: true, myRole } };
  }

  sh.getRange(rowNum, idx.Status + 1).setValue(decision);
  sh.getRange(rowNum, idx.ApprovedAt + 1).setValue(new Date());
  if (isAdminOverride && hasDualApproval) {
    if (idx.FromDecision !== undefined) sh.getRange(rowNum, idx.FromDecision + 1).setValue(decision);
    if (idx.ToDecision !== undefined) sh.getRange(rowNum, idx.ToDecision + 1).setValue(decision);
  }

  if (decision === STATUS.APPROVED) {
    applyTransferToAssets_(transferId);
  }
  const fullDoc = getTransferFull_(transferId); // ดึงใหม่หลังเขียนผล ให้ Status/ApprovedAt/FromDecision/ToDecision เป็นค่าล่าสุดสำหรับอีเมล/PDF
  if (decision === STATUS.APPROVED) {
    exportDocToSharePointSafe_('transfer', fullDoc);
    sendRecipientNotification_(fullDoc, fullDoc.Items);
  }

  logActivity_(transferId, decision.toUpperCase(), isAdminOverride ? 'admin' : (myRole === 'from' ? (obj.ApproverName || obj.ApproverEmail) : (obj.ToApproverName || obj.ToApproverEmail)), body.comment || (isAdminOverride ? 'ดำเนินการโดย Admin' : ''));

  sendDecisionNotification_(fullDoc, decision, body.comment || '', isAdminOverride);

  if (isAdminOverride) {
    // obj คือสถานะ "ก่อน" ที่ Admin จะเขียนผล — FromDecision/ToDecision ที่ยังว่างตรงนี้คือฝ่ายที่ยังค้างพิจารณาอยู่จริง
    if (hasDualApproval) {
      if (!obj.FromDecision) sendAdminOverrideNoticeToApprover_('ใบโอนย้ายทรัพย์สิน', obj.RunningNo, decision, obj.ApproverEmail, 'ฝ่ายโอน');
      if (!obj.ToDecision) sendAdminOverrideNoticeToApprover_('ใบโอนย้ายทรัพย์สิน', obj.RunningNo, decision, obj.ToApproverEmail, 'ฝ่ายรับโอน');
    } else {
      sendAdminOverrideNoticeToApprover_('ใบโอนย้ายทรัพย์สิน', obj.RunningNo, decision, obj.ApproverEmail, null);
    }
  }

  return { ok: true, data: { transferId, status: decision } };
}

// เมื่อใบโอนย้ายได้รับอนุมัติแล้ว ปรับหน่วยงาน/ผู้ดูแลของทรัพย์สินแต่ละรายการในชีต Assets ให้ตรงกับปลายทาง
function applyTransferToAssets_(transferId) {
  const items = getTransferItems_(transferId);
  if (!items.length) return;
  const sh = getSS_().getSheetByName(SHEETS.ASSETS);
  const values = sh.getDataRange().getValues();
  const headers = values[0];
  const idx = indexMap_(headers);
  const rowByAssetId = {};
  for (let i = 1; i < values.length; i++) {
    rowByAssetId[String(values[i][idx.AssetID])] = i + 1;
  }
  items.forEach(it => {
    const rowNum = rowByAssetId[String(it.AssetID)];
    if (!rowNum) return;
    if (it.ToDeptName) sh.getRange(rowNum, idx.Department + 1).setValue(it.ToDeptName);
    if (it.ToSignName) sh.getRange(rowNum, idx.Custodian + 1).setValue(it.ToSignName);
    sh.getRange(rowNum, idx.UpdatedAt + 1).setValue(new Date());
  });
}

// ============================================================
// SALES — ขายออกทรัพย์สิน (ราคาซาก / ราคาประมูล / ราคาขาย)
// ============================================================
function getSales_(params) {
  const sh = getSS_().getSheetByName(SHEETS.SALES);
  const values = sh.getDataRange().getValues();
  const headers = values.shift();
  const idx = indexMap_(headers);
  let rows = values.map(r => rowToObj_(r, idx));

  if (params.status) rows = rows.filter(r => r.Status === params.status);
  if (params.dept) rows = rows.filter(r => r.FromDept === params.dept);
  if (params.from) rows = rows.filter(r => new Date(r.CreatedAt) >= new Date(params.from));
  if (params.to) rows = rows.filter(r => new Date(r.CreatedAt) <= new Date(params.to + 'T23:59:59'));
  if (params.q) {
    const qq = params.q.toLowerCase();
    rows = rows.filter(r =>
      String(r.RunningNo).toLowerCase().indexOf(qq) !== -1 ||
      String(r.Buyer).toLowerCase().indexOf(qq) !== -1
    );
  }
  rows.sort((a, b) => new Date(b.CreatedAt) - new Date(a.CreatedAt));

  const itemSh = getSS_().getSheetByName(SHEETS.SALE_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemHeaders = itemValues.shift();
  const itemIdx = indexMap_(itemHeaders);
  const counts = {};
  const totals = {};
  const images = {};
  itemValues.forEach(r => {
    const sid = r[itemIdx.SaleID];
    counts[sid] = (counts[sid] || 0) + 1;
    totals[sid] = (totals[sid] || 0) + (parseFloat(r[itemIdx.SalePrice]) || 0);
    const imgs = cellToImages_(r[itemIdx.ImageURL]);
    if (imgs.length) images[sid] = (images[sid] || []).concat(imgs);
  });
  rows.forEach(r => { r.ItemCount = counts[r.SaleID] || 0; r.TotalSalePrice = totals[r.SaleID] || 0; r.AllImages = (images[r.SaleID] || []).join(', '); });

  return rows;
}

function getSaleFull_(saleId) {
  const s = findSaleRow_(saleId);
  if (!s) return null;
  const obj = s.obj;
  obj.Items = getSaleItems_(saleId);
  delete obj.ApprovalToken;
  return obj;
}

function getSaleItems_(saleId) {
  const sh = getSS_().getSheetByName(SHEETS.SALE_ITEMS);
  const values = sh.getDataRange().getValues();
  const headers = values.shift();
  const idx = indexMap_(headers);
  return values
    .map(r => rowToObj_(r, idx))
    .filter(r => r.SaleID === saleId)
    .sort((a, b) => a.LineNo - b.LineNo)
    .map(r => { r.Images = cellToImages_(r.ImageURL); return r; });
}

function findSaleRow_(saleId) {
  const sh = getSS_().getSheetByName(SHEETS.SALES);
  const values = sh.getDataRange().getValues();
  const headers = values[0];
  const idx = indexMap_(headers);
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.SaleID]) === String(saleId)) {
      return { rowNum: i + 1, obj: rowToObj_(values[i], idx), idx };
    }
  }
  return null;
}

// Admin ยกเลิกใบขายออกที่อนุมัติแล้วใบใดใบหนึ่งโดยเฉพาะเจาะจง (ต่างจาก adminRestoreAsset_ ที่ยกเลิกทุกใบขาย/ตัดชำรุด
// ของทรัพย์สินชิ้นนั้นพร้อมกันหมด) ใช้แก้ปัญหาทรัพย์สินชิ้นเดียวมีใบขายออกอนุมัติแล้วซ้ำซ้อนกันมากกว่า 1 ใบ (เช่น สร้าง
// ซ้ำโดยไม่ได้ตั้งใจ ไปโผล่ปนกันทั้งตาราง "ขาย" และ "ขายจากการประมูล" พร้อมกัน) — เลือกยกเลิกเฉพาะใบที่ไม่ถูกต้อง
// เก็บใบที่ถูกต้องไว้ตามเดิม ย้อนกลับไม่ได้ (ไม่มีปุ่ม "ยกเลิกการยกเลิก")
function adminVoidSaleDoc_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const saleId = String(body.saleId || '').trim();
  if (!saleId) return { ok: false, error: 'กรุณาระบุรหัสใบขายออก' };
  const found = findSaleRow_(saleId);
  if (!found) return { ok: false, error: 'ไม่พบใบขายออกนี้' };
  if (found.obj.Status !== STATUS.APPROVED) return { ok: false, error: 'ยกเลิกได้เฉพาะใบขายออกที่อนุมัติแล้วเท่านั้น (สถานะปัจจุบัน: ' + found.obj.Status + ')' };

  const sh = getSS_().getSheetByName(SHEETS.SALES);
  sh.getRange(found.rowNum, found.idx.Status + 1).setValue(STATUS.VOIDED);
  if (found.idx.ApproverComment !== undefined) {
    sh.getRange(found.rowNum, found.idx.ApproverComment + 1).setValue(
      (found.obj.ApproverComment ? found.obj.ApproverComment + ' | ' : '') + 'ยกเลิกโดย Admin (ใบซ้ำซ้อน)' + (body.reason ? ': ' + body.reason : '')
    );
  }

  const itemSh = getSS_().getSheetByName(SHEETS.SALE_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemIdx = indexMap_(itemValues.shift());
  const affectedAssetIds = [];
  if (itemIdx.Voided !== undefined) {
    for (let i = 0; i < itemValues.length; i++) {
      if (String(itemValues[i][itemIdx.SaleID]) === saleId) {
        itemSh.getRange(i + 2, itemIdx.Voided + 1).setValue('TRUE');
        affectedAssetIds.push(String(itemValues[i][itemIdx.AssetID]));
      }
    }
  }

  // ใบที่ยกเลิกเป็นช่องทาง "ประมูล" — ธง AuctionSold/ผู้ประมูลได้/ราคาที่ขายได้บนชีต Assets อาจมาจากใบนี้โดยตรง (เช่น
  // ยืนยันผ่านปุ่ม "ขายเสร็จสมบูรณ์แล้ว (ไม่ผ่านประมูล)" ที่ดึงข้อมูลจากใบนี้) ถ้าไม่ล้างด้วย จะกลายเป็นข้อมูลค้าง
  // (AuctionSold=true ชี้ไปที่ใบที่ถูกยกเลิกไปแล้ว) ทำให้ทรัพย์สินค้างแสดงอยู่ในตาราง "ขายจากการประมูล" ต่อไปทั้งที่
  // ใบขายออกช่องทางนี้ถูกยกเลิกไปแล้ว — ล้างให้เสมอเมื่อยกเลิกใบช่องทางประมูล ถ้ายังขายจริงผ่านช่องทางอื่น (เช่นใบ "ขาย"
  // ตรงที่เหลืออยู่) จะยังถือว่า Sold ปกติจากใบนั้น ไม่กระทบ
  if (found.obj.Channel === 'ประมูล') {
    const assetsSh = getSS_().getSheetByName(SHEETS.ASSETS);
    const assetsValues = assetsSh.getDataRange().getValues();
    const assetsIdx = indexMap_(assetsValues.shift());
    if (assetsIdx.AuctionSold !== undefined) {
      affectedAssetIds.forEach(assetId => {
        for (let i = 0; i < assetsValues.length; i++) {
          if (String(assetsValues[i][assetsIdx.AssetID]) === assetId) {
            assetsSh.getRange(i + 2, assetsIdx.AuctionSold + 1).setValue('FALSE');
            if (assetsIdx.AuctionBuyer !== undefined) assetsSh.getRange(i + 2, assetsIdx.AuctionBuyer + 1).setValue('');
            if (assetsIdx.AuctionSoldPrice !== undefined) assetsSh.getRange(i + 2, assetsIdx.AuctionSoldPrice + 1).setValue('');
            if (assetsIdx.AuctionSoldAt !== undefined) assetsSh.getRange(i + 2, assetsIdx.AuctionSoldAt + 1).setValue('');
            break;
          }
        }
      });
    }
  }

  invalidateDisposedAssetStatusCache_();
  // สถานะ/แท็กของทรัพย์สินที่ได้รับผลกระทบ ต้องคำนวณใหม่หลัง void (อาจยังเป็น Sold จากใบอื่นที่เหลืออยู่ หรือกลับเป็น Active)
  const disposedAfter = getDisposedAssetStatus_();
  affectedAssetIds.forEach(assetId => {
    setAssetsTag_([assetId], tagForDisposedStatus_(disposedAfter[assetId]));
  });

  logActivity_(saleId, 'ADMIN_VOID_SALE_DOC', 'admin', 'ยกเลิกใบขายออก ' + found.obj.RunningNo + ' (ใบซ้ำซ้อน)' + (body.reason ? ' เหตุผล: ' + body.reason : ''));
  return { ok: true, data: { saleId: saleId, runningNo: found.obj.RunningNo, affectedAssetIds: affectedAssetIds } };
}

// ใบขายออกช่องทาง "ประมูล" บางใบ มีทั้งรายการที่ "ขายสำเร็จจริงแล้ว" (AuctionSold=true) ปนกับรายการที่ "ยังไม่ขาย" อยู่
// ในใบเดียวกัน (adminGetPendingAuctionSaleDocsForAssets_ จะกันใบแบบนี้ไว้ ไม่ให้ยกเลิกทั้งใบอัตโนมัติผ่าน
// adminVoidSaleDoc_ เพราะจะไปกระทบรายการที่ขายสำเร็จจริงด้วย) — ฟังก์ชันนี้ให้ Admin "ตัด" เฉพาะรายการที่ "ยังไม่ขาย"
// ออกจากใบเดิมแทน (Voided เฉพาะรายการนั้น) ส่วนรายการที่ขายสำเร็จจริงแล้วในใบเดียวกันจะไม่ถูกแตะต้องเลย ใบเดิมยังคง
// สถานะ Approved ต่อไปตามปกติ (เพราะยังมีรายการที่ขายสำเร็จจริงเหลืออยู่ — ถ้าตัดจนไม่เหลือรายการใดเลย ค่อยปิดใบเป็น
// Voided ไปด้วย กันใบว่างเปล่าค้างสถานะ Approved) — รายการที่ถูกตัดออกนี้ Admin นำไปสร้างใบขายใหม่ต่อได้ทันที
function adminVoidSalePendingItems_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const saleId = String(body.saleId || '').trim();
  if (!saleId) return { ok: false, error: 'กรุณาระบุรหัสใบขายออก' };
  const assetIds = Array.isArray(body.assetIds) ? body.assetIds.map(String) : [];
  if (!assetIds.length) return { ok: false, error: 'กรุณาระบุรายการทรัพย์สินที่ต้องการตัดออก' };
  const askSet = {};
  assetIds.forEach(id => { askSet[id] = true; });

  const found = findSaleRow_(saleId);
  if (!found) return { ok: false, error: 'ไม่พบใบขายออกนี้' };
  if (found.obj.Status !== STATUS.APPROVED) return { ok: false, error: 'ดำเนินการได้เฉพาะใบขายออกที่อนุมัติแล้วเท่านั้น (สถานะปัจจุบัน: ' + found.obj.Status + ')' };

  // กันพลาด: รับเฉพาะรายการที่ "ยังไม่ขายสำเร็จจริง" (AuctionSold!=true) เท่านั้น ไม่งั้นจะกลายเป็นช่องโหว่เดียวกับที่
  // เพิ่งแก้ไปในฟังก์ชัน adminVoidSaleDoc_ (ไปตัดรายการที่ขายสำเร็จจริงแล้วออกจากใบโดยไม่ตั้งใจ)
  const auctionSoldMap = {};
  getAssetsRaw_().forEach(a => { auctionSoldMap[String(a.AssetID)] = String(a.AuctionSold).toLowerCase() === 'true'; });
  const blocked = assetIds.filter(id => auctionSoldMap[id]);
  if (blocked.length) return { ok: false, error: 'รายการต่อไปนี้ขายสำเร็จจริงแล้ว ไม่สามารถตัดออกจากใบได้: ' + blocked.join(', ') };

  const itemSh = getSS_().getSheetByName(SHEETS.SALE_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemIdx = indexMap_(itemValues.shift());
  if (itemIdx.Voided === undefined) return { ok: false, error: 'ไม่พบคอลัมน์ Voided ในชีตใบขายออก กรุณาให้ Admin รันฟังก์ชัน setup() ใหม่ก่อน' };

  const affectedAssetIds = [];
  const remainingAssetIds = [];
  for (let i = 0; i < itemValues.length; i++) {
    if (String(itemValues[i][itemIdx.SaleID]) !== saleId) continue;
    const voided = String(itemValues[i][itemIdx.Voided]).toLowerCase() === 'true';
    if (voided) continue;
    const assetId = String(itemValues[i][itemIdx.AssetID]);
    if (askSet[assetId]) {
      itemSh.getRange(i + 2, itemIdx.Voided + 1).setValue('TRUE');
      affectedAssetIds.push(assetId);
    } else {
      remainingAssetIds.push(assetId);
    }
  }
  if (!affectedAssetIds.length) return { ok: false, error: 'ไม่พบรายการที่ระบุในใบขายออกนี้ (อาจถูกตัดออกไปแล้ว)' };

  invalidateDisposedAssetStatusCache_();
  const disposedAfter = getDisposedAssetStatus_();
  affectedAssetIds.forEach(assetId => {
    setAssetsTag_([assetId], tagForDisposedStatus_(disposedAfter[assetId]));
  });

  let docClosed = false;
  if (!remainingAssetIds.length) {
    const saleSh = getSS_().getSheetByName(SHEETS.SALES);
    saleSh.getRange(found.rowNum, found.idx.Status + 1).setValue(STATUS.VOIDED);
    docClosed = true;
  }

  logActivity_(saleId, 'ADMIN_VOID_SALE_PENDING_ITEMS', 'admin', 'ตัดรายการที่ยังไม่ขายออกจากใบขายออก ' + found.obj.RunningNo + ' เพื่อนำไปสร้างใบขายใหม่: ' + affectedAssetIds.join(', ') + (docClosed ? ' (ใบเดิมไม่เหลือรายการ ปิดใบเป็น Voided ไปด้วย)' : ''));
  return { ok: true, data: { saleId: saleId, runningNo: found.obj.RunningNo, affectedAssetIds: affectedAssetIds, docClosed: docClosed } };
}

// Admin ที่หน้า "รายการทรัพย์สิน" เลือกรวมทรัพย์สินหลายสถานะมาสร้างใบขายออกใบเดียวกัน อาจมีบางรายการที่สถานะดิบเป็น
// "ขายแล้ว" (Sold) อยู่ก่อนแล้ว ทั้งที่จริงๆ เป็นแค่มีใบขายออกช่องทาง "ประมูล" ค้างอยู่ (ยังไม่เคยขายสำเร็จจริง —
// AuctionSold ยังเป็น false) ไม่ใช่ขายจบจริง — ฟังก์ชันนี้ให้ frontend เช็คก่อนว่าทรัพย์สินที่เลือกมา (เฉพาะกลุ่มที่เข้า
// เงื่อนไขนี้) มีใบขายออกช่องทางประมูลเดิมใบไหนค้างอยู่บ้าง พร้อมเลขที่ใบและรายการทรัพย์สินทั้งหมดที่อยู่ในใบเดิมนั้น
// (อาจมีรายการอื่นที่ไม่ได้เลือกครั้งนี้ปนอยู่ด้วย) เพื่อให้ Admin เห็นก่อนตัดสินใจว่าจะยกเลิกใบเดิมแล้วสร้างใบใหม่รวม
// หรือไม่ — คืนค่าเฉพาะใบที่ "ยังไม่ขายสำเร็จจริง" เท่านั้น (ไม่สนใจใบที่ AuctionSold=true แล้ว เพราะนั่นคือขายจบจริง
// ต้องบล็อกแบบปกติ ไม่ใช่ใบที่เข้าข่ายยกเลิกอัตโนมัติได้)
function adminGetPendingAuctionSaleDocsForAssets_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const assetIds = Array.isArray(body.assetIds) ? body.assetIds.map(String) : [];
  if (!assetIds.length) return { ok: true, data: { documents: [] } };
  const askSet = {};
  assetIds.forEach(id => { askSet[id] = true; });

  const auctionSoldMap = {};
  getAssetsRaw_().forEach(a => { auctionSoldMap[String(a.AssetID)] = String(a.AuctionSold).toLowerCase() === 'true'; });

  const saleSh = getSS_().getSheetByName(SHEETS.SALES);
  const saleValues = saleSh.getDataRange().getValues();
  const saleIdx = indexMap_(saleValues.shift());
  const auctionSaleDocs = {}; // saleId -> { runningNo }
  saleValues.forEach(r => {
    if (r[saleIdx.Status] === STATUS.APPROVED && saleIdx.Channel !== undefined && String(r[saleIdx.Channel]) === 'ประมูล') {
      auctionSaleDocs[String(r[saleIdx.SaleID])] = { runningNo: String(r[saleIdx.RunningNo] || '') };
    }
  });

  const itemSh = getSS_().getSheetByName(SHEETS.SALE_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemIdx = indexMap_(itemValues.shift());
  const docAssetIds = {}; // saleId -> [assetId, ...] (ทุกรายการในใบ ไม่ใช่แค่ที่ถาม)
  const relevantSaleIds = {};
  itemValues.forEach(r => {
    const saleId = String(r[itemIdx.SaleID]);
    if (!auctionSaleDocs[saleId]) return;
    const voided = itemIdx.Voided !== undefined && String(r[itemIdx.Voided]).toLowerCase() === 'true';
    if (voided) return;
    const assetId = String(r[itemIdx.AssetID]);
    if (!docAssetIds[saleId]) docAssetIds[saleId] = [];
    docAssetIds[saleId].push(assetId);
    if (askSet[assetId] && !auctionSoldMap[assetId]) relevantSaleIds[saleId] = true;
  });

  // กันพลาด: ใบเดียวกันอาจมีทั้งรายการที่ "ยังไม่ขาย" ปนกับรายการที่ "ขายสำเร็จจริงแล้ว" (AuctionSold=true) อยู่ก่อน
  // แล้ว (เช่น Admin เคย Confirm บางรายการในใบนี้ไปแล้วทีละรายการ ก่อนที่จะมาเลือกรายการที่เหลือสร้างใบใหม่) — ถ้าปล่อย
  // ให้ยกเลิกใบนี้อัตโนมัติไปเลย adminVoidSaleDoc_ จะไปล้าง AuctionSold ของรายการที่ขายสำเร็จจริงด้วย (ผิดพลาดร้ายแรง
  // ทำให้รายการที่ขายไปแล้วจริงถูกเข้าใจผิดว่ายังไม่ขาย) — ใบแบบนี้จึงต้องกันไม่ให้เข้าทางลัด "ยกเลิกอัตโนมัติ" ของหน้า
  // นี้ ต้องให้ Admin ไปจัดการเองแยกกรณี (เช่น ใช้ปุ่มยกเลิกใบขายออกปกติเฉพาะกรณีที่ตั้งใจจริงๆ)
  const documents = [];
  const blockedDocuments = [];
  Object.keys(relevantSaleIds).forEach(saleId => {
    const docAssets = docAssetIds[saleId] || [];
    const alreadySoldAssetIds = docAssets.filter(id => auctionSoldMap[id]);
    if (alreadySoldAssetIds.length) {
      blockedDocuments.push({ saleId: saleId, runningNo: auctionSaleDocs[saleId].runningNo, assetIds: docAssets, alreadySoldAssetIds: alreadySoldAssetIds });
    } else {
      documents.push({ saleId: saleId, runningNo: auctionSaleDocs[saleId].runningNo, assetIds: docAssets });
    }
  });

  return { ok: true, data: { documents: documents, blockedDocuments: blockedDocuments } };
}

// Admin ที่หน้า "คัดเลือกรายการประมูล" กด "ส่งกลับไปรอขาย" ให้ทรัพย์สินที่มีใบขายออกช่องทาง "ประมูล" ค้างอยู่ (ยังไม่เคย
// ขายสำเร็จจริง) — ใช้เมื่อปิดรอบประมูลไปแล้ว ไม่อยากรอเปิดรอบใหม่ ต้องการขายตรง (ไม่ผ่านประมูล) แทน
//
// ออกแบบใหม่ (เดิมสร้างใบขายออกใหม่ช่องทาง "ขาย" ให้อัตโนมัติ โดยผู้ซื้อว่างเปล่าและราคาดึงมาจากใบเดิม — แต่ Admin
// ยังต้องมากำหนดราคาขาย/ผู้ซื้อจริงอยู่ดี ใบที่สร้างไว้ล่วงหน้าเลยไม่มีประโยชน์ ซ้ำยังทำให้ทรัพย์สินที่ย้ายไปแล้วไม่
// โผล่ที่หน้า "รายการทรัพย์สิน" ให้กรอกข้อมูลขายต่อ) — ตอนนี้แค่ตัดรายการนี้ออกจากใบขายออกช่องทางประมูลเดิม (ไม่แตะ
// รายการอื่นในใบเดิมเลย แม้จะมีรายการที่ขายสำเร็จจริงปนอยู่ก็ตาม) แล้วคืนสถานะทรัพย์สินกลับเป็น "ใช้งานปกติ" ทันที
// (เหมือนปุ่ม "คืนสถานะ" > "ใช้งานปกติ" ที่มีอยู่แล้ว) ให้ไปโผล่ที่หน้า "รายการทรัพย์สิน" ตามปกติ แล้ว Admin เลือก
// "สร้างใบขาย" ของทรัพย์สินนั้นเองเพื่อกำหนดราคาขาย/ผู้ซื้อจริงผ่านฟอร์มปกติ
//
// รองรับเลือกหลายรายการพร้อมกัน — ส่ง body.assetIds (array) แทน body.assetId เดี่ยวได้ (ยังรองรับ body.assetId เดี่ยว
// แบบเดิมไว้ด้วย) อ่าน/เขียนชีต Assets/Sales/SaleItems ครั้งเดียวสำหรับทั้งชุด ไม่ว่าจะเลือกกี่รายการ (ไม่ใช่วนอ่านทั้ง
// ชีตใหม่ทีละรายการแบบที่เคยทำให้เลือกมาหลักสิบรายการพร้อมกันช้าจน Apps Script ถูกตัดกลางทาง) รายการที่ไม่ผ่าน
// เงื่อนไข (ขายสำเร็จแล้ว/ไม่พบใบขายออกช่องทางประมูล) จะถูกข้ามแล้วรายงานกลับไปเป็น errors แทนที่จะทำให้ทั้งชุดล้มเหลว
function adminMoveSaleToDirect_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const auctionClosedErr = requireAuctionSystemOpen_();
  if (auctionClosedErr) return auctionClosedErr;
  const assetIds = [...new Set((Array.isArray(body.assetIds) && body.assetIds.length ? body.assetIds : [body.assetId])
    .map(id => String(id || '').trim()).filter(Boolean))];
  if (!assetIds.length) return { ok: false, error: 'กรุณาระบุรหัสทรัพย์สิน' };
  const askSet = {};
  assetIds.forEach(id => { askSet[id] = true; });

  const assetsSh = getSS_().getSheetByName(SHEETS.ASSETS);
  const assetsValues = assetsSh.getDataRange().getValues();
  const assetsIdx = indexMap_(assetsValues[0]);
  const auctionSoldMap = {};
  for (let i = 1; i < assetsValues.length; i++) {
    auctionSoldMap[String(assetsValues[i][assetsIdx.AssetID])] = String(assetsValues[i][assetsIdx.AuctionSold]).toLowerCase() === 'true';
  }

  const saleSh = getSS_().getSheetByName(SHEETS.SALES);
  const saleValues = saleSh.getDataRange().getValues();
  const saleIdx = indexMap_(saleValues[0]);
  const approvedAuctionDocRowBySaleId = {}; // saleId -> rowNum (เฉพาะใบที่อนุมัติแล้ว + ช่องทางประมูล)
  for (let i = 1; i < saleValues.length; i++) {
    if (saleValues[i][saleIdx.Status] === STATUS.APPROVED && saleIdx.Channel !== undefined && String(saleValues[i][saleIdx.Channel]) === 'ประมูล') {
      approvedAuctionDocRowBySaleId[String(saleValues[i][saleIdx.SaleID])] = i + 1;
    }
  }

  const itemSh = getSS_().getSheetByName(SHEETS.SALE_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemIdx = indexMap_(itemValues[0]);
  if (itemIdx.Voided === undefined) return { ok: false, error: 'ไม่พบคอลัมน์ Voided ในชีตใบขายออก กรุณาให้ Admin รันฟังก์ชัน setup() ใหม่ก่อน' };
  const itemRowByAssetId = {}; // assetId -> { rowNum, saleId } (รายการแรกที่เจอ ถ้าซ้ำ)
  const nonVoidedCountBySaleId = {};
  for (let i = 1; i < itemValues.length; i++) {
    const r = itemValues[i];
    const saleId = String(r[itemIdx.SaleID]);
    if (!approvedAuctionDocRowBySaleId[saleId]) continue;
    const voided = String(r[itemIdx.Voided]).toLowerCase() === 'true';
    if (voided) continue;
    nonVoidedCountBySaleId[saleId] = (nonVoidedCountBySaleId[saleId] || 0) + 1;
    const assetId = String(r[itemIdx.AssetID]);
    if (askSet[assetId] && !itemRowByAssetId[assetId]) itemRowByAssetId[assetId] = { rowNum: i + 1, saleId: saleId };
  }

  const results = [];
  const errors = [];
  const cutCountBySaleId = {};
  assetIds.forEach(assetId => {
    if (auctionSoldMap[assetId]) { errors.push(assetId + ': ทรัพย์สินนี้ขายสำเร็จจริงแล้ว ไม่สามารถย้ายไปรอขายปกติได้'); return; }
    const found = itemRowByAssetId[assetId];
    if (!found) { errors.push(assetId + ': ไม่พบใบขายออกช่องทางประมูลที่ยังไม่ขายสำเร็จของทรัพย์สินนี้'); return; }
    itemSh.getRange(found.rowNum, itemIdx.Voided + 1).setValue('TRUE');
    cutCountBySaleId[found.saleId] = (cutCountBySaleId[found.saleId] || 0) + 1;
    results.push(assetId);
  });

  if (!results.length) return { ok: false, error: errors.join('; ') || 'ดำเนินการไม่สำเร็จ' };

  // ปิดใบขายออกเดิมที่ไม่เหลือรายการใดเลยหลังตัด (กันใบว่างเปล่าค้างสถานะ Approved)
  Object.keys(cutCountBySaleId).forEach(saleId => {
    if (cutCountBySaleId[saleId] >= (nonVoidedCountBySaleId[saleId] || 0)) {
      saleSh.getRange(approvedAuctionDocRowBySaleId[saleId], saleIdx.Status + 1).setValue(STATUS.VOIDED);
    }
  });

  // คืนสถานะทรัพย์สินที่ตัดสำเร็จกลับเป็น "ใช้งานปกติ" — ล้างค่าส่งประมูล/ราคากลาง/ผลประมูลเดิมด้วย (เหมือน
  // clearAuctionSelection_ ที่ adminRestoreAsset_ ใช้) กันไม่ให้ค้างโชว์ค่าเก่าถ้าทรัพย์สินนี้ถูกตัดชำรุด/ส่งประมูลใหม่
  // ในอนาคต
  const auctionFieldCols = ['SendToAuction', 'AuctionReferencePrice', 'AuctionSold', 'AuctionBuyer', 'AuctionSoldPrice', 'AuctionSoldAt']
    .filter(f => assetsIdx[f] !== undefined)
    .map(f => ({ col: assetsIdx[f] + 1, value: f === 'SendToAuction' || f === 'AuctionSold' ? 'FALSE' : '' }));
  for (let i = 1; i < assetsValues.length; i++) {
    const assetId = String(assetsValues[i][assetsIdx.AssetID]);
    if (results.indexOf(assetId) === -1) continue;
    auctionFieldCols.forEach(f => { assetsSh.getRange(i + 1, f.col).setValue(f.value); });
  }
  setAssetsTag_(results, 'ใช้งาน');

  // เข้าคิวรอขาย (Purpose='Sale') ให้ด้วย ไม่ใช่แค่คืนเป็น "ใช้งานปกติ" เฉยๆ — ให้แสดงเป็น "⏳ รอขาย" ที่หน้า
  // "รายการทรัพย์สิน" แยกจากทรัพย์สินใช้งานปกติทั่วไปได้ชัดเจน (เขียนตรงด้วย setValues ชุดเดียว ไม่เรียก
  // addToAssetQueue_ วนทีละรายการ เพราะฟังก์ชันนั้นอ่านทั้งชีตใหม่ + ล็อกระบบทุกครั้งที่เรียก จะช้าเหมือนปัญหาเดิมถ้า
  // เลือกมาหลายสิบรายการพร้อมกัน)
  const queueSh = getSS_().getSheetByName(SHEETS.TRANSFER_QUEUE);
  const queueValues = queueSh.getDataRange().getValues();
  const queueIdx = indexMap_(queueValues[0]);
  if (queueIdx.Purpose !== undefined) {
    const alreadyQueuedAssetIds = {};
    for (let i = 1; i < queueValues.length; i++) { alreadyQueuedAssetIds[String(queueValues[i][queueIdx.AssetID])] = true; }
    const newQueueRows = [];
    results.forEach(assetId => {
      if (alreadyQueuedAssetIds[assetId]) return; // อยู่ในคิวรอประเภทอื่นอยู่แล้ว (ไม่ควรเกิดขึ้นได้ตามปกติ) ไม่แตะ
      const row = queueValues[0].map(() => '');
      row[queueIdx.AssetID] = assetId;
      row[queueIdx.Purpose] = QUEUE_PURPOSES.SALE;
      row[queueIdx.AddedBy] = 'admin (ส่งกลับไปรอขาย)';
      row[queueIdx.AddedAt] = new Date();
      newQueueRows.push(row);
    });
    if (newQueueRows.length) {
      queueSh.getRange(queueSh.getLastRow() + 1, 1, newQueueRows.length, queueValues[0].length).setValues(newQueueRows);
    }
  }

  invalidateDisposedAssetStatusCache_();
  logActivity_('', 'ADMIN_MOVE_SALE_TO_PENDING', 'admin',
    'ส่งทรัพย์สิน ' + results.length + ' รายการ กลับไปที่หน้ารายการทรัพย์สิน เข้าคิวรอขาย เพื่อสร้างใบขายใหม่กำหนดราคา/ผู้ซื้อเอง: ' + results.join(', '));

  return { ok: true, data: { successCount: results.length, failedCount: errors.length, results: results, errors: errors } };
}

// Admin ยืนยัน "ขายแล้ว" อีกขั้นสำหรับใบขายออกช่องทาง "ขาย" ปกติ (ไม่ใช่ประมูล) ที่อนุมัติแล้ว
// เพิ่มขั้นตอนนี้เพื่อให้ระดับความมั่นใจเดียวกับช่องทาง "ประมูล" ที่ต้องรอจนมีคนประมูลได้ก่อนถึงจะนับว่าขายแล้วจริง —
// ไม่กระทบ AssetStatus/Tag ที่ตัดสินจากการอนุมัติเอกสารเหมือนเดิม (ดู CLAUDE.md) เป็นสถานะเสริมสำหรับ Kanban หน้ารายการขายออกเท่านั้น
// รองรับยืนยัน/ยกเลิกยืนยันขายแล้วครั้งละหลายใบ — ส่ง body.saleIds (array) แทน body.saleId เดี่ยวได้
// (ยังรองรับ body.saleId เดี่ยวแบบเดิมไว้ด้วย เพื่อความเข้ากันได้ย้อนหลัง) แต่ละใบตรวจเงื่อนไขแยกกัน ใบที่ไม่ผ่าน
// เงื่อนไข (ไม่ใช่ Approved/เป็นช่องทางประมูล/ไม่พบ) จะถูกข้ามแล้วรายงานกลับไปเป็น errors แทนที่จะทำให้ทั้งชุดล้มเหลว
function adminConfirmSale_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const saleIds = (Array.isArray(body.saleIds) && body.saleIds.length ? body.saleIds : [body.saleId])
    .map(id => String(id || '').trim()).filter(Boolean);
  if (!saleIds.length) return { ok: false, error: 'กรุณาระบุรหัสใบขายออก' };
  const confirmed = body.confirmed !== false; // ค่าเริ่มต้น true (ยืนยันขายแล้ว) — ส่ง confirmed:false เพื่อยกเลิกการยืนยัน กลับไปเป็น "รอขาย" เท่านั้น

  const sh = getSS_().getSheetByName(SHEETS.SALES);
  let successCount = 0;
  const errors = [];
  saleIds.forEach(saleId => {
    const found = findSaleRow_(saleId);
    if (!found) { errors.push(saleId + ': ไม่พบใบขายออกนี้'); return; }
    if (found.obj.Status !== STATUS.APPROVED) { errors.push(found.obj.RunningNo + ': ดำเนินการได้เฉพาะใบขายออกที่อนุมัติแล้วเท่านั้น'); return; }
    if (found.obj.Channel === 'ประมูล') { errors.push(found.obj.RunningNo + ': ช่องทางประมูลไม่ต้องยืนยันขั้นนี้ (ติดตามความคืบหน้าที่หน้าประมูลขายแทน)'); return; }
    if (found.idx.SaleConfirmedAt === undefined) { errors.push(found.obj.RunningNo + ': ไม่พบคอลัมน์ SaleConfirmedAt กรุณาให้ Admin รัน setup() ใหม่'); return; }
    sh.getRange(found.rowNum, found.idx.SaleConfirmedAt + 1).setValue(confirmed ? new Date() : '');
    logActivity_(saleId, 'ADMIN_CONFIRM_SALE', 'admin', (confirmed ? 'ยืนยันขายแล้ว' : 'ยกเลิกการยืนยันขายแล้ว (กลับเป็นรอขาย)') + 'สำหรับใบขายออก ' + found.obj.RunningNo);
    successCount++;
  });

  if (successCount > 0) invalidateDisposedAssetStatusCache_(); // getAssetLifecycleMeta_ นับ "ขายแล้ว"/"รอขาย" จาก SaleConfirmedAt ด้วย
  if (successCount === 0) return { ok: false, error: errors.join('; ') || 'ดำเนินการไม่สำเร็จ' };
  return { ok: true, data: { successCount: successCount, failedCount: errors.length, errors: errors } };
}

// กันสร้างใบขายออกซ้ำซ้อนให้ทรัพย์สินที่ "ขายไปแล้ว" (Sold) อยู่ก่อนแล้ว (เช่น เคยขายผ่านช่องทางประมูลไปแล้ว แต่มาสร้าง
// ใบขายออกปกติซ้ำอีกใบโดยไม่รู้ตัว) — เดิมฟังก์ชันนี้ไม่เช็คเลย ทำให้ทรัพย์สินชิ้นเดียวมีใบขายออกอนุมัติแล้วพร้อมกัน 2 ใบ
// คนละช่องทางได้ (บั๊กที่พบจริง: FA-41-65-406/FA-41-66-434 ไปโผล่ซ้ำทั้งตาราง "ขาย" และ "ขายจากการประมูล" ที่หน้า
// "ทรัพย์สินที่ขายแล้ว" พร้อมกัน) — เจาะจงเฉพาะสถานะ 'Sold' เท่านั้น ไม่บล็อก 'WrittenOff' เพราะขายทรัพย์สินที่ตัดชำรุด
// ไปแล้ว (ขายเป็นเศษซาก) เป็นขั้นตอนปกติที่ตั้งใจรองรับอยู่แล้ว (ดู "ขายแล้วทับตัดชำรุดเสมอ" ใน computeDisposalData_
// และ CLAUDE.md) — ถ้าบล็อกด้วยจะขัดกับ Admin ที่ต้องการเลือกทรัพย์สินหลายสถานะ (ใช้งานอยู่ปนกับตัดชำรุดแล้ว) มาสร้าง
// ใบขายออกใบเดียวกัน
function createSale_(body) {
  const items = body.items || [];
  if (!items.length) return { ok: false, error: 'ต้องมีรายการทรัพย์สินอย่างน้อย 1 รายการ' };

  const disposedForCreate = getDisposedAssetStatus_();
  const alreadySoldIds = items.map(it => String(it.assetId || '')).filter(id => id && disposedForCreate[id] === 'Sold');
  if (alreadySoldIds.length) {
    return { ok: false, error: 'ทรัพย์สินต่อไปนี้ขายไปแล้ว ไม่สามารถสร้างใบขายออกซ้ำได้ (กรุณากด "คืนสถานะใช้งาน (Admin)" ก่อน ถ้าต้องการทำรายการใหม่): ' + alreadySoldIds.join(', ') };
  }

  const user = getRequestingUser_(body.password);
  if (!user) return { ok: false, error: 'รหัสผ่านไม่ถูกต้อง กรุณาเข้าสู่ระบบใหม่' };
  const categoryErr = checkCategoryEnabled_(user, QUEUE_PURPOSES.SALE, 'ขายออก');
  if (categoryErr) return categoryErr;
  if (!canManageDept_(user, body.fromDept)) return { ok: false, error: 'ไม่มีสิทธิ์สร้างใบขายออกให้หน่วยงานนี้' };

  const dept = getDeptByName_(body.fromDept);
  const skipApproval = !!(dept && dept.SkipApprovalEmail);
  if (!skipApproval && !body.approverEmail) return { ok: false, error: 'ต้องระบุอีเมลผู้อนุมัติ' };

  const fromDeptCode = getCodeForDept_(body.fromDept) || 'GEN';
  const saleId = Utilities.getUuid();
  const token = Utilities.getUuid();
  const now = new Date();
  const status = skipApproval ? STATUS.APPROVED : STATUS.PENDING;
  // ช่องทางจำหน่าย: 'ประมูล' = อนุมัติแล้วให้ไปเป็นตัวเลือกในหน้าคัดเลือกรายการประมูล (เหมือนตัดชำรุด),
  // ค่าอื่นถือเป็น 'ขาย' (ขายตรง ไม่ต้องประมูล) ซึ่งเป็นค่าเริ่มต้น
  const channel = body.channel === 'ประมูล' ? 'ประมูล' : 'ขาย';

  // ล็อกช่วงออกเลขที่เอกสาร + บันทึกแถวหลัก กันเลขที่ซ้ำเมื่อมีคนสร้างเอกสารพร้อมกันหลายคน
  const runningNo = withLock_(() => {
    const rn = getNextRunningNo_(fromDeptCode + 'S', SHEETS.SALES, dept && dept.StartSeqSale);
    const sSheet = getSS_().getSheetByName(SHEETS.SALES);
    const sValues = sSheet.getDataRange().getValues();
    const sIdx = indexMap_(sValues[0]);
    const newRow = sValues[0].map(() => '');
    newRow[sIdx.SaleID] = saleId;
    newRow[sIdx.RunningNo] = rn;
    newRow[sIdx.CreatedAt] = now;
    newRow[sIdx.FromDept] = body.fromDept || '';
    newRow[sIdx.FromDeptCode] = fromDeptCode;
    newRow[sIdx.Buyer] = body.buyer || '';
    newRow[sIdx.Remark] = body.remark || '';
    newRow[sIdx.Status] = status;
    newRow[sIdx.ApproverName] = body.approverName || '';
    newRow[sIdx.ApproverEmail] = body.approverEmail || '';
    newRow[sIdx.ApprovalToken] = token;
    newRow[sIdx.ApprovedAt] = skipApproval ? now : '';
    newRow[sIdx.ApproverComment] = skipApproval ? 'อนุมัติอัตโนมัติ (หน่วยงานนี้ไม่ต้องขออนุมัติ)' : '';
    newRow[sIdx.CreatedBy] = body.createdBy || '';
    newRow[sIdx.CreatedByEmail] = body.createdByEmail || '';
    if (sIdx.Channel !== undefined) newRow[sIdx.Channel] = channel;
    sSheet.appendRow(newRow);
    return rn;
  });

  const iSheet = getSS_().getSheetByName(SHEETS.SALE_ITEMS);
  const iHeaders = iSheet.getRange(1, 1, 1, iSheet.getLastColumn()).getValues()[0];
  const iIdx = indexMap_(iHeaders);
  const itemRows = items.map((it, i) => {
    const row = iHeaders.map(() => '');
    row[iIdx.SaleID] = saleId;
    row[iIdx.LineNo] = i + 1;
    row[iIdx.AssetID] = it.assetId || '';
    row[iIdx.AssetName] = it.assetName || '';
    row[iIdx.ScrapPrice] = it.scrapPrice || 0;
    row[iIdx.AuctionPrice] = it.auctionPrice || 0;
    row[iIdx.SalePrice] = it.salePrice || 0;
    row[iIdx.Remark] = it.remark || '';
    row[iIdx.ImageURL] = imagesToCell_(it.images);
    return row;
  });
  if (itemRows.length) {
    iSheet.getRange(iSheet.getLastRow() + 1, 1, itemRows.length, iHeaders.length).setValues(itemRows);
  }

  let emailResult = { ok: true };
  if (skipApproval) {
    const soldAssetIdsNow = items.map(it => it.assetId).filter(Boolean);
    purgeAssetFromAllQueues_(soldAssetIdsNow);
    setAssetsTag_(soldAssetIdsNow, 'ขาย');
    invalidateDisposedAssetStatusCache_();
    exportDocToSharePointSafe_('sale', getSaleFull_(saleId));
    logActivity_(saleId, 'CREATE_SALE', body.createdBy || 'unknown', 'สร้างใบขายออกทรัพย์สิน ' + runningNo + ' (อนุมัติอัตโนมัติ)');
  } else {
    invalidateDisposedAssetStatusCache_(); // เพิ่งสร้างใบรออนุมัติ ต้องล้างแคช เพราะ getAssetLifecycleMeta_ นับรวม "รอขาย" จากใบรออนุมัติด้วย
    logActivity_(saleId, 'CREATE_SALE', body.createdBy || 'unknown', 'สร้างใบขายออกทรัพย์สิน ' + runningNo);
    emailResult = sendSaleApprovalEmail_(saleId, runningNo, body, items, token);
  }

  return { ok: true, data: { saleId, runningNo, emailSent: emailResult.ok, emailError: emailResult.error || null, autoApproved: skipApproval } };
}

function getSaleApprovalView_(saleId, token) {
  const found = findSaleRow_(saleId);
  if (!found) return { ok: false, error: 'ไม่พบใบขายออกนี้' };
  if (String(found.obj.ApprovalToken) !== String(token)) {
    return { ok: false, error: 'ลิงก์ไม่ถูกต้องหรือหมดอายุ' };
  }
  const items = getSaleItems_(saleId);
  const obj = Object.assign({}, found.obj);
  delete obj.ApprovalToken;
  obj.Items = items;
  return { ok: true, data: obj };
}

// token = ลิงก์ที่ส่งให้ผู้อนุมัติทางอีเมล (วิธีปกติ) — หรือ Admin ส่ง password แทนได้ (isAdminOverride)
// เผื่อกรณีหาอีเมล/ลิงก์เดิมไม่เจอ หรืออยากให้ Admin ยกเลิกเอกสารที่ค้างรออนุมัติได้เองโดยตรงจากในระบบ
function decideSale_(body) {
  const saleId = body.saleId;
  const token = body.token;
  const decision = body.decision; // 'Approved' | 'Rejected'
  const found = findSaleRow_(saleId);
  if (!found) return { ok: false, error: 'ไม่พบใบขายออกนี้' };
  const isAdminOverride = checkAdminPassword_(body.password);
  if (!isAdminOverride && String(found.obj.ApprovalToken) !== String(token)) {
    return { ok: false, error: 'ลิงก์ไม่ถูกต้องหรือหมดอายุ' };
  }
  if (found.obj.Status !== STATUS.PENDING) {
    return { ok: false, error: 'ใบขายออกนี้ถูกดำเนินการไปแล้ว (สถานะปัจจุบัน: ' + found.obj.Status + ')' };
  }
  if (decision !== STATUS.APPROVED && decision !== STATUS.REJECTED) {
    return { ok: false, error: 'decision ไม่ถูกต้อง' };
  }

  const sh = getSS_().getSheetByName(SHEETS.SALES);
  const idx = found.idx;
  const rowNum = found.rowNum;
  sh.getRange(rowNum, idx.Status + 1).setValue(decision);
  sh.getRange(rowNum, idx.ApprovedAt + 1).setValue(new Date());
  sh.getRange(rowNum, idx.ApproverComment + 1).setValue(body.comment || (isAdminOverride ? 'ดำเนินการโดย Admin' : ''));

  if (decision === STATUS.APPROVED) {
    const soldAssetIds = getSaleItems_(saleId).map(it => it.AssetID).filter(Boolean);
    purgeAssetFromAllQueues_(soldAssetIds);
    setAssetsTag_(soldAssetIds, 'ขาย');
    invalidateDisposedAssetStatusCache_();
    exportDocToSharePointSafe_('sale', getSaleFull_(saleId));
  }

  logActivity_(saleId, 'SALE_' + decision.toUpperCase(), isAdminOverride ? 'admin' : (found.obj.ApproverName || found.obj.ApproverEmail), body.comment || (isAdminOverride ? 'ดำเนินการโดย Admin' : ''));

  sendSaleDecisionNotification_(getSaleFull_(saleId), decision, body.comment || '', isAdminOverride);

  if (isAdminOverride) {
    sendAdminOverrideNoticeToApprover_('ใบขายออกทรัพย์สิน', found.obj.RunningNo, decision, found.obj.ApproverEmail, null);
  }

  return { ok: true, data: { saleId, status: decision } };
}

// ============================================================
// WRITE-OFFS — ตัดชำรุดทรัพย์สิน (ราคาซาก)
// ============================================================
// params.status='Sold' เป็นสถานะพิเศษที่ไม่มีอยู่จริงในคอลัมน์ Status ของชีต WriteOffs เอง (มีแค่ PendingApproval/
// Approved/Rejected/Voided) — ใช้กรอง "ตัดชำรุดแล้วขายได้" คือใบตัดชำรุดที่อนุมัติแล้ว และมีทรัพย์สินอย่างน้อย 1 รายการ
// ในใบนั้นถูก Admin ทำเครื่องหมาย AuctionSold แล้วที่หน้า "คัดเลือกรายการประมูล" (ดู adminSetAuctionSold_)
function getWriteOffs_(params) {
  const sh = getSS_().getSheetByName(SHEETS.WRITEOFFS);
  const values = sh.getDataRange().getValues();
  const headers = values.shift();
  const idx = indexMap_(headers);
  let rows = values.map(r => rowToObj_(r, idx));

  const filterSold = params.status === 'Sold';
  if (params.status && !filterSold) rows = rows.filter(r => r.Status === params.status);
  if (params.dept) rows = rows.filter(r => r.FromDept === params.dept);
  if (params.from) rows = rows.filter(r => new Date(r.CreatedAt) >= new Date(params.from));
  if (params.to) rows = rows.filter(r => new Date(r.CreatedAt) <= new Date(params.to + 'T23:59:59'));
  if (params.q) {
    const qq = params.q.toLowerCase();
    rows = rows.filter(r =>
      String(r.RunningNo).toLowerCase().indexOf(qq) !== -1 ||
      String(r.Reason).toLowerCase().indexOf(qq) !== -1
    );
  }
  rows.sort((a, b) => new Date(b.CreatedAt) - new Date(a.CreatedAt));

  const itemSh = getSS_().getSheetByName(SHEETS.WRITEOFF_ITEMS);
  const itemValues = itemSh.getDataRange().getValues();
  const itemHeaders = itemValues.shift();
  const itemIdx = indexMap_(itemHeaders);
  const counts = {};
  const images = {};
  const assetIdsByWriteOff = {};
  itemValues.forEach(r => {
    const wid = r[itemIdx.WriteOffID];
    counts[wid] = (counts[wid] || 0) + 1;
    const imgs = cellToImages_(r[itemIdx.ImageURL]);
    if (imgs.length) images[wid] = (images[wid] || []).concat(imgs);
    (assetIdsByWriteOff[wid] = assetIdsByWriteOff[wid] || []).push(String(r[itemIdx.AssetID]));
  });
  const auctionSoldIds = getAuctionSoldAssetIdMap_();
  rows.forEach(r => {
    r.ItemCount = counts[r.WriteOffID] || 0;
    r.AllImages = (images[r.WriteOffID] || []).join(', ');
    r.SoldViaAuction = (assetIdsByWriteOff[r.WriteOffID] || []).some(id => auctionSoldIds[id]);
  });

  if (filterSold) rows = rows.filter(r => r.Status === STATUS.APPROVED && r.SoldViaAuction);

  return rows;
}

function getWriteOffFull_(writeOffId) {
  const w = findWriteOffRow_(writeOffId);
  if (!w) return null;
  const obj = w.obj;
  obj.Items = getWriteOffItems_(writeOffId);
  delete obj.ApprovalToken;
  return obj;
}

function getWriteOffItems_(writeOffId) {
  const sh = getSS_().getSheetByName(SHEETS.WRITEOFF_ITEMS);
  const values = sh.getDataRange().getValues();
  const headers = values.shift();
  const idx = indexMap_(headers);
  return values
    .map(r => rowToObj_(r, idx))
    .filter(r => r.WriteOffID === writeOffId)
    .sort((a, b) => a.LineNo - b.LineNo)
    .map(r => { r.Images = cellToImages_(r.ImageURL); return r; });
}

function findWriteOffRow_(writeOffId) {
  const sh = getSS_().getSheetByName(SHEETS.WRITEOFFS);
  const values = sh.getDataRange().getValues();
  const headers = values[0];
  const idx = indexMap_(headers);
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx.WriteOffID]) === String(writeOffId)) {
      return { rowNum: i + 1, obj: rowToObj_(values[i], idx), idx };
    }
  }
  return null;
}

// กันสร้างใบตัดชำรุดซ้ำซ้อนให้ทรัพย์สินที่มีใบขาย/ใบตัดชำรุดที่อนุมัติแล้วอยู่ก่อนแล้ว — เหตุผลเดียวกับการ์ดใน createSale_
function createWriteOff_(body) {
  const items = body.items || [];
  if (!items.length) return { ok: false, error: 'ต้องมีรายการทรัพย์สินอย่างน้อย 1 รายการ' };

  const disposedForCreate = getDisposedAssetStatus_();
  const alreadyDisposedIds = items.map(it => String(it.assetId || '')).filter(id => id && disposedForCreate[id]);
  if (alreadyDisposedIds.length) {
    return { ok: false, error: 'ทรัพย์สินต่อไปนี้มีใบขาย/ใบตัดชำรุดที่อนุมัติแล้วอยู่ก่อน ไม่สามารถสร้างใบตัดชำรุดซ้ำได้ (กรุณากด "คืนสถานะใช้งาน (Admin)" ก่อน ถ้าต้องการทำรายการใหม่): ' + alreadyDisposedIds.join(', ') };
  }

  const user = getRequestingUser_(body.password);
  if (!user) return { ok: false, error: 'รหัสผ่านไม่ถูกต้อง กรุณาเข้าสู่ระบบใหม่' };
  const categoryErr = checkCategoryEnabled_(user, QUEUE_PURPOSES.WRITEOFF, 'ตัดชำรุด');
  if (categoryErr) return categoryErr;
  if (!canManageDept_(user, body.fromDept)) return { ok: false, error: 'ไม่มีสิทธิ์สร้างใบตัดชำรุดให้หน่วยงานนี้' };

  const dept = getDeptByName_(body.fromDept);
  const skipApproval = !!(dept && dept.SkipApprovalEmail);
  if (!skipApproval && !body.approverEmail) return { ok: false, error: 'ต้องระบุอีเมลผู้อนุมัติ' };

  const fromDeptCode = getCodeForDept_(body.fromDept) || 'GEN';
  const writeOffId = Utilities.getUuid();
  const token = Utilities.getUuid();
  const now = new Date();
  const status = skipApproval ? STATUS.APPROVED : STATUS.PENDING;

  // ล็อกช่วงออกเลขที่เอกสาร + บันทึกแถวหลัก กันเลขที่ซ้ำเมื่อมีคนสร้างเอกสารพร้อมกันหลายคน
  const runningNo = withLock_(() => {
    const rn = getNextRunningNo_(fromDeptCode + 'W', SHEETS.WRITEOFFS, dept && dept.StartSeqWriteOff);
    const wSheet = getSS_().getSheetByName(SHEETS.WRITEOFFS);
    const wValues = wSheet.getDataRange().getValues();
    const wIdx = indexMap_(wValues[0]);
    const newRow = wValues[0].map(() => '');
    newRow[wIdx.WriteOffID] = writeOffId;
    newRow[wIdx.RunningNo] = rn;
    newRow[wIdx.CreatedAt] = now;
    newRow[wIdx.FromDept] = body.fromDept || '';
    newRow[wIdx.FromDeptCode] = fromDeptCode;
    newRow[wIdx.Reason] = body.reason || '';
    newRow[wIdx.Remark] = body.remark || '';
    newRow[wIdx.Status] = status;
    newRow[wIdx.ApproverName] = body.approverName || '';
    newRow[wIdx.ApproverEmail] = body.approverEmail || '';
    newRow[wIdx.ApprovalToken] = token;
    newRow[wIdx.ApprovedAt] = skipApproval ? now : '';
    newRow[wIdx.ApproverComment] = skipApproval ? 'อนุมัติอัตโนมัติ (หน่วยงานนี้ไม่ต้องขออนุมัติ)' : '';
    newRow[wIdx.CreatedBy] = body.createdBy || '';
    newRow[wIdx.CreatedByEmail] = body.createdByEmail || '';
    wSheet.appendRow(newRow);
    return rn;
  });

  const iSheet = getSS_().getSheetByName(SHEETS.WRITEOFF_ITEMS);
  const iHeaders = iSheet.getRange(1, 1, 1, iSheet.getLastColumn()).getValues()[0];
  const iIdx = indexMap_(iHeaders);
  const itemRows = items.map((it, i) => {
    const row = iHeaders.map(() => '');
    row[iIdx.WriteOffID] = writeOffId;
    row[iIdx.LineNo] = i + 1;
    row[iIdx.AssetID] = it.assetId || '';
    row[iIdx.AssetName] = it.assetName || '';
    row[iIdx.ScrapPrice] = it.scrapPrice || 0;
    row[iIdx.Remark] = it.remark || '';
    row[iIdx.ImageURL] = imagesToCell_(it.images);
    return row;
  });
  if (itemRows.length) {
    iSheet.getRange(iSheet.getLastRow() + 1, 1, itemRows.length, iHeaders.length).setValues(itemRows);
  }

  let emailResult = { ok: true };
  if (skipApproval) {
    const writtenOffAssetIdsNow = items.map(it => it.assetId).filter(Boolean);
    purgeAssetFromAllQueues_(writtenOffAssetIdsNow);
    setAssetsTag_(writtenOffAssetIdsNow, 'ชำรุด');
    invalidateDisposedAssetStatusCache_();
    exportDocToSharePointSafe_('writeoff', getWriteOffFull_(writeOffId));
    logActivity_(writeOffId, 'CREATE_WRITEOFF', body.createdBy || 'unknown', 'สร้างใบตัดชำรุดทรัพย์สิน ' + runningNo + ' (อนุมัติอัตโนมัติ)');
  } else {
    invalidateDisposedAssetStatusCache_(); // เพิ่งสร้างใบรออนุมัติ ต้องล้างแคช เพราะ getAssetLifecycleMeta_ นับรวม "รอตัดชำรุด" จากใบรออนุมัติด้วย
    logActivity_(writeOffId, 'CREATE_WRITEOFF', body.createdBy || 'unknown', 'สร้างใบตัดชำรุดทรัพย์สิน ' + runningNo);
    emailResult = sendWriteOffApprovalEmail_(writeOffId, runningNo, body, items, token);
  }

  return { ok: true, data: { writeOffId, runningNo, emailSent: emailResult.ok, emailError: emailResult.error || null, autoApproved: skipApproval } };
}

function getWriteOffApprovalView_(writeOffId, token) {
  const found = findWriteOffRow_(writeOffId);
  if (!found) return { ok: false, error: 'ไม่พบใบตัดชำรุดนี้' };
  if (String(found.obj.ApprovalToken) !== String(token)) {
    return { ok: false, error: 'ลิงก์ไม่ถูกต้องหรือหมดอายุ' };
  }
  const items = getWriteOffItems_(writeOffId);
  const obj = Object.assign({}, found.obj);
  delete obj.ApprovalToken;
  obj.Items = items;
  return { ok: true, data: obj };
}

// token = ลิงก์ที่ส่งให้ผู้อนุมัติทางอีเมล (วิธีปกติ) — หรือ Admin ส่ง password แทนได้ (isAdminOverride)
// เผื่อกรณีหาอีเมล/ลิงก์เดิมไม่เจอ หรืออยากให้ Admin ยกเลิกเอกสารที่ค้างรออนุมัติได้เองโดยตรงจากในระบบ
function decideWriteOff_(body) {
  const writeOffId = body.writeOffId;
  const token = body.token;
  const decision = body.decision; // 'Approved' | 'Rejected'
  const found = findWriteOffRow_(writeOffId);
  if (!found) return { ok: false, error: 'ไม่พบใบตัดชำรุดนี้' };
  const isAdminOverride = checkAdminPassword_(body.password);
  if (!isAdminOverride && String(found.obj.ApprovalToken) !== String(token)) {
    return { ok: false, error: 'ลิงก์ไม่ถูกต้องหรือหมดอายุ' };
  }
  if (found.obj.Status !== STATUS.PENDING) {
    return { ok: false, error: 'ใบตัดชำรุดนี้ถูกดำเนินการไปแล้ว (สถานะปัจจุบัน: ' + found.obj.Status + ')' };
  }
  if (decision !== STATUS.APPROVED && decision !== STATUS.REJECTED) {
    return { ok: false, error: 'decision ไม่ถูกต้อง' };
  }

  const sh = getSS_().getSheetByName(SHEETS.WRITEOFFS);
  const idx = found.idx;
  const rowNum = found.rowNum;
  sh.getRange(rowNum, idx.Status + 1).setValue(decision);
  sh.getRange(rowNum, idx.ApprovedAt + 1).setValue(new Date());
  sh.getRange(rowNum, idx.ApproverComment + 1).setValue(body.comment || (isAdminOverride ? 'ดำเนินการโดย Admin' : ''));

  if (decision === STATUS.APPROVED) {
    const writtenOffAssetIds = getWriteOffItems_(writeOffId).map(it => it.AssetID).filter(Boolean);
    purgeAssetFromAllQueues_(writtenOffAssetIds);
    setAssetsTag_(writtenOffAssetIds, 'ชำรุด');
    invalidateDisposedAssetStatusCache_();
    exportDocToSharePointSafe_('writeoff', getWriteOffFull_(writeOffId));
  }

  logActivity_(writeOffId, 'WRITEOFF_' + decision.toUpperCase(), isAdminOverride ? 'admin' : (found.obj.ApproverName || found.obj.ApproverEmail), body.comment || (isAdminOverride ? 'ดำเนินการโดย Admin' : ''));

  sendWriteOffDecisionNotification_(getWriteOffFull_(writeOffId), decision, body.comment || '', isAdminOverride);

  if (isAdminOverride) {
    sendAdminOverrideNoticeToApprover_('ใบตัดชำรุดทรัพย์สิน', found.obj.RunningNo, decision, found.obj.ApproverEmail, null);
  }

  return { ok: true, data: { writeOffId, status: decision } };
}

// ============================================================
// IMAGE UPLOAD (Google Drive)
// ============================================================
function uploadImage_(body) {
  const user = getRequestingUser_(body.password);
  if (!user) return { ok: false, error: 'กรุณาเข้าสู่ระบบก่อนอัปโหลดรูปภาพ' };
  try {
    const folder = getOrCreateFolder_(CONFIG.DRIVE_FOLDER_NAME);
    const contentType = body.contentType || 'image/jpeg';
    const bytes = Utilities.base64Decode(body.base64.split(',').pop());
    const blob = Utilities.newBlob(bytes, contentType, (body.fileName || 'asset') + '_' + Date.now() + '.jpg');
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const url = 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1000';
    return { ok: true, data: { url: url, fileId: file.getId() } };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

function getOrCreateFolder_(name) {
  const it = DriveApp.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder(name);
}

// ============================================================
// EMAIL
// ============================================================
// recipientEmail/roleLabel: ต้องส่งขออนุมัติแยกทั้ง 2 ฝ่าย (ฝ่ายโอน/ฝ่ายรับโอน) คนละอีเมล คนละ token
// — เอกสารมีผลก็ต่อเมื่อทั้งคู่อนุมัติ (ดู decideTransfer_) roleLabel บอกผู้รับว่าตัวเองเป็นฝ่ายไหน
function sendApprovalEmail_(transferId, runningNo, body, items, token, recipientEmail, roleLabel) {
  try {
    const approveUrl = CONFIG.FRONTEND_URL + '?view=approve&id=' + encodeURIComponent(transferId) + '&token=' + encodeURIComponent(token);
    const itemsHtml = items.map((it, i) => (
      '<tr>' +
      '<td style="border:1px solid #ddd;padding:6px;text-align:center;">' + (i + 1) + '</td>' +
      '<td style="border:1px solid #ddd;padding:6px;">' + ((it.images || []).filter(Boolean).slice(0, ITEM_IMAGE_LIMIT).map(u => '<img src="' + u + '" width="34" style="border-radius:4px;margin:1px;">').join('') || '-') + '</td>' +
      '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(it.assetId) + '</td>' +
      '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(it.assetName) + '</td>' +
      '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(it.remark || '') + '</td>' +
      '</tr>'
    )).join('');

    const html =
      '<div style="font-family:Sarabun,Arial,sans-serif;max-width:640px;margin:auto;">' +
      '<h2 style="color:#1a3c6e;">' + CONFIG.COMPANY_NAME + '</h2>' +
      '<h3>ใบโอนย้ายทรัพย์สิน เลขที่ ' + runningNo + '</h3>' +
      '<p><b>เรื่อง:</b> ' + escapeHtml_(body.subject === 'อื่นๆ' ? body.subjectOther : body.subject) + '</p>' +
      '<p><b>เพื่อ:</b> ' + escapeHtml_(body.purpose || '-') + '</p>' +
      '<p><b>จาก:</b> ' + escapeHtml_(body.fromDept) + ' &nbsp; <b>ไปยัง:</b> ' + escapeHtml_(body.toDept) + '</p>' +
      '<table style="border-collapse:collapse;width:100%;font-size:13px;">' +
      '<tr style="background:#f0f4f8;"><th style="border:1px solid #ddd;padding:6px;">#</th><th style="border:1px solid #ddd;padding:6px;">รูป</th><th style="border:1px solid #ddd;padding:6px;">รหัส</th><th style="border:1px solid #ddd;padding:6px;">รายการ</th><th style="border:1px solid #ddd;padding:6px;">หมายเหตุ</th></tr>' +
      itemsHtml +
      '</table>' +
      '<p style="margin-top:20px;">ท่านเป็นผู้อนุมัติ' + escapeHtml_(roleLabel || '') + ' — เอกสารนี้ต้องได้รับอนุมัติจากทั้ง 2 ฝ่าย (ฝ่ายโอน + ฝ่ายรับโอน) จึงจะมีผล กรุณาตรวจสอบรายละเอียดฉบับเต็มและพิจารณาอนุมัติที่ลิงก์ด้านล่าง:</p>' +
      '<p><a href="' + approveUrl + '" style="background:#1a3c6e;color:#fff;padding:12px 24px;border-radius:6px;text-decoration:none;display:inline-block;">เปิดใบโอนย้ายเพื่อพิจารณาอนุมัติ</a></p>' +
      '<p style="color:#888;font-size:12px;">ผู้ขอ: ' + escapeHtml_(body.createdBy || '-') + '</p>' +
      '</div>';

    MailApp.sendEmail({
      to: recipientEmail,
      subject: '[ขออนุมัติ] ใบโอนย้ายทรัพย์สิน ' + runningNo + ' — ' + CONFIG.COMPANY_NAME,
      htmlBody: html
    });
    return { ok: true };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

// Admin ใช้รหัสผ่าน Admin อนุมัติ/ไม่อนุมัติแทนผู้อนุมัติที่ยังค้างพิจารณาได้ (ทุกประเภทเอกสาร:
// โอนย้าย/ขายออก-ประมูล/ตัดชำรุด) — เมื่อ override แบบนี้ ต้องแจ้งอีเมลไปยังผู้อนุมัติที่ยังค้างอยู่
// (คนที่ยังไม่ได้กดอนุมัติ/ไม่อนุมัติเอง) ว่า Admin ได้ดำเนินการแทนแล้ว ไม่ต้องกดอะไรอีก — best-effort
// เหมือนฟังก์ชันแจ้งเตือนอื่นๆ ไม่กระทบผลลัพธ์หลักแม้ส่งอีเมลไม่สำเร็จ
function sendAdminOverrideNoticeToApprover_(docTypeLabel, runningNo, decision, approverEmail, roleLabel) {
  try {
    if (!approverEmail) return;
    const statusThai = decision === STATUS.APPROVED ? 'อนุมัติ' : 'ไม่อนุมัติ';
    const html =
      '<div style="font-family:Sarabun,Arial,sans-serif;max-width:600px;margin:auto;">' +
      '<h3>' + escapeHtml_(docTypeLabel) + ' เลขที่ ' + runningNo + '</h3>' +
      '<p style="font-size:15px;">Admin ได้ดำเนินการพิจารณา' + (roleLabel ? 'ในส่วนของ' + escapeHtml_(roleLabel) + ' ' : '') + 'แทนท่านแล้ว (ผล: <b>' + statusThai + '</b>) ท่านไม่ต้องดำเนินการใดๆ เพิ่มเติม</p>' +
      '</div>';
    MailApp.sendEmail({
      to: approverEmail,
      subject: '[Admin ดำเนินการแทน] ' + docTypeLabel + ' ' + runningNo,
      htmlBody: html
    });
  } catch (err) {
    Logger.log('sendAdminOverrideNoticeToApprover_ error: ' + err);
  }
}

// ส่งอีเมลแจ้งผลการพิจารณาให้ผู้ขอ (CreatedByEmail) ในรูปแบบเดียวกับแบบฟอร์มใบโอนย้ายตัวเต็ม (เหมือน PDF ที่
// ขึ้น SharePoint/พิมพ์ในระบบ) แทนข้อความสั้นๆ เดิม — transferObj ต้องเป็นค่าล่าสุดหลังเขียนผลแล้ว (มี Items)
// ดู buildTransferPdfHtml_/pdfTransferApprovalFooter_ สำหรับโครงสร้างฟอร์ม
function sendDecisionNotification_(transferObj, decision, comment, isAdminOverride) {
  try {
    if (!transferObj.CreatedByEmail) return;
    const statusThai = decision === STATUS.APPROVED ? 'อนุมัติ' : 'ไม่อนุมัติ';
    const color = decision === STATUS.APPROVED ? '#1a7d3c' : '#c0392b';
    const banner = '<p style="font-size:16px;">ใบโอนย้ายทรัพย์สินนี้ได้รับการพิจารณาแล้ว สถานะ: <b style="color:' + color + ';">' + statusThai + '</b></p>';
    const inlineImages = {};
    const html = buildTransferPdfHtml_(transferObj, isAdminOverride, inlineImages).replace('<body>', '<body>' + banner);
    MailApp.sendEmail({
      to: transferObj.CreatedByEmail,
      subject: '[' + statusThai + '] ใบโอนย้ายทรัพย์สิน ' + transferObj.RunningNo,
      htmlBody: html,
      inlineImages: inlineImages
    });
  } catch (err) {
    Logger.log('sendDecisionNotification_ error: ' + err);
  }
}

// แจ้ง "ผู้โอน" (FromSignEmail) และ "ผู้รับโอน" (ToSignEmail) ว่าใบโอนย้ายอนุมัติแล้ว — ส่งเฉพาะตอนอนุมัติ
// finalize จริงเท่านั้น (ทั้งเส้นทางอนุมัติอัตโนมัติ, อนุมัติฝ่ายเดียวของเอกสารเก่า, และอนุมัติครบ 2 ฝ่าย
// ของเอกสารที่ต้องอนุมัติคู่) ทั้งสองอีเมลไม่บังคับกรอก — ถ้าฝ่ายใดไม่ได้กรอกไว้ก็ข้ามเงียบๆ ไม่ error เฉพาะ
// ฝ่ายนั้น เหมือน sendDecisionNotification_ คือ best-effort ไม่กระทบผลลัพธ์หลักของการอนุมัติแม้ส่งอีเมลไม่สำเร็จ
function sendRecipientNotification_(transferObj, items) {
  sendTransferPartyNotification_(transferObj, items, transferObj.FromSignEmail, 'ผู้โอน');
  sendTransferPartyNotification_(transferObj, items, transferObj.ToSignEmail, 'ผู้รับโอน');
}

function sendTransferPartyNotification_(transferObj, items, recipientEmail, roleLabel) {
  try {
    if (!recipientEmail) return;
    const itemsHtml = (items || []).map((it, i) => (
      '<tr>' +
      '<td style="border:1px solid #ddd;padding:6px;text-align:center;">' + (i + 1) + '</td>' +
      '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(it.AssetID) + '</td>' +
      '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(it.AssetName) + '</td>' +
      '</tr>'
    )).join('');
    const html =
      '<div style="font-family:Sarabun,Arial,sans-serif;max-width:600px;margin:auto;">' +
      '<h2 style="color:#1a3c6e;">' + CONFIG.COMPANY_NAME + '</h2>' +
      '<h3>ใบโอนย้ายทรัพย์สิน เลขที่ ' + transferObj.RunningNo + '</h3>' +
      '<p style="font-size:15px;">ใบโอนย้ายทรัพย์สินที่ท่านเป็น' + escapeHtml_(roleLabel) + ' ได้รับการอนุมัติเรียบร้อยแล้ว</p>' +
      '<p><b>จาก:</b> ' + escapeHtml_(transferObj.FromDept) + ' &nbsp; <b>ไปยัง:</b> ' + escapeHtml_(transferObj.ToDept) + '</p>' +
      '<table style="border-collapse:collapse;width:100%;font-size:13px;">' +
      '<tr style="background:#f0f4f8;"><th style="border:1px solid #ddd;padding:6px;">#</th><th style="border:1px solid #ddd;padding:6px;">รหัส</th><th style="border:1px solid #ddd;padding:6px;">รายการ</th></tr>' +
      itemsHtml +
      '</table>' +
      '</div>';
    MailApp.sendEmail({
      to: recipientEmail,
      subject: '[โอนย้ายถึงท่าน] ใบโอนย้ายทรัพย์สิน ' + transferObj.RunningNo + ' — ' + CONFIG.COMPANY_NAME,
      htmlBody: html
    });
  } catch (err) {
    Logger.log('sendTransferPartyNotification_ error: ' + err);
  }
}

function sendSaleApprovalEmail_(saleId, runningNo, body, items, token) {
  try {
    const approveUrl = CONFIG.FRONTEND_URL + '?view=approveSale&id=' + encodeURIComponent(saleId) + '&token=' + encodeURIComponent(token);
    const itemsHtml = items.map((it, i) => (
      '<tr>' +
      '<td style="border:1px solid #ddd;padding:6px;text-align:center;">' + (i + 1) + '</td>' +
      '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(it.assetId) + '</td>' +
      '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(it.assetName) + '</td>' +
      '<td style="border:1px solid #ddd;padding:6px;text-align:right;">' + fmtMoneyServer_(it.scrapPrice) + '</td>' +
      '<td style="border:1px solid #ddd;padding:6px;text-align:right;">' + fmtMoneyServer_(it.auctionPrice) + '</td>' +
      '<td style="border:1px solid #ddd;padding:6px;text-align:right;">' + fmtMoneyServer_(it.salePrice) + '</td>' +
      '</tr>'
    )).join('');

    const html =
      '<div style="font-family:Sarabun,Arial,sans-serif;max-width:640px;margin:auto;">' +
      '<h2 style="color:#1a3c6e;">' + CONFIG.COMPANY_NAME + '</h2>' +
      '<h3>ใบขายออกทรัพย์สิน เลขที่ ' + runningNo + '</h3>' +
      '<p><b>หน่วยงาน:</b> ' + escapeHtml_(body.fromDept) + '</p>' +
      '<p><b>ผู้ซื้อ/ผู้ประมูลได้:</b> ' + escapeHtml_(body.buyer || '-') + '</p>' +
      '<p><b>หมายเหตุ:</b> ' + escapeHtml_(body.remark || '-') + '</p>' +
      '<table style="border-collapse:collapse;width:100%;font-size:13px;">' +
      '<tr style="background:#f0f4f8;"><th style="border:1px solid #ddd;padding:6px;">#</th><th style="border:1px solid #ddd;padding:6px;">รหัส</th><th style="border:1px solid #ddd;padding:6px;">รายการ</th><th style="border:1px solid #ddd;padding:6px;">ราคาซาก</th><th style="border:1px solid #ddd;padding:6px;">ราคาประมูล</th><th style="border:1px solid #ddd;padding:6px;">ราคาขาย</th></tr>' +
      itemsHtml +
      '</table>' +
      '<p style="margin-top:20px;">กรุณาตรวจสอบรายละเอียดฉบับเต็มและพิจารณาอนุมัติที่ลิงก์ด้านล่าง:</p>' +
      '<p><a href="' + approveUrl + '" style="background:#1a3c6e;color:#fff;padding:12px 24px;border-radius:6px;text-decoration:none;display:inline-block;">เปิดใบขายออกเพื่อพิจารณาอนุมัติ</a></p>' +
      '<p style="color:#888;font-size:12px;">ผู้บันทึก: ' + escapeHtml_(body.createdBy || '-') + '</p>' +
      '</div>';

    MailApp.sendEmail({
      to: body.approverEmail,
      subject: '[ขออนุมัติ] ใบขายออกทรัพย์สิน ' + runningNo + ' — ' + CONFIG.COMPANY_NAME,
      htmlBody: html
    });
    return { ok: true };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

// ส่งอีเมลแจ้งผลการพิจารณาให้ผู้ขอ (CreatedByEmail) ในรูปแบบเดียวกับแบบฟอร์มใบขายออกตัวเต็ม (เหมือน PDF ที่
// ขึ้น SharePoint/พิมพ์ในระบบ) แทนข้อความสั้นๆ เดิม — saleObj ต้องเป็นค่าล่าสุดหลังเขียนผลแล้ว (มี Items)
function sendSaleDecisionNotification_(saleObj, decision, comment, isAdminOverride) {
  try {
    if (!saleObj.CreatedByEmail) return;
    const statusThai = decision === STATUS.APPROVED ? (saleObj.Channel === 'ประมูล' ? 'รอประมูล' : 'รอขาย (รอ Admin ยืนยันขายแล้ว)') : 'ไม่อนุมัติ';
    const color = decision === STATUS.APPROVED ? '#1a7d3c' : '#c0392b';
    const banner = '<p style="font-size:16px;">ใบขายออกทรัพย์สินนี้ได้รับการพิจารณาแล้ว สถานะ: <b style="color:' + color + ';">' + statusThai + '</b></p>';
    const inlineImages = {};
    const html = buildSalePdfHtml_(saleObj, isAdminOverride, inlineImages).replace('<body>', '<body>' + banner);
    MailApp.sendEmail({
      to: saleObj.CreatedByEmail,
      subject: '[' + statusThai + '] ใบขายออกทรัพย์สิน ' + saleObj.RunningNo,
      htmlBody: html,
      inlineImages: inlineImages
    });
  } catch (err) {
    Logger.log('sendSaleDecisionNotification_ error: ' + err);
  }
}

function sendWriteOffApprovalEmail_(writeOffId, runningNo, body, items, token) {
  try {
    const approveUrl = CONFIG.FRONTEND_URL + '?view=approveWriteOff&id=' + encodeURIComponent(writeOffId) + '&token=' + encodeURIComponent(token);
    const itemsHtml = items.map((it, i) => (
      '<tr>' +
      '<td style="border:1px solid #ddd;padding:6px;text-align:center;">' + (i + 1) + '</td>' +
      '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(it.assetId) + '</td>' +
      '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(it.assetName) + '</td>' +
      '<td style="border:1px solid #ddd;padding:6px;text-align:right;">' + fmtMoneyServer_(it.scrapPrice) + '</td>' +
      '<td style="border:1px solid #ddd;padding:6px;">' + escapeHtml_(it.remark || '') + '</td>' +
      '</tr>'
    )).join('');

    const html =
      '<div style="font-family:Sarabun,Arial,sans-serif;max-width:640px;margin:auto;">' +
      '<h2 style="color:#1a3c6e;">' + CONFIG.COMPANY_NAME + '</h2>' +
      '<h3>ใบตัดชำรุดทรัพย์สิน เลขที่ ' + runningNo + '</h3>' +
      '<p><b>หน่วยงาน:</b> ' + escapeHtml_(body.fromDept) + '</p>' +
      '<p><b>สาเหตุชำรุด:</b> ' + escapeHtml_(body.reason || '-') + '</p>' +
      '<p><b>หมายเหตุ:</b> ' + escapeHtml_(body.remark || '-') + '</p>' +
      '<table style="border-collapse:collapse;width:100%;font-size:13px;">' +
      '<tr style="background:#f0f4f8;"><th style="border:1px solid #ddd;padding:6px;">#</th><th style="border:1px solid #ddd;padding:6px;">รหัส</th><th style="border:1px solid #ddd;padding:6px;">รายการ</th><th style="border:1px solid #ddd;padding:6px;">ราคาซาก</th><th style="border:1px solid #ddd;padding:6px;">หมายเหตุ</th></tr>' +
      itemsHtml +
      '</table>' +
      '<p style="margin-top:20px;">กรุณาตรวจสอบรายละเอียดฉบับเต็มและพิจารณาอนุมัติที่ลิงก์ด้านล่าง:</p>' +
      '<p><a href="' + approveUrl + '" style="background:#1a3c6e;color:#fff;padding:12px 24px;border-radius:6px;text-decoration:none;display:inline-block;">เปิดใบตัดชำรุดเพื่อพิจารณาอนุมัติ</a></p>' +
      '<p style="color:#888;font-size:12px;">ผู้บันทึก: ' + escapeHtml_(body.createdBy || '-') + '</p>' +
      '</div>';

    MailApp.sendEmail({
      to: body.approverEmail,
      subject: '[ขออนุมัติ] ใบตัดชำรุดทรัพย์สิน ' + runningNo + ' — ' + CONFIG.COMPANY_NAME,
      htmlBody: html
    });
    return { ok: true };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

// ส่งอีเมลแจ้งผลการพิจารณาให้ผู้ขอ (CreatedByEmail) ในรูปแบบเดียวกับแบบฟอร์มใบตัดชำรุดตัวเต็ม (เหมือน PDF
// ที่ขึ้น SharePoint/พิมพ์ในระบบ) แทนข้อความสั้นๆ เดิม — writeOffObj ต้องเป็นค่าล่าสุดหลังเขียนผลแล้ว (มี Items)
function sendWriteOffDecisionNotification_(writeOffObj, decision, comment, isAdminOverride) {
  try {
    if (!writeOffObj.CreatedByEmail) return;
    const statusThai = decision === STATUS.APPROVED ? 'อนุมัติ' : 'ไม่อนุมัติ';
    const color = decision === STATUS.APPROVED ? '#1a7d3c' : '#c0392b';
    const banner = '<p style="font-size:16px;">ใบตัดชำรุดทรัพย์สินนี้ได้รับการพิจารณาแล้ว สถานะ: <b style="color:' + color + ';">' + statusThai + '</b></p>';
    const inlineImages = {};
    const html = buildWriteOffPdfHtml_(writeOffObj, isAdminOverride, inlineImages).replace('<body>', '<body>' + banner);
    MailApp.sendEmail({
      to: writeOffObj.CreatedByEmail,
      subject: '[' + statusThai + '] ใบตัดชำรุดทรัพย์สิน ' + writeOffObj.RunningNo,
      inlineImages: inlineImages,
      htmlBody: html
    });
  } catch (err) {
    Logger.log('sendWriteOffDecisionNotification_ error: ' + err);
  }
}

// ============================================================
// SHAREPOINT EXPORT — บันทึก PDF ใบโอนย้าย/ขายออก/ตัดชำรุด ที่อนุมัติแล้วขึ้น SharePoint อัตโนมัติ
// ============================================================
// ต้องตั้งค่า Script Properties 3 ค่านี้ก่อนใช้งาน (Apps Script editor > Project Settings > Script Properties):
//   SHAREPOINT_TENANT_ID, SHAREPOINT_CLIENT_ID, SHAREPOINT_CLIENT_SECRET
// และต้องเปิด Advanced Service "Drive API" (Services > + > Drive API) เพื่อแปลง HTML เป็น PDF
// ถ้ายังไม่ได้ตั้งค่า ฟังก์ชันนี้จะข้ามไปเงียบๆ ไม่ทำให้การสร้าง/อนุมัติเอกสารล้มเหลว

function getSharePointCreds_() {
  const props = PropertiesService.getScriptProperties();
  const tenantId = props.getProperty('SHAREPOINT_TENANT_ID');
  const clientId = props.getProperty('SHAREPOINT_CLIENT_ID');
  const clientSecret = props.getProperty('SHAREPOINT_CLIENT_SECRET');
  if (!tenantId || !clientId || !clientSecret) return null;
  return { tenantId, clientId, clientSecret };
}

function getSharePointAccessToken_() {
  const creds = getSharePointCreds_();
  if (!creds) return null;

  const cache = CacheService.getScriptCache();
  const cached = cache.get('sp_access_token');
  if (cached) return cached;

  const tokenUrl = 'https://login.microsoftonline.com/' + creds.tenantId + '/oauth2/v2.0/token';
  const resp = UrlFetchApp.fetch(tokenUrl, {
    method: 'post',
    payload: {
      client_id: creds.clientId,
      client_secret: creds.clientSecret,
      scope: 'https://graph.microsoft.com/.default',
      grant_type: 'client_credentials'
    },
    muteHttpExceptions: true
  });
  const data = JSON.parse(resp.getContentText());
  if (!data.access_token) throw new Error('ขอ access token จาก Microsoft ไม่สำเร็จ: ' + resp.getContentText());
  cache.put('sp_access_token', data.access_token, Math.min((data.expires_in || 3600) - 60, 1500));
  return data.access_token;
}

// หา driveId ของ document library ปลายทางบน SharePoint (แคชไว้ใน Script Properties เพราะแทบไม่เปลี่ยน)
function getSharePointDriveId_(token) {
  const props = PropertiesService.getScriptProperties();
  const cached = props.getProperty('SHAREPOINT_DRIVE_ID');
  if (cached) return cached;

  const siteResp = UrlFetchApp.fetch(
    'https://graph.microsoft.com/v1.0/sites/' + CONFIG.SHAREPOINT_HOSTNAME + ':' + CONFIG.SHAREPOINT_SITE_PATH,
    { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true }
  );
  const siteData = JSON.parse(siteResp.getContentText());
  if (!siteData.id) throw new Error('ไม่พบไซต์ SharePoint (' + CONFIG.SHAREPOINT_SITE_PATH + '): ' + siteResp.getContentText());

  const drivesResp = UrlFetchApp.fetch(
    'https://graph.microsoft.com/v1.0/sites/' + siteData.id + '/drives',
    { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true }
  );
  const drivesData = JSON.parse(drivesResp.getContentText());
  const drive = (drivesData.value || []).find(d => d.name === 'Documents' || d.name === 'Shared Documents') || (drivesData.value || [])[0];
  if (!drive) throw new Error('ไม่พบ document library บนไซต์นี้: ' + drivesResp.getContentText());

  props.setProperty('SHAREPOINT_DRIVE_ID', drive.id);
  return drive.id;
}

// แปลง HTML เป็น PDF โดยอาศัย Google Drive แปลงไฟล์ให้ (ต้องเปิด Advanced Service "Drive API" ก่อน)
// รองรับทั้ง Drive API v2 (Files.insert/title) และ v3 (Files.create/name) เพราะ Apps Script
// ผูก Advanced Service เวอร์ชันไหนให้ก็ได้แล้วแต่ตอนเพิ่ม ไม่ควรอิงว่าเป็นเวอร์ชันใดเวอร์ชันหนึ่งตายตัว
function htmlToPdfBlob_(html, fileName) {
  const htmlBlob = Utilities.newBlob(html, MimeType.HTML, fileName + '.html');
  let file;
  if (Drive.Files.create) {
    // Drive API v3
    file = Drive.Files.create({ name: fileName, mimeType: MimeType.GOOGLE_DOCS }, htmlBlob);
  } else {
    // Drive API v2
    file = Drive.Files.insert({ title: fileName, mimeType: MimeType.GOOGLE_DOCS }, htmlBlob, { convert: true });
  }
  try {
    return DriveApp.getFileById(file.id).getAs(MimeType.PDF);
  } finally {
    DriveApp.getFileById(file.id).setTrashed(true); // ลบไฟล์ Google Doc ชั่วคราวทิ้ง เหลือแค่ PDF ที่อัปโหลดต่อ
  }
}

function uploadBlobToSharePoint_(blob, fileName, subfolder) {
  const token = getSharePointAccessToken_();
  if (!token) return { ok: false, error: 'ยังไม่ได้ตั้งค่า SharePoint (Script Properties)' };
  const driveId = getSharePointDriveId_(token);
  const path = CONFIG.SHAREPOINT_FOLDER + '/' + subfolder + '/' + fileName;
  const encodedPath = path.split('/').map(encodeURIComponent).join('/');
  const resp = UrlFetchApp.fetch(
    'https://graph.microsoft.com/v1.0/drives/' + driveId + '/root:/' + encodedPath + ':/content',
    {
      method: 'put',
      contentType: blob.getContentType(),
      payload: blob.getBytes(),
      headers: { Authorization: 'Bearer ' + token },
      muteHttpExceptions: true
    }
  );
  if (resp.getResponseCode() >= 300) return { ok: false, error: 'อัปโหลด SharePoint ไม่สำเร็จ: ' + resp.getContentText() };
  return { ok: true };
}

function fmtDateServer_(d) {
  if (!d) return '-';
  const dt = new Date(d);
  if (isNaN(dt)) return String(d);
  const buddhistYear = dt.getFullYear() + 543;
  return ('0' + dt.getDate()).slice(-2) + '/' + ('0' + (dt.getMonth() + 1)).slice(-2) + '/' + buddhistYear;
}

// สไตล์นี้ตั้งใจให้ตรงกับ .doc/.doc-table/.doc-sign ฯลฯ ในหน้าพิมพ์ของ index.html (buildDocHtml/buildSaleDocHtml/
// buildWriteOffDocHtml) เพื่อให้ PDF ที่อัปโหลดขึ้น SharePoint หน้าตาเหมือนกับที่ผู้ใช้เห็นตอนกด "พิมพ์" ในแอปเป๊ะๆ
// ใช้ค่าสีจริงแทนตัวแปร CSS (--navy ฯลฯ) เพราะตัวแปลง HTML→PDF ของ Drive ไม่รองรับ CSS custom properties
function pdfDocStyle_() {
  return '<style>' +
    'body{font-family:"Sarabun","Angsana New",sans-serif;font-size:14px;line-height:1.6;color:#222;padding:28px 34px;}' +
    '.doc-header{text-align:center;font-weight:700;font-size:18px;margin-bottom:2px;}' +
    '.doc-title{text-align:center;font-weight:700;font-size:17px;margin:10px 0 16px;text-decoration:underline;}' +
    '.doc-meta{text-align:right;font-size:13px;margin-bottom:10px;}' +
    '.doc-field{margin:4px 0;font-size:13.5px;}' +
    '.doc-field b{display:inline-block;min-width:70px;}' +
    'table.doc-table{width:100%;border-collapse:collapse;margin-top:14px;font-size:12.5px;table-layout:fixed;}' +
    'table.doc-table th{border:1px solid #dde3ec;padding:8px;background:#eaf0f8;color:#1a3c6e;font-weight:600;text-align:center;}' +
    'table.doc-table td{border:1px solid #dde3ec;padding:8px;text-align:center;vertical-align:middle;word-wrap:break-word;overflow-wrap:break-word;}' +
    'table.doc-table td.left{text-align:left;}' +
    'table.doc-table td.money{text-align:right;}' +
    '.doc-img-gallery{text-align:center;}' +
    '.doc-img-gallery img{width:26px;height:26px;object-fit:cover;border-radius:3px;border:1px solid #ddd;margin:1px;}' +
    '.doc-note{font-size:11.5px;color:#555;margin-top:16px;border-top:1px dashed #ccc;padding-top:10px;}' +
    '.badge{display:inline-block;padding:3px 10px;border-radius:20px;font-size:11px;font-weight:600;}' +
    '</style>';
}

// เมื่อมี inlineImages (object เปล่าที่ผู้เรียกเตรียมไว้ก่อน) ให้ดึง "รูปย่อ" จาก Drive มาฝัง (cid:) ในอีเมลแทนการ
// ลิงก์ตรงไปที่ https://drive.google.com/thumbnail?id=... — เพราะพบว่า Gmail/mail client หลายตัวไม่สามารถโหลด
// รูปจาก thumbnail endpoint นี้ได้เวลาฝังในอีเมล (ขึ้นไอคอนรูปเสีย) ทั้งที่เปิดดูได้ปกติในหน้าเว็บแอป
//
// สำคัญ: ต้องดึงผ่าน UrlFetchApp.fetch() ไปที่ URL รูปย่อ (sz=w120 เล็กพอสำหรับช่องตาราง 26x26px ในเอกสาร) ไม่ใช่
// DriveApp.getFileById().getBlob() — getBlob() คืนไฟล์ต้นฉบับเต็มความละเอียด (อาจหลาย MB จากรูปถ่ายมือถือ) ทำให้
// Outlook/mail client แสดงเป็นไฟล์แนบขนาดใหญ่โหลดไม่ขึ้นแทนที่จะ render แบบ inline ปกติ (พบจากการทดสอบจริง)
// ถ้าดึงไม่สำเร็จ (ไม่พบไฟล์/ไม่มีสิทธิ์) ให้ fallback กลับไปเป็นลิงก์ตรงเหมือนเดิมสำหรับรูปนั้น ไม่ทำให้ทั้งอีเมลพัง
// ขนาดรูปใส่เป็น inline style ตรงๆ บน <img> เสมอ (ไม่พึ่ง CSS class .doc-img-gallery img ใน <style> อย่างเดียว)
// เพราะ mail client หลายตัว (โดยเฉพาะ Outlook) strip/ไม่รองรับ CSS แบบ class ใน HTML email ทำให้รูปที่ตั้งใจ
// ให้เป็น thumbnail เล็กๆ กลับโชว์เต็มขนาดจริงในอีเมลที่ส่งออกจริง ทั้งที่ตัว PDF (แปลงผ่าน Google Docs ซึ่ง
// รองรับ CSS class ปกติ) ดูถูกต้องปกติ — ไม่ใช่บั๊กที่ PDF แต่เป็นบั๊กเฉพาะตอนส่งเป็นอีเมล
const PDF_IMG_INLINE_STYLE = 'width:26px;height:26px;object-fit:cover;border-radius:3px;border:1px solid #ddd;margin:1px;';
function pdfImgGallery_(images, inlineImages) {
  const list = (images || []).filter(Boolean);
  if (!list.length) return '-';
  return '<div class="doc-img-gallery">' + list.map(u => {
    if (inlineImages) {
      const fileId = extractDriveFileId_(u);
      if (fileId) {
        try {
          const thumbUrl = 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w120';
          const resp = UrlFetchApp.fetch(thumbUrl, { muteHttpExceptions: true });
          if (resp.getResponseCode() === 200) {
            const blob = resp.getBlob();
            const cid = 'docimg' + Object.keys(inlineImages).length;
            inlineImages[cid] = blob;
            return '<img src="cid:' + cid + '" style="' + PDF_IMG_INLINE_STYLE + '">';
          }
        } catch (err) {
          // ดึงรูปย่อไม่สำเร็จ — fallback เป็นลิงก์ตรงสำหรับรูปนี้
        }
      }
    }
    return '<img src="' + escapeHtml_(u) + '" style="' + PDF_IMG_INLINE_STYLE + '">';
  }).join('') + '</div>';
}

function extractDriveFileId_(url) {
  const s = String(url || '');
  let m = s.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (m) return m[1];
  m = s.match(/\/d\/([a-zA-Z0-9_-]+)/);
  return m ? m[1] : null;
}

function pdfStatusBadge_(status, isSale, approvedLabelOverride) {
  const approvedLabel = approvedLabelOverride || (isSale ? 'ขายแล้ว' : 'อนุมัติแล้ว');
  const labels = { Draft: 'ฉบับร่าง', PendingApproval: 'รออนุมัติ', Approved: approvedLabel, Rejected: 'ไม่อนุมัติ', Voided: 'ยกเลิกแล้ว' };
  const colors = { Draft: ['#e2e3e5', '#555'], PendingApproval: ['#fff3cd', '#b8860b'], Approved: ['#d4edda', '#1a7d3c'], Rejected: ['#f8d7da', '#c0392b'], Voided: ['#e2e3e5', '#555'] };
  const c = colors[status] || colors.Draft;
  return '<span class="badge" style="background:' + c[0] + ';color:' + c[1] + ';">' + escapeHtml_(labels[status] || status) + '</span>';
}

// ใช้ตารางไม่มีเส้นขอบแทน .doc-sign แบบ flexbox เดิม เพราะ Google Docs (ตัวแปลง HTML เป็น PDF)
// ไม่รองรับ display:flex ดีนัก ทำให้เส้นขีดกับชื่อ/วันที่ใต้เส้นจัดกึ่งกลางไม่ตรงกัน — ตารางแปลงได้เสถียรกว่ามาก
function pdfSignBlock_(leftLabel, leftName, rightLabel, rightName) {
  const cell = (label, name) =>
    '<td style="width:45%;text-align:center;border:none;padding:0;">' +
    '__________________<br>' +
    '(' + escapeHtml_(label) + ') ' + escapeHtml_(name || '') + '<br>' +
    'วันที่ ..........................' +
    '</td>';
  return '<table style="width:100%;border:none;margin-top:30px;font-size:13px;"><tr>' +
    cell(leftLabel, leftName) +
    '<td style="width:10%;border:none;"></td>' +
    cell(rightLabel, rightName) +
    '</tr></table>';
}

function pdfApprovalFooter_(obj, isSale, approvedLabelOverride, isAdminOverride) {
  if (obj.Status === 'Draft') return '';
  let html = '<div style="margin-top:20px;padding-top:14px;border-top:1px solid #ddd;font-size:12.5px;">' +
    '<b>สถานะการอนุมัติ:</b> ' + pdfStatusBadge_(obj.Status, isSale, approvedLabelOverride) + '&nbsp; ';
  if (isAdminOverride) html += 'โดย Admin (ดำเนินการแทนผู้อนุมัติ)';
  else if (obj.ApproverName || obj.ApproverEmail) html += 'โดย ' + escapeHtml_(obj.ApproverName || obj.ApproverEmail);
  if (obj.ApprovedAt) html += ' เมื่อ ' + fmtDateServer_(obj.ApprovedAt);
  if (obj.ApproverComment) html += '<br><b>ความเห็น:</b> ' + escapeHtml_(obj.ApproverComment);
  html += '</div>';
  return html;
}

// เหมือน pdfApprovalFooter_ แต่สำหรับใบโอนย้ายที่ต้องอนุมัติ 2 ฝ่าย (มี ToApproverName/ToApproverEmail) —
// แสดงผลการพิจารณาของทั้งฝ่ายโอนและฝ่ายรับโอนแยกกัน เอกสารเก่าที่ไม่มีฝ่ายรับโอน (ToApprover* ว่าง) ยัง
// แสดงแบบอนุมัติฝ่ายเดียวเหมือนเดิมผ่าน pdfApprovalFooter_
function pdfTransferApprovalFooter_(t, isAdminOverride) {
  if (t.Status === 'Draft') return '';
  const hasDualApproval = !!(t.ToApproverName || t.ToApproverEmail);
  if (!hasDualApproval) return pdfApprovalFooter_(t, false, null, isAdminOverride);

  let html = '<div style="margin-top:20px;padding-top:14px;border-top:1px solid #ddd;font-size:12.5px;">' +
    '<b>สถานะการอนุมัติ:</b> ' + pdfStatusBadge_(t.Status, false);
  if (isAdminOverride) {
    html += '&nbsp; โดย Admin (ดำเนินการแทนผู้อนุมัติ)';
    if (t.ApprovedAt) html += ' เมื่อ ' + fmtDateServer_(t.ApprovedAt);
  } else {
    const decisionLabel = d => d === 'Approved' ? 'อนุมัติ' : (d === 'Rejected' ? 'ไม่อนุมัติ' : 'รอการพิจารณา');
    html += '<div style="margin-top:8px;"><b>ฝ่ายโอน:</b> ' + escapeHtml_(t.ApproverName || t.ApproverEmail || '-') +
      ' — ' + decisionLabel(t.FromDecision) + (t.FromDecidedAt ? ' เมื่อ ' + fmtDateServer_(t.FromDecidedAt) : '') + '</div>' +
      '<div style="margin-top:4px;"><b>ฝ่ายรับโอน:</b> ' + escapeHtml_(t.ToApproverName || t.ToApproverEmail || '-') +
      ' — ' + decisionLabel(t.ToDecision) + (t.ToDecidedAt ? ' เมื่อ ' + fmtDateServer_(t.ToDecidedAt) : '') + '</div>';
    if (t.ApproverComment) html += '<br><b>ความเห็นฝ่ายโอน:</b> ' + escapeHtml_(t.ApproverComment);
    if (t.ToApproverComment) html += '<br><b>ความเห็นฝ่ายรับโอน:</b> ' + escapeHtml_(t.ToApproverComment);
  }
  html += '</div>';
  return html;
}

function buildTransferPdfHtml_(t, isAdminOverride, inlineImages) {
  const rows = (t.Items || []).map((it, i) =>
    '<tr><td>' + (i + 1) + '</td><td>' + pdfImgGallery_(it.Images, inlineImages) + '</td><td>' + escapeHtml_(it.AssetID) + '</td><td class="left">' + escapeHtml_(it.AssetName) +
    '</td><td>' + escapeHtml_(it.FromDeptName) + '<br><span style="font-size:11px;color:#666;">' + escapeHtml_(it.FromSignName) + '</span></td>' +
    '<td>' + escapeHtml_(it.ToDeptName) + '<br><span style="font-size:11px;color:#666;">' + escapeHtml_(it.ToSignName) + '</span></td>' +
    '<td>' + escapeHtml_(it.Remark) + '</td></tr>'
  ).join('');
  const firstItem = (t.Items && t.Items[0]) || {};
  return '<html><head><meta charset="UTF-8">' + pdfDocStyle_() + '</head><body>' +
    '<div class="doc-header">' + escapeHtml_(CONFIG.COMPANY_NAME) + '</div>' +
    '<div class="doc-title">ใบโอนย้ายทรัพย์สิน</div>' +
    '<div class="doc-meta"><b>เลขที่</b> ' + escapeHtml_(t.RunningNo) + ' &nbsp;&nbsp;&nbsp; <b>วันที่</b> ' + fmtDateServer_(t.CreatedAt) + '</div>' +
    '<div class="doc-field"><b>เรียน</b> ผช.ผู้จัดการส่วนบัญชีและการเงิน ทราบ</div>' +
    '<div class="doc-field"><b>เรื่อง</b> ' + (t.Subject === 'อื่นๆ' ? 'อื่นๆ (' + escapeHtml_(t.SubjectOther) + ')' : 'โอนย้าย') + '</div>' +
    '<div class="doc-field"><b>เพื่อ</b> ' + escapeHtml_(t.Purpose || '-') + '</div>' +
    '<div class="doc-field">ดังมีรายละเอียดดังนี้ &nbsp; <b>จาก</b> ' + escapeHtml_(t.FromDept) + ' &nbsp; <b>ไปยัง</b> ' + escapeHtml_(t.ToDept) + '</div>' +
    '<table class="doc-table"><tr><th style="width:5%;">ลำดับ</th><th style="width:15%;">รูปภาพ</th><th style="width:10%;">รหัส</th><th style="width:25%;">รายการ</th>' +
    '<th style="width:15%;">ผู้โอน<br>หน่วยงาน/ผู้ลงชื่อ</th><th style="width:15%;">ผู้รับโอน<br>หน่วยงาน/ผู้ลงชื่อ</th><th style="width:15%;">หมายเหตุ</th></tr>' + rows + '</table>' +
    '<div class="doc-note">หมายเหตุ : กรุณากำหนดเลขที่ running number ดังนี้ xxx/001/yy<br>' +
    'xxx หมายถึง หน่วยงาน (ดูรหัสได้ที่เมนู "ตั้งค่ารหัสหน่วยงาน") &nbsp; 001 หมายถึง ลำดับเลขที่เอกสาร &nbsp; yy หมายถึง ปี พ.ศ. 2 หลัก</div>' +
    pdfSignBlock_('ผู้โอน', firstItem.FromSignName, 'ผู้รับโอน', firstItem.ToSignName) +
    '<div style="margin-top:26px;font-size:13px;"><b>รับทราบโดย</b><br>' +
    '1. ผจก.ฝ่าย/ผจก.ส่วน (โอน) &nbsp;&nbsp; วันที่ <span style="white-space:nowrap;">..........................</span><br>' +
    '2. ผจก.ฝ่าย/ผจก.ส่วน (รับโอน) &nbsp;&nbsp; วันที่ <span style="white-space:nowrap;">..........................</span></div>' +
    pdfTransferApprovalFooter_(t, isAdminOverride) +
    '</body></html>';
}

function saleApprovedLabel_(s) {
  if (s.Channel === 'ประมูล') return 'รอประมูล';
  return s.SaleConfirmedAt ? 'ขายแล้ว' : 'รอขาย';
}

function buildSalePdfHtml_(s, isAdminOverride, inlineImages) {
  const rows = (s.Items || []).map((it, i) =>
    '<tr><td>' + (i + 1) + '</td><td>' + pdfImgGallery_(it.Images, inlineImages) + '</td><td>' + escapeHtml_(it.AssetID) + '</td><td class="left">' + escapeHtml_(it.AssetName) +
    '</td><td class="money">' + fmtMoneyServer_(it.ScrapPrice) + '</td><td class="money">' + fmtMoneyServer_(it.AuctionPrice) +
    '</td><td class="money">' + fmtMoneyServer_(it.SalePrice) + '</td><td>' + escapeHtml_(it.Remark) + '</td></tr>'
  ).join('');
  const total = (s.Items || []).reduce((sum, it) => sum + (parseFloat(it.SalePrice) || 0), 0);
  return '<html><head><meta charset="UTF-8">' + pdfDocStyle_() + '</head><body>' +
    '<div class="doc-header">' + escapeHtml_(CONFIG.COMPANY_NAME) + '</div>' +
    '<div class="doc-title">ใบขายออกทรัพย์สิน</div>' +
    '<div class="doc-meta"><b>เลขที่</b> ' + escapeHtml_(s.RunningNo) + ' &nbsp;&nbsp;&nbsp; <b>วันที่</b> ' + fmtDateServer_(s.CreatedAt) + '</div>' +
    '<div class="doc-field"><b>หน่วยงาน</b> ' + escapeHtml_(s.FromDept) + '</div>' +
    '<div class="doc-field"><b>ช่องทางจำหน่าย</b> ' + (s.Channel === 'ประมูล' ? 'ประมูล' : 'ขาย') + '</div>' +
    '<div class="doc-field"><b>ผู้ซื้อ/ผู้ประมูลได้</b> ' + escapeHtml_(s.Buyer || '-') + '</div>' +
    '<div class="doc-field"><b>หมายเหตุ</b> ' + escapeHtml_(s.Remark || '-') + '</div>' +
    '<table class="doc-table"><tr><th style="width:5%;">ลำดับ</th><th style="width:15%;">รูปภาพ</th><th style="width:10%;">รหัส</th><th style="width:21%;">รายการ</th>' +
    '<th style="width:12%;">ราคาซาก</th><th style="width:12%;">ราคาประมูล</th><th style="width:12%;">ราคาขาย</th><th style="width:13%;">หมายเหตุ</th></tr>' + rows +
    '<tr><td colspan="6" style="text-align:right;font-weight:600;">รวมราคาขาย</td><td style="font-weight:700;">' + fmtMoneyServer_(total) + '</td><td></td></tr></table>' +
    pdfSignBlock_('ผู้บันทึก', s.CreatedBy, 'ผู้อนุมัติ', s.ApproverName) +
    pdfApprovalFooter_(s, true, saleApprovedLabel_(s), isAdminOverride) +
    '</body></html>';
}

function buildWriteOffPdfHtml_(w, isAdminOverride, inlineImages) {
  const rows = (w.Items || []).map((it, i) =>
    '<tr><td>' + (i + 1) + '</td><td>' + pdfImgGallery_(it.Images, inlineImages) + '</td><td>' + escapeHtml_(it.AssetID) + '</td><td class="left">' + escapeHtml_(it.AssetName) +
    '</td><td class="money">' + fmtMoneyServer_(it.ScrapPrice) + '</td><td>' + escapeHtml_(it.Remark) + '</td></tr>'
  ).join('');
  const total = (w.Items || []).reduce((sum, it) => sum + (parseFloat(it.ScrapPrice) || 0), 0);
  return '<html><head><meta charset="UTF-8">' + pdfDocStyle_() + '</head><body>' +
    '<div class="doc-header">' + escapeHtml_(CONFIG.COMPANY_NAME) + '</div>' +
    '<div class="doc-title">ใบตัดชำรุดทรัพย์สิน</div>' +
    '<div class="doc-meta"><b>เลขที่</b> ' + escapeHtml_(w.RunningNo) + ' &nbsp;&nbsp;&nbsp; <b>วันที่</b> ' + fmtDateServer_(w.CreatedAt) + '</div>' +
    '<div class="doc-field"><b>หน่วยงาน</b> ' + escapeHtml_(w.FromDept) + '</div>' +
    '<div class="doc-field"><b>สาเหตุชำรุด</b> ' + escapeHtml_(w.Reason || '-') + '</div>' +
    '<div class="doc-field"><b>หมายเหตุ</b> ' + escapeHtml_(w.Remark || '-') + '</div>' +
    '<table class="doc-table"><tr><th style="width:6%;">ลำดับ</th><th style="width:16%;">รูปภาพ</th><th style="width:12%;">รหัส</th><th style="width:30%;">รายการ</th>' +
    '<th style="width:16%;">ราคาซาก</th><th style="width:20%;">หมายเหตุ</th></tr>' + rows +
    '<tr><td colspan="4" style="text-align:right;font-weight:600;">รวมราคาซาก</td><td style="font-weight:700;">' + fmtMoneyServer_(total) + '</td><td></td></tr></table>' +
    pdfSignBlock_('ผู้บันทึก', w.CreatedBy, 'ผู้อนุมัติ', w.ApproverName) +
    pdfApprovalFooter_(w, false, null, isAdminOverride) +
    '</body></html>';
}

// เรียกจาก createTransfer_/createSale_/createWriteOff_ (กรณีอนุมัติอัตโนมัติ) และ decideTransfer_/decideSale_/decideWriteOff_
// (กรณีอนุมัติผ่านลิงก์อีเมล) เพื่อบันทึก PDF ของเอกสารที่อนุมัติเสร็จสมบูรณ์แล้วขึ้น SharePoint
// ห่อด้วย try/catch เสมอ — ถ้า SharePoint ล่มหรือยังไม่ได้ตั้งค่า ต้องไม่ทำให้การสร้าง/อนุมัติเอกสารหลักล้มเหลว
function exportDocToSharePointSafe_(kind, fullObj) {
  try {
    if (!getSharePointCreds_()) return; // ยังไม่ได้ตั้งค่า ข้ามไปเงียบๆ
    let html, subfolder, titlePrefix;
    if (kind === 'transfer') { html = buildTransferPdfHtml_(fullObj); subfolder = 'โอนย้าย'; titlePrefix = 'ใบโอนย้าย'; }
    else if (kind === 'sale') { html = buildSalePdfHtml_(fullObj); subfolder = 'ขายออก'; titlePrefix = 'ใบขายออก'; }
    else if (kind === 'writeoff') { html = buildWriteOffPdfHtml_(fullObj); subfolder = 'ตัดชำรุด'; titlePrefix = 'ใบตัดชำรุด'; }
    else return;

    const safeRunningNo = String(fullObj.RunningNo || '').replace(/\//g, '-');
    const fileName = titlePrefix + '_' + safeRunningNo + '.pdf';
    const pdfBlob = htmlToPdfBlob_(html, titlePrefix + '_' + safeRunningNo);
    const result = uploadBlobToSharePoint_(pdfBlob, fileName, subfolder);
    if (!result.ok) {
      logActivity_('', 'SHAREPOINT_EXPORT_FAILED', 'system', (fullObj.RunningNo || '') + ': ' + result.error);
    }
  } catch (err) {
    logActivity_('', 'SHAREPOINT_EXPORT_FAILED', 'system', (fullObj && fullObj.RunningNo || '') + ': ' + String(err));
  }
}

// ============================================================
// LOG
// ============================================================
function logActivity_(transferId, action, by, detail) {
  const sh = getSS_().getSheetByName(SHEETS.LOG);
  sh.appendRow([new Date(), transferId, action, by, detail]);
}

// Admin ดูประวัติการใช้งาน (ActivityLog) — ค้นหา/กรองช่วงวันที่ได้ เรียงล่าสุดก่อน จำกัดผลลัพธ์ 300 แถวล่าสุด
// เพื่อไม่ให้ตอบช้าถ้า log สะสมเยอะ (ยังบอก total ที่ตรงกับตัวกรองไว้ให้ด้วย เผื่ออยากรู้ว่ามีเกิน 300 รายการไหม)
function adminGetActivityLog_(body) {
  if (!checkAdminPassword_(body.password)) return { ok: false, error: 'รหัสผ่าน Admin ไม่ถูกต้อง' };
  const sh = getSS_().getSheetByName(SHEETS.LOG);
  const values = sh.getDataRange().getValues();
  const headers = values.shift();
  const idx = indexMap_(headers);
  let rows = values.map(r => rowToObj_(r, idx));

  const q = String(body.q || '').trim().toLowerCase();
  if (q) {
    rows = rows.filter(r =>
      String(r.By || '').toLowerCase().indexOf(q) !== -1 ||
      String(r.Action || '').toLowerCase().indexOf(q) !== -1 ||
      String(r.Detail || '').toLowerCase().indexOf(q) !== -1 ||
      String(r.TransferID || '').toLowerCase().indexOf(q) !== -1
    );
  }
  if (body.from) { const from = new Date(body.from); rows = rows.filter(r => new Date(r.Timestamp) >= from); }
  if (body.to) { const to = new Date(body.to + 'T23:59:59'); rows = rows.filter(r => new Date(r.Timestamp) <= to); }

  rows.sort((a, b) => new Date(b.Timestamp) - new Date(a.Timestamp));
  const total = rows.length;
  return { ok: true, data: { rows: rows.slice(0, 300), total } };
}

// ============================================================
// UTIL
// ============================================================
// กันชนกันตอนมีคนใช้งานพร้อมกันหลายคน (เช่น ออกเลขที่เอกสารซ้ำ) — ล็อกให้ทำงานทีละคนเฉพาะช่วงวิกฤต
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function indexMap_(headers) {
  const idx = {};
  headers.forEach((h, i) => { idx[h] = i; });
  return idx;
}

function rowToObj_(row, idx) {
  const obj = {};
  Object.keys(idx).forEach(key => {
    let v = row[idx[key]];
    if (v instanceof Date) v = v.toISOString();
    obj[key] = v;
  });
  return obj;
}

// รายการทรัพย์สินแต่ละรายการแนบรูปได้สูงสุด 5 รูป เก็บใน 1 คอลัมน์ ImageURL คั่นด้วยจุลภาค
const ITEM_IMAGE_LIMIT = 5;
function imagesToCell_(images) {
  return (images || []).filter(Boolean).slice(0, ITEM_IMAGE_LIMIT).join(',');
}
function cellToImages_(cell) {
  return String(cell || '').split(',').map(s => s.trim()).filter(Boolean);
}

function escapeHtml_(str) {
  return String(str || '').replace(/[&<>"']/g, function (m) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[m];
  });
}

function fmtMoneyServer_(n) {
  n = parseFloat(n) || 0;
  return n.toLocaleString('th-TH', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}
