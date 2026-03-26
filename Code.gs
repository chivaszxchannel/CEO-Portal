// ==========================================
// CEO Super Portal V10.0 (เพิ่มยอดคืนเครื่อง & ระบบฝั่งซ่อมขาย)
// ==========================================

const REPAIR_SHEET_ID = '1HcGGgQw7unsMIoVdzXMFG7rlqrchXJAH5ToVJHE4d_Y'; 
const FOOD_SHEET_ID = '1xZ5RDl8BlXZ-U9LB0U4E9LBR5JKne3lbD4gkk7_ZFRQ'; 

const ADMIN_PIN = '8888'; 

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
      .setTitle('CEO Portal - อ๊อดอิเล็คทรอนิคส์ & อาหารป่า')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getAdminData(pin) {
  if (pin !== ADMIN_PIN) return { status: 'error', message: '❌ รหัสผ่านไม่ถูกต้อง!' };
  try {
    return { 
      status: 'success', 
      data: { 
        repair: getRepairStats(), 
        sale: getSaleStats(), // 🌟 เพิ่มการดึงข้อมูลฝั่งงานขาย
        foodIncome: getFoodIncome(),
        foodExpense: getFoodExpense() 
      }
    };
  } catch (e) { return { status: 'error', message: 'ข้อผิดพลาด: ' + e.message }; }
}

// --- 1. ดึงข้อมูล ฝั่งร้านซ่อม ---
function getRepairStats() {
  try {
    const ss = SpreadsheetApp.openById(REPAIR_SHEET_ID);
    const sheet = ss.getSheetByName('Data_Repair');
    if (!sheet) return [];
    const data = sheet.getDataRange().getValues();
    
    let cleanData = []; const today = new Date();
    for (let i = 1; i < data.length; i++) {
      let r = data[i];
      if (!r[0]) continue; 
      
      const dateObj = r[1] ? new Date(r[1]) : null;
      let monthYear = "ไม่ระบุเดือน"; 
      let daysPending = 0;
      let validDateStr = ""; 
      
      if (dateObj && !isNaN(dateObj)) {
        monthYear = dateObj.getFullYear() + "-" + ("0" + (dateObj.getMonth() + 1)).slice(-2);
        daysPending = Math.floor(Math.abs(today - dateObj) / (1000 * 60 * 60 * 24));
        validDateStr = Utilities.formatDate(dateObj, "GMT+7", "yyyy-MM-dd"); 
      }
      
      cleanData.push({
        id: r[0], 
        date: validDateStr, 
        month: monthYear,
        price: parseFloat(r[4].toString().replace(/[฿,]/g, "")) || 0,
        techs: r[5].toString().split(',').map(t => t.replace(/[^\u0E00-\u0E7F\w\s]/g, '').trim()).filter(t => t !== ""),
        branch: r[6].toString() || "ไม่ระบุสาขา", 
        status: r[7].toString(),
        model: r[2].toString(), 
        phone: r[3].toString(), 
        days: daysPending,
        isClaim: (r[9] && r[9].toString().includes("งานเคลมจากบิล")) ? true : false
      });
    }
    return cleanData;
  } catch(e) { return []; }
}

// --- 🌟 2. ดึงข้อมูล ฝั่งงานซ่อมขาย (อัปเดตให้ส่งวันที่ขายมาวาดกราฟเส้น) 🌟 ---
function getSaleStats() {
  try {
    const ss = SpreadsheetApp.openById(REPAIR_SHEET_ID);
    const sheet = ss.getSheetByName('Data_Sale'); 
    if (!sheet) return [];
    const data = sheet.getDataRange().getValues();
    
    let cleanData = [];
    for (let i = 1; i < data.length; i++) {
      let r = data[i];
      if (!r[0]) continue; 
      
      const addDateObj = r[1] ? new Date(r[1]) : null;
      const soldDateObj = r[7] ? new Date(r[7]) : null;
      let addMonthYear = "ไม่ระบุ";
      let soldMonthYear = "ไม่ระบุ";
      let validSoldDateStr = ""; // 🌟 เก็บวันที่เพื่อวาดกราฟรายวัน/สัปดาห์
      
      if (addDateObj && !isNaN(addDateObj)) addMonthYear = addDateObj.getFullYear() + "-" + ("0" + (addDateObj.getMonth() + 1)).slice(-2);
      if (soldDateObj && !isNaN(soldDateObj)) {
        soldMonthYear = soldDateObj.getFullYear() + "-" + ("0" + (soldDateObj.getMonth() + 1)).slice(-2);
        validSoldDateStr = Utilities.formatDate(soldDateObj, "GMT+7", "yyyy-MM-dd");
      }
      
      cleanData.push({
        id: r[0], 
        addMonth: addMonthYear,
        soldMonth: soldMonthYear,
        soldDate: validSoldDateStr, // 🌟 ส่งให้หน้าเว็บ
        askingPrice: parseFloat(r[3]) || 0,
        actualPrice: parseFloat(r[12]) || parseFloat(r[3]) || 0,
        techs: r[4] ? r[4].toString().split(',').map(t => t.replace(/[^\u0E00-\u0E7F\w\s]/g, '').trim()).filter(t => t !== "") : [],
        branch: r[5].toString() || "ไม่ระบุ", 
        status: r[6].toString(),
        model: r[2].toString()
      });
    }
    return cleanData;
  } catch(e) { return []; }
}

// --- 3. ดึงข้อมูล รายรับร้านอาหารป่า ---
function getFoodIncome() {
  try {
    const ss = SpreadsheetApp.openById(FOOD_SHEET_ID);
    const sheet = ss.getSheetByName('บัญชีร้าน'); 
    if(!sheet) return [];
    const data = sheet.getDataRange().getValues();
    
    let cleanData = [];
    for (let i = 2; i < data.length; i++) {
      let r = data[i];
      if (!r[0]) continue; 
      
      const dateObj = new Date(r[0]);
      let monthYear = "ไม่ระบุเดือน";
      if (!isNaN(dateObj)) monthYear = dateObj.getFullYear() + "-" + ("0" + (dateObj.getMonth() + 1)).slice(-2);
      
      const staff = r[7] ? r[7].toString().trim() : "ไม่ระบุ";
      const payType = r[8] ? r[8].toString().trim() : "เงินสด"; 
      
      let validDateStr = !isNaN(dateObj) ? Utilities.formatDate(dateObj, "GMT+7", "yyyy-MM-dd") : r[0].toString();
      let foodPrice = parseFloat(r[3]) || 0;
      let drinkPrice = parseFloat(r[6]) || 0;

      if (foodPrice > 0 || (r[1] && r[1] !== "-")) { 
        let itemName = (r[1] && r[1] !== "-") ? r[1].toString().trim() : "ไม่ระบุชื่อ(มีแต่ราคา)";
        cleanData.push({ dateStr: validDateStr, month: monthYear, item: itemName, qty: parseFloat(String(r[2]).replace(/[^0-9.]/g, '')) || 0, price: foodPrice, staff: staff, payType: payType, type: 'อาหาร' });
      }
      
      if (drinkPrice > 0 || (r[4] && r[4] !== "-")) { 
        let itemName = (r[4] && r[4] !== "-") ? r[4].toString().trim() : "ไม่ระบุชื่อ(มีแต่ราคา)";
        cleanData.push({ dateStr: validDateStr, month: monthYear, item: itemName, qty: parseFloat(String(r[5]).replace(/[^0-9.]/g, '')) || 0, price: drinkPrice, staff: staff, payType: payType, type: 'เครื่องดื่ม' });
      }
    }
    return cleanData;
  } catch(e) { return []; }
}

// --- 4. ดึงข้อมูล รายจ่ายร้านอาหารป่า ---
function getFoodExpense() {
  try {
    const ss = SpreadsheetApp.openById(FOOD_SHEET_ID);
    const sheet = ss.getSheetByName('ชีต1'); 
    if(!sheet) return [];
    const data = sheet.getDataRange().getValues();
    
    let cleanData = [];
    for (let i = 2; i < data.length; i++) {
      let r = data[i];
      if (!r[0]) continue; 
      
      const dateObj = new Date(r[0]);
      let monthYear = "ไม่ระบุเดือน";
      let validDateStr = r[0].toString();
      if (!isNaN(dateObj)) {
        monthYear = dateObj.getFullYear() + "-" + ("0" + (dateObj.getMonth() + 1)).slice(-2);
        validDateStr = Utilities.formatDate(dateObj, "GMT+7", "yyyy-MM-dd");
      }
      
      let expPrice = parseFloat(r[3]) || 0; 
      if (expPrice > 0) { 
        cleanData.push({ dateStr: validDateStr, month: monthYear, item: r[1] ? r[1].toString().trim() : "ไม่ระบุ", price: expPrice });
      }
    }
    return cleanData;
  } catch(e) { return []; }
}
