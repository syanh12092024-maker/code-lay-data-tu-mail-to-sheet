// ============================================================
// 📧 GetYourGuide Booking Email → Google Sheet
// Tự động trích xuất thông tin booking từ email GetYourGuide
// và nhập vào Google Sheet
// ============================================================

// ==================== CẤU HÌNH ====================
const CONFIG = {
  // Label để đánh dấu email đã xử lý
  PROCESSED_LABEL: "GYG-Processed",
  
  // Tên sheet chứa dữ liệu
  SHEET_NAME: "Bookings",
  
  // Số email tối đa xử lý mỗi lần chạy
  MAX_EMAILS_PER_RUN: 50,
  
  // Tiêu đề các cột
  HEADERS: [
    "Ngày đi",
    "Tên tour", 
    "Tên khách",
    "SĐT",
    "Email",
    "Điểm đón",
    "Giá",
    "Reference",
    "Số khách",
    "Ngày nhận mail",
    "Trạng thái"
  ]
};

// ==================== SETUP ====================

/**
 * 🚀 CHẠY HÀM NÀY ĐẦU TIÊN
 * Setup tất cả: header, label, trigger
 */
function setup() {
  setupSheet();
  setupLabel();
  setupTrigger();
  
  Logger.log("✅ Setup hoàn tất!");
  Logger.log("📋 Sheet đã được tạo header");
  Logger.log("🏷️ Label '" + CONFIG.PROCESSED_LABEL + "' đã được tạo");
  Logger.log("⏰ Trigger tự động mỗi 1 phút đã được cài đặt");
  Logger.log("");
  Logger.log("👉 Bây giờ bạn có thể chạy 'processNewBookingEmails' để test");
  Logger.log("👉 Hoặc chạy 'backfillOldEmails' để xử lý email cũ");
  
  SpreadsheetApp.getUi().alert(
    "✅ Setup hoàn tất!\n\n" +
    "• Sheet header đã được tạo\n" +
    "• Label '" + CONFIG.PROCESSED_LABEL + "' đã được tạo trong Gmail\n" +
    "• Trigger tự động mỗi 1 phút đã được cài đặt\n\n" +
    "Script sẽ tự động kiểm tra email mới mỗi phút."
  );
}

/**
 * Tạo header cho sheet
 */
function setupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME);
  }
  
  // Kiểm tra đã có header chưa
  const firstCell = sheet.getRange("A1").getValue();
  if (firstCell === CONFIG.HEADERS[0]) {
    Logger.log("Header đã tồn tại, bỏ qua.");
    return;
  }
  
  // Ghi header
  const headerRange = sheet.getRange(1, 1, 1, CONFIG.HEADERS.length);
  headerRange.setValues([CONFIG.HEADERS]);
  
  // Format header
  headerRange.setFontWeight("bold");
  headerRange.setBackground("#4285F4");
  headerRange.setFontColor("#FFFFFF");
  headerRange.setHorizontalAlignment("center");
  
  // Đóng băng hàng đầu
  sheet.setFrozenRows(1);
  
  // Auto-resize columns
  for (let i = 1; i <= CONFIG.HEADERS.length; i++) {
    sheet.autoResizeColumn(i);
  }
  
  // Set độ rộng tối thiểu cho một số cột
  sheet.setColumnWidth(1, 180);  // Ngày đi
  sheet.setColumnWidth(2, 350);  // Tên tour
  sheet.setColumnWidth(3, 150);  // Tên khách
  sheet.setColumnWidth(4, 150);  // SĐT
  sheet.setColumnWidth(5, 250);  // Email
  sheet.setColumnWidth(6, 200);  // Điểm đón
  sheet.setColumnWidth(7, 120);  // Giá
  sheet.setColumnWidth(8, 180);  // Reference
  
  Logger.log("✅ Sheet header đã được tạo");
}

/**
 * Tạo label trong Gmail để đánh dấu email đã xử lý
 */
function setupLabel() {
  let label = GmailApp.getUserLabelByName(CONFIG.PROCESSED_LABEL);
  if (!label) {
    label = GmailApp.createLabel(CONFIG.PROCESSED_LABEL);
    Logger.log("✅ Đã tạo label: " + CONFIG.PROCESSED_LABEL);
  } else {
    Logger.log("Label đã tồn tại: " + CONFIG.PROCESSED_LABEL);
  }
  return label;
}

/**
 * Cài đặt trigger tự động mỗi 1 phút
 */
function setupTrigger() {
  // Xóa trigger cũ nếu có
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === "processNewBookingEmails") {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  
  // Tạo trigger mới
  ScriptApp.newTrigger("processNewBookingEmails")
    .timeBased()
    .everyMinutes(1)
    .create();
  
  Logger.log("✅ Trigger đã được cài đặt (mỗi 1 phút)");
}

/**
 * Xóa tất cả trigger (dùng khi muốn tắt)
 */
function removeTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === "processNewBookingEmails") {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  Logger.log("✅ Đã xóa tất cả trigger");
}

// ==================== XỬ LÝ EMAIL ====================

/**
 * 🔄 Hàm chính: Xử lý email booking mới
 * Được trigger tự động mỗi 1 phút
 */
function processNewBookingEmails() {
  try {
    const label = GmailApp.getUserLabelByName(CONFIG.PROCESSED_LABEL);
    
    // Tìm email từ GetYourGuide có chứa "Booking" trong subject, chưa có label processed
    const query = 'from:getyourguide subject:"Booking" -label:' + CONFIG.PROCESSED_LABEL;
    const threads = GmailApp.search(query, 0, CONFIG.MAX_EMAILS_PER_RUN);
    
    if (threads.length === 0) {
      return; // Không có email mới
    }
    
    Logger.log("📧 Tìm thấy " + threads.length + " email booking mới");
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
    
    if (!sheet) {
      setupSheet();
      sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
    }
    
    let processedCount = 0;
    
    for (const thread of threads) {
      const messages = thread.getMessages();
      
      for (const message of messages) {
        const subject = message.getSubject();
        
        // Chỉ xử lý email booking từ GetYourGuide
        if (!subject.toLowerCase().includes("booking") || 
            !message.getFrom().toLowerCase().includes("getyourguide")) {
          continue;
        }
        
        // Trích xuất reference từ subject
        const refFromSubject = extractReferenceFromSubject(subject);
        
        // Kiểm tra trùng lặp
        if (refFromSubject && isAlreadyProcessed(sheet, refFromSubject)) {
          Logger.log("⏭️ Bỏ qua (đã tồn tại): " + refFromSubject);
          continue;
        }
        
        // Parse email
        const htmlBody = message.getBody();
        const plainBody = message.getPlainBody();
        const bookingData = parseBookingEmail(htmlBody, plainBody, subject, message.getDate());
        
        if (bookingData) {
          appendToSheet(sheet, bookingData);
          processedCount++;
          Logger.log("✅ Đã nhập: " + bookingData.tourName + " - " + bookingData.customerName);
        } else {
          Logger.log("⚠️ Không parse được email: " + subject);
        }
      }
      
      // Gắn label đã xử lý
      if (label) {
        thread.addLabel(label);
      }
    }
    
    if (processedCount > 0) {
      Logger.log("🎉 Hoàn tất: Đã nhập " + processedCount + " booking mới");
    }
    
  } catch (error) {
    Logger.log("❌ Lỗi: " + error.toString());
  }
}

/**
 * 📜 Xử lý tất cả email booking cũ (chạy 1 lần)
 */
function backfillOldEmails() {
  // Xóa label cũ trước
  const label = GmailApp.getUserLabelByName(CONFIG.PROCESSED_LABEL);
  if (label) {
    const labeledThreads = label.getThreads();
    for (const thread of labeledThreads) {
      thread.removeLabel(label);
    }
  }
  
  Logger.log("🔄 Bắt đầu backfill email cũ...");
  processNewBookingEmails();
  Logger.log("✅ Backfill hoàn tất!");
}

// ==================== PARSE EMAIL ====================

/**
 * Trích xuất reference number từ subject
 * Subject format: "Booking - S680630 - GYG6H8BB8GXK"
 */
function extractReferenceFromSubject(subject) {
  // Tìm pattern GYG... trong subject
  const match = subject.match(/GYG[A-Z0-9]+/i);
  if (match) return match[0];
  
  // Tìm pattern S + số
  const sMatch = subject.match(/S\d+/);
  if (sMatch) return sMatch[0];
  
  return null;
}

/**
 * Parse nội dung email booking từ GetYourGuide
 * Trích xuất tất cả thông tin booking
 */
function parseBookingEmail(htmlBody, plainBody, subject, emailDate) {
  try {
    const data = {
      tourDate: "",
      tourName: "",
      customerName: "",
      phone: "",
      email: "",
      pickupPoint: "",
      price: "",
      reference: "",
      participants: "",
      emailReceivedDate: "",
      status: "Mới"
    };
    
    // === REFERENCE NUMBER ===
    data.reference = extractFromHtml(htmlBody, /Reference\s*number[\s\S]*?<[^>]*>([^<]+GYG[A-Z0-9]+[^<]*)</) ||
                     extractFromPlain(plainBody, /Reference\s*number[:\s]*([A-Z0-9]+)/i) ||
                     extractReferenceFromSubject(subject) || "";
    data.reference = data.reference.trim();
    
    // === TOUR NAME ===
    // Thường xuất hiện sau "Your offer has been booked:" trong HTML
    data.tourName = extractFromHtml(htmlBody, /(?:has been booked|been booked)[:\s!]*[\s\S]*?<(?:strong|b|h[1-6]|td|div|span)[^>]*>\s*([^<]{10,})/i) ||
                    extractFromHtml(htmlBody, /(?:booked)[:\s!]*[\s\S]*?<[^>]*>\s*<[^>]*>\s*<[^>]*>\s*<[^>]*>([^<]{10,})/i) || "";
    
    // Fallback: tìm tên tour từ subject hoặc pattern khác
    if (!data.tourName || data.tourName.length < 5) {
      // Tìm trong HTML với pattern phổ biến hơn
      const tourMatch = htmlBody.match(/<(?:strong|b|h\d)[^>]*>([^<]{15,}(?:Tour|Jeep|Walk|Cruise|Trip|Experience|Adventure|Highlights|Food|Cooking|Bike|Boat|Bus)[^<]*)</i);
      if (tourMatch) {
        data.tourName = tourMatch[1].trim();
      }
    }
    
    // Fallback 2: tìm từ alt text của hình ảnh tour
    if (!data.tourName || data.tourName.length < 5) {
      const altMatch = htmlBody.match(/alt="([^"]{15,}(?:Hanoi|Vietnam|Ho Chi Minh|Saigon|Hue|Hoi An|Da Nang|Sapa|Ninh Binh|Ha Long|Mekong)[^"]*)"/i);
      if (altMatch) {
        data.tourName = altMatch[1].trim();
      }
    }
    
    // Fallback 3: Lấy từ plain text
    if (!data.tourName || data.tourName.length < 5) {
      data.tourName = extractFromPlain(plainBody, /(?:booked|offer)[:\s!]*\n+\s*(.+)/i) || "";
    }
    
    // Clean tour name
    data.tourName = cleanText(data.tourName);
    
    // === DATE ===
    data.tourDate = extractFromHtml(htmlBody, /Date[\s\S]*?<[^>]*>([^<]*\w+\s+\d{1,2},?\s*\d{4}[^<]*)</) ||
                    extractFromPlain(plainBody, /Date[:\s]*([A-Za-z]+\s+\d{1,2},?\s*\d{4}[\s\d:APMapm]*)/i) || "";
    data.tourDate = cleanText(data.tourDate);
    
    // === NUMBER OF PARTICIPANTS ===
    data.participants = extractFromHtml(htmlBody, /(?:Number of participants|Participants)[\s\S]*?<[^>]*>([^<]*\d+\s*x?\s*[^<]*)</) ||
                        extractFromPlain(plainBody, /(?:Number of participants|Participants)[:\s]*([\d]+\s*x?\s*\w+[^\n]*)/i) || "";
    data.participants = cleanText(data.participants);
    
    // === CUSTOMER NAME ===
    data.customerName = extractFromHtml(htmlBody, /Main\s*customer[\s\S]*?<[^>]*>([A-Z][a-zA-Z\s\-']+)</) ||
                        extractFromPlain(plainBody, /Main\s*customer[:\s]*([A-Z][a-zA-Z\s\-']+)/i) || "";
    data.customerName = cleanText(data.customerName);
    
    // === CUSTOMER EMAIL ===
    data.email = extractFromHtml(htmlBody, /Main\s*customer[\s\S]*?(customer-[a-z0-9]+@reply\.getyourguide\.com)/) ||
                 extractFromHtml(htmlBody, /Main\s*customer[\s\S]*?([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})/) ||
                 extractFromPlain(plainBody, /(?:Main\s*customer[\s\S]*?)?([a-zA-Z0-9._%+-]+@(?:reply\.getyourguide\.com|[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}))/i) || "";
    data.email = data.email.trim();
    
    // === PHONE ===
    data.phone = extractFromHtml(htmlBody, /Phone[:\s]*<[^>]*>([^<]*\+?[\d\s\-()]+)</) ||
                 extractFromHtml(htmlBody, /Phone[:\s]*([+\d][\d\s\-()]{6,})/) ||
                 extractFromPlain(plainBody, /Phone[:\s]*([+\d][\d\s\-()]{6,})/i) || "";
    data.phone = cleanText(data.phone);
    
    // === PICKUP / MEETING POINT ===
    data.pickupPoint = extractFromHtml(htmlBody, /(?:Meeting\s*point|Pick\s*-?\s*up|Pickup|Where\s*we\s*meet)[\s\S]*?<[^>]*>([^<]{5,})</) ||
                       extractFromPlain(plainBody, /(?:Meeting\s*point|Pick\s*-?\s*up|Pickup|Where\s*we\s*meet)[:\s]*([^\n]{5,})/i) || "";
    data.pickupPoint = cleanText(data.pickupPoint);
    
    // === PRICE ===
    data.price = extractFromHtml(htmlBody, /(?:Total|Price|Amount|Payment|You\s*(?:will\s*)?(?:earn|receive))[\s\S]*?<[^>]*>([^<]*[\d,.]+[^<]*(?:USD|EUR|VND|₫|\$|€)?[^<]*)</) ||
                 extractFromHtml(htmlBody, /(?:[\$€]|USD|EUR|VND)\s*[\d,.]+/) ||
                 extractFromPlain(plainBody, /(?:Total|Price|Amount|earn|receive)[:\s]*([^\n]*[\d,.]+[^\n]*)/i) || "";
    data.price = cleanText(data.price);
    
    // === EMAIL RECEIVED DATE ===
    data.emailReceivedDate = Utilities.formatDate(emailDate, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
    
    return data;
    
  } catch (error) {
    Logger.log("❌ Parse error: " + error.toString());
    return null;
  }
}

/**
 * Helper: Trích xuất từ HTML bằng regex
 */
function extractFromHtml(html, regex) {
  if (!html) return null;
  const match = html.match(regex);
  return match ? match[1] || match[0] : null;
}

/**
 * Helper: Trích xuất từ plain text bằng regex
 */
function extractFromPlain(text, regex) {
  if (!text) return null;
  const match = text.match(regex);
  return match ? match[1] || match[0] : null;
}

/**
 * Helper: Làm sạch text
 */
function cleanText(text) {
  if (!text) return "";
  return text
    .replace(/<[^>]*>/g, "")     // Xóa HTML tags
    .replace(/&nbsp;/g, " ")     // Replace &nbsp;
    .replace(/&amp;/g, "&")      // Replace &amp;
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&#\d+;/g, "")      // Remove HTML entities
    .replace(/\s+/g, " ")        // Normalize whitespace
    .trim();
}

// ==================== GHI VÀO SHEET ====================

/**
 * Kiểm tra booking đã tồn tại trong sheet chưa (dựa trên Reference)
 */
function isAlreadyProcessed(sheet, reference) {
  if (!reference) return false;
  
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return false; // Chỉ có header
  
  // Lấy cột Reference (cột H = 8)
  const refColumn = sheet.getRange(2, 8, lastRow - 1, 1).getValues();
  
  for (const row of refColumn) {
    if (row[0] && row[0].toString().toUpperCase() === reference.toUpperCase()) {
      return true;
    }
  }
  
  return false;
}

/**
 * Ghi dữ liệu booking vào sheet
 */
function appendToSheet(sheet, data) {
  const row = [
    data.tourDate,
    data.tourName,
    data.customerName,
    data.phone,
    data.email,
    data.pickupPoint,
    data.price,
    data.reference,
    data.participants,
    data.emailReceivedDate,
    data.status
  ];
  
  sheet.appendRow(row);
  
  // Format dòng mới
  const lastRow = sheet.getLastRow();
  const range = sheet.getRange(lastRow, 1, 1, row.length);
  
  // Alternate row colors
  if (lastRow % 2 === 0) {
    range.setBackground("#F8F9FA");
  }
  
  // Highlight trạng thái "Mới"
  const statusCell = sheet.getRange(lastRow, 11);
  statusCell.setFontColor("#1A73E8");
  statusCell.setFontWeight("bold");
}

// ==================== MENU & UTILITIES ====================

/**
 * Tạo menu tùy chỉnh trong Google Sheet
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("📧 GetYourGuide")
    .addItem("🚀 Setup (chạy lần đầu)", "setup")
    .addSeparator()
    .addItem("🔄 Xử lý email mới", "processNewBookingEmails")
    .addItem("📜 Backfill email cũ", "backfillOldEmails")
    .addSeparator()
    .addItem("⏰ Bật trigger tự động", "setupTrigger")
    .addItem("⏹️ Tắt trigger tự động", "removeTrigger")
    .addSeparator()
    .addItem("📊 Thống kê", "showStats")
    .addToUi();
}

/**
 * Hiển thị thống kê
 */
function showStats() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  
  if (!sheet || sheet.getLastRow() <= 1) {
    SpreadsheetApp.getUi().alert("Chưa có dữ liệu booking nào.");
    return;
  }
  
  const totalBookings = sheet.getLastRow() - 1;
  
  // Đếm booking theo trạng thái
  const statusCol = sheet.getRange(2, 11, totalBookings, 1).getValues();
  const statusCount = {};
  statusCol.forEach(row => {
    const status = row[0] || "Không rõ";
    statusCount[status] = (statusCount[status] || 0) + 1;
  });
  
  let statsMsg = "📊 THỐNG KÊ BOOKING\n\n";
  statsMsg += "Tổng booking: " + totalBookings + "\n\n";
  statsMsg += "Theo trạng thái:\n";
  for (const [status, count] of Object.entries(statusCount)) {
    statsMsg += "  • " + status + ": " + count + "\n";
  }
  
  // Kiểm tra trigger
  const triggers = ScriptApp.getProjectTriggers();
  const hasActiveTrigger = triggers.some(t => t.getHandlerFunction() === "processNewBookingEmails");
  statsMsg += "\n⏰ Trigger tự động: " + (hasActiveTrigger ? "BẬT ✅" : "TẮT ❌");
  
  SpreadsheetApp.getUi().alert(statsMsg);
}

/**
 * Test parse với 1 email cụ thể (dùng để debug)
 */
function testParseLatestEmail() {
  const query = 'from:getyourguide subject:"Booking"';
  const threads = GmailApp.search(query, 0, 1);
  
  if (threads.length === 0) {
    Logger.log("Không tìm thấy email booking nào");
    return;
  }
  
  const message = threads[0].getMessages()[0];
  const htmlBody = message.getBody();
  const plainBody = message.getPlainBody();
  const subject = message.getSubject();
  
  Logger.log("=== SUBJECT ===");
  Logger.log(subject);
  Logger.log("");
  Logger.log("=== PLAIN BODY (first 2000 chars) ===");
  Logger.log(plainBody.substring(0, 2000));
  Logger.log("");
  
  const data = parseBookingEmail(htmlBody, plainBody, subject, message.getDate());
  
  Logger.log("=== PARSED DATA ===");
  Logger.log(JSON.stringify(data, null, 2));
}

/**
 * Debug: Xem raw HTML của email mới nhất (dùng khi cần chỉnh regex)
 */
function debugLatestEmailHtml() {
  const query = 'from:getyourguide subject:"Booking"';
  const threads = GmailApp.search(query, 0, 1);
  
  if (threads.length === 0) {
    Logger.log("Không tìm thấy email booking nào");
    return;
  }
  
  const message = threads[0].getMessages()[0];
  const htmlBody = message.getBody();
  
  // Ghi HTML vào một sheet riêng để dễ xem
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let debugSheet = ss.getSheetByName("Debug");
  if (!debugSheet) {
    debugSheet = ss.insertSheet("Debug");
  }
  
  debugSheet.clear();
  debugSheet.getRange("A1").setValue("Subject: " + message.getSubject());
  debugSheet.getRange("A2").setValue("From: " + message.getFrom());
  debugSheet.getRange("A3").setValue("Date: " + message.getDate());
  debugSheet.getRange("A5").setValue("=== HTML BODY ===");
  
  // Chia HTML thành nhiều cell (giới hạn 50000 ký tự/cell)
  const chunkSize = 40000;
  for (let i = 0; i < htmlBody.length; i += chunkSize) {
    const row = 6 + Math.floor(i / chunkSize);
    debugSheet.getRange("A" + row).setValue(htmlBody.substring(i, i + chunkSize));
  }
  
  Logger.log("✅ HTML đã được ghi vào sheet 'Debug'");
}
