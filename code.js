function doPost(e) {
  try {
    console.log('Received POST request');
    
    // รับข้อมูลจาก POST request
    let data;
    if (e.postData && e.postData.contents) {
      data = JSON.parse(e.postData.contents);
      console.log('Parsed data:', data);
    } else if (e.parameter) {
      data = e.parameter;
    } else {
      throw new Error('No data received');
    }
    
    if (data.action === 'clearAll') {
      console.log('Processing clearAll request');
      const result = deleteAllQueues();
      
      return ContentService
        .createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }
    // ข้อมูล Google Sheet และ Folder ตามที่กำหนด
    const SHEET_ID = '1LbiLvSrjbe6B4ERQDEC552KbqOYJWV94759Kf8JWbZA';
    const SHEET_NAME = 'Customer112';
    const FOLDER_ID = '1W8DQwreBHI_IfacLEYhP5q22QNmH1GMY';
    
    console.log('Opening spreadsheet...');
    
    // เปิด Google Sheet
    const spreadsheet = SpreadsheetApp.openById(SHEET_ID);
    let sheet = spreadsheet.getSheetByName(SHEET_NAME);
    
    // ถ้าไม่มี sheet ให้สร้างใหม่
    if (!sheet) {
      console.log('Creating new sheet:', SHEET_NAME);
      sheet = spreadsheet.insertSheet(SHEET_NAME);
      
      // สร้าง header row
      const headers = [
        'หมายเลขคิว', 
        'ชื่อนักเรียน', 
        'รายการ', 
        'ราคา', 
        'รอบเวลา', 
        'สถานะ', 
        'วันที่สั่ง', 
        'เวลาที่สั่ง',
        'Timestamp',
        'รายละเอียดเพิ่มเติม'
      ];
      
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      
      // จัดรูปแบบ header
      const headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setBackground('#4285f4');
      headerRange.setFontColor('white');
      headerRange.setFontWeight('bold');
      headerRange.setHorizontalAlignment('center');
      
      // ปรับความกว้างคอลัมน์
      sheet.setColumnWidth(1, 100); // หมายเลขคิว
      sheet.setColumnWidth(2, 150); // ชื่อนักเรียน
      sheet.setColumnWidth(3, 250); // รายการ
      sheet.setColumnWidth(4, 80);  // ราคา
      sheet.setColumnWidth(5, 180); // รอบเวลา
      sheet.setColumnWidth(6, 100); // สถานะ
      sheet.setColumnWidth(7, 100); // วันที่สั่ง
      sheet.setColumnWidth(8, 100); // เวลาที่สั่ง
      sheet.setColumnWidth(9, 150); // Timestamp
      sheet.setColumnWidth(10, 200); // รายละเอียดเพิ่มเติม
      
      console.log('Header created successfully');
    }
    
    // เตรียมข้อมูลที่จะบันทึก
    const timestamp = new Date();
    const bangkokTime = new Date(timestamp.getTime() ); // UTC+7
    
    const dateStr = Utilities.formatDate(bangkokTime, 'Asia/Bangkok', 'dd/MM/yyyy');
    const timeStr = Utilities.formatDate(bangkokTime, 'Asia/Bangkok', 'HH:mm:ss');
    const timestampStr = Utilities.formatDate(bangkokTime, 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    
    // สร้างรายละเอียดเพิ่มเติม (JSON format)
    const additionalDetails = {
      items: data.items || [],
      orderType: 'online',
      source: 'QPluakCafe System'
    };
    
    const rowData = [
      data.queueNumber || '',
      data.studentName || '',
      data.itemName || '',
      data.price || 0,
      data.timeSlot || '',
      data.status || 'waiting',
      dateStr,
      timeStr,
      timestampStr,
      JSON.stringify(additionalDetails)
    ];
    
    console.log('Row data to insert:', rowData);
    
    // เพิ่มข้อมูลลงใน sheet
    const newRow = sheet.appendRow(rowData);
    const lastRow = sheet.getLastRow();
    
    console.log('Data inserted successfully at row:', lastRow);
    
    // จัดรูปแบบแถวที่เพิ่มใหม่
    const newRowRange = sheet.getRange(lastRow, 1, 1, rowData.length);
    newRowRange.setBorder(true, true, true, true, true, true);
    
    // สีพื้นหลังตามสถานะ
    const statusColors = {
      'waiting': '#FEF3C7',      // เหลืองอ่อน
      'preparing': '#FED7AA',    // ส้มอ่อน
      'completed': '#D1FAE5',    // เขียวอ่อน
      'cancelled': '#FEE2E2'     // แดงอ่อน
    };
    
    const statusColor = statusColors[data.status] || '#F3F4F6';
    newRowRange.setBackground(statusColor);
    
    // สร้างไฟล์ backup ใน Google Drive
    try {
      const folder = DriveApp.getFolderById(FOLDER_ID);
      const backupData = {
        timestamp: timestampStr,
        orderData: data,
        processed: true,
        sheetRowAdded: lastRow,
        sheetName: SHEET_NAME,
        additionalInfo: {
          bangkokTime: bangkokTime.toISOString(),
          serverTime: timestamp.toISOString(),
          userAgent: e.parameter ? e.parameter.userAgent : 'Unknown'
        }
      };
      
      const fileName = `QPluakCafe_Order_${data.queueNumber}_${Utilities.formatDate(bangkokTime, 'Asia/Bangkok', 'yyyyMMdd_HHmmss')}.json`;
      const blob = Utilities.newBlob(JSON.stringify(backupData, null, 2), 'application/json', fileName);
      const file = folder.createFile(blob);
      
      console.log('Backup file created:', fileName, 'File ID:', file.getId());
    } catch (driveError) {
      console.error('Drive backup error (non-critical):', driveError.toString());
      // ไม่ให้ error นี้หยุดการทำงานหลัก
    }
    
    // ส่งผลลัพธ์กลับ
    const response = {
      success: true,
      message: 'บันทึกข้อมูลสำเร็จ',
      data: {
        queueNumber: data.queueNumber,
        studentName: data.studentName,
        itemName: data.itemName,
        price: data.price,
        timeSlot: data.timeSlot,
        status: data.status
      },
      metadata: {
        timestamp: timestampStr,
        sheetId: SHEET_ID,
        sheetName: SHEET_NAME,
        rowNumber: lastRow,
        folderId: FOLDER_ID
      }
    };
    
    console.log('Sending success response:', response);
    
    return ContentService
      .createTextOutput(JSON.stringify(response))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (error) {
    console.error('Error in doPost:', error.toString());
    console.error('Error stack:', error.stack);
    
    const errorResponse = {
      success: false,
      message: 'เกิดข้อผิดพลาด: ' + error.toString(),
      error: {
        message: error.toString(),
        stack: error.stack,
        timestamp: new Date().toISOString()
      }
    };
    
    return ContentService
      .createTextOutput(JSON.stringify(errorResponse))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  try {
    console.log('Received GET request');
    
    // สำหรับทดสอบ API
    const response = {
      message: 'QPluakCafe API is running successfully',
      timestamp: new Date().toISOString(),
      version: '3.0',
      status: 'active',
      endpoints: {
        POST: 'Submit order data to Google Sheets',
        GET: 'API health check'
      },
      configuration: {
        sheetId: '1LbiLvSrjbe6B4ERQDEC552KbqOYJWV94759Kf8JWbZA',
        sheetName: 'Customer112',
        folderId: '1W8DQwreBHI_IfacLEYhP5q22QNmH1GMY'
      }
    };
    
    return ContentService
      .createTextOutput(JSON.stringify(response))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (error) {
    console.error('Error in doGet:', error);
    
    return ContentService
      .createTextOutput(JSON.stringify({
        success: false,
        message: 'API Error: ' + error.toString(),
        timestamp: new Date().toISOString()
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ฟังก์ชันสำหรับดึงข้อมูลคิวทั้งหมด
function getAllQueues() {
  try {
    const SHEET_ID = '1LbiLvSrjbe6B4ERQDEC552KbqOYJWV94759Kf8JWbZA';
    const SHEET_NAME = 'Customer112';
    
    const spreadsheet = SpreadsheetApp.openById(SHEET_ID);
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);
    
    if (!sheet) {
      return { 
        success: false, 
        message: 'ไม่พบ sheet: ' + SHEET_NAME 
      };
    }
    
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return {
        success: true,
        data: [],
        message: 'ไม่มีข้อมูลในชีต',
        count: 0
      };
    }
    
    const data = sheet.getRange(1, 1, lastRow, sheet.getLastColumn()).getValues();
    const headers = data[0];
    const rows = data.slice(1);
    
    const queues = rows.map(row => {
      const queue = {};
      headers.forEach((header, index) => {
        queue[header] = row[index];
      });
      return queue;
    });
    
    return {
      success: true,
      data: queues,
      count: queues.length,
      lastUpdated: new Date().toISOString()
    };
    
  } catch (error) {
    console.error('Error in getAllQueues:', error);
    return {
      success: false,
      message: 'เกิดข้อผิดพลาด: ' + error.toString()
    };
  }
}

// ฟังก์ชันสำหรับอัปเดตสถานะคิว
function updateQueueStatus(queueNumber, newStatus) {
  try {
    const SHEET_ID = '1LbiLvSrjbe6B4ERQDEC552KbqOYJWV94759Kf8JWbZA';
    const SHEET_NAME = 'Customer112';
    
    const spreadsheet = SpreadsheetApp.openById(SHEET_ID);
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);
    
    if (!sheet) {
      return { 
        success: false, 
        message: 'ไม่พบ sheet: ' + SHEET_NAME 
      };
    }
    
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return {
        success: false,
        message: 'ไม่มีข้อมูลในชีต'
      };
    }
    
    const data = sheet.getRange(1, 1, lastRow, sheet.getLastColumn()).getValues();
    
    // หาแถวที่ตรงกับหมายเลขคิว (คอลัมน์แรก)
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] == queueNumber) {
        // อัปเดตสถานะ (คอลัมน์ที่ 6, index 5)
        sheet.getRange(i + 1, 6).setValue(newStatus);
        
        // อัปเดตเวลาที่แก้ไข (คอลัมน์ที่ 8, index 7)
        const timestamp = new Date();
        const bangkokTime = new Date(timestamp.getTime() + (7 * 60 * 60 * 1000));
        const timeStr = Utilities.formatDate(bangkokTime, 'Asia/Bangkok', 'HH:mm:ss');
        sheet.getRange(i + 1, 8).setValue(timeStr);
        
        // อัปเดต timestamp (คอลัมน์ที่ 9, index 8)
        const timestampStr = Utilities.formatDate(bangkokTime, 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
        sheet.getRange(i + 1, 9).setValue(timestampStr);
        
        // เปลี่ยนสีพื้นหลังตามสถานะ
        const statusColors = {
          'waiting': '#FEF3C7',      // เหลืองอ่อน
          'preparing': '#FED7AA',    // ส้มอ่อน
          'completed': '#D1FAE5',    // เขียวอ่อน
          'cancelled': '#FEE2E2'     // แดงอ่อน
        };
        
        const statusColor = statusColors[newStatus] || '#F3F4F6';
        const rowRange = sheet.getRange(i + 1, 1, 1, sheet.getLastColumn());
        rowRange.setBackground(statusColor);
        
        return {
          success: true,
          message: `อัปเดตสถานะคิว ${queueNumber} เป็น ${newStatus} แล้ว`,
          data: {
            queueNumber: queueNumber,
            newStatus: newStatus,
            updatedAt: timestampStr,
            rowNumber: i + 1
          }
        };
      }
    }
    
    return {
      success: false,
      message: `ไม่พบคิวหมายเลข ${queueNumber}`
    };
    
  } catch (error) {
    console.error('Error in updateQueueStatus:', error);
    return {
      success: false,
      message: 'เกิดข้อผิดพลาด: ' + error.toString()
    };
  }
}

// ฟังก์ชันสำหรับลบข้อมูลคิว
function deleteQueue(queueNumber) {
  try {
    const SHEET_ID = '1LbiLvSrjbe6B4ERQDEC552KbqOYJWV94759Kf8JWbZA';
    const SHEET_NAME = 'Customer112';
    
    const spreadsheet = SpreadsheetApp.openById(SHEET_ID);
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);
    
    if (!sheet) {
      return { 
        success: false, 
        message: 'ไม่พบ sheet: ' + SHEET_NAME 
      };
    }
    
    const lastRow = sheet.getLastRow();
    const data = sheet.getRange(1, 1, lastRow, 1).getValues();
    
    // หาแถวที่ตรงกับหมายเลขคิว
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] == queueNumber) {
        // เก็บข้อมูลก่อนลบ
        const deletedData = sheet.getRange(i + 1, 1, 1, sheet.getLastColumn()).getValues()[0];
        
        // ลบแถว
        sheet.deleteRow(i + 1);
        
        return {
          success: true,
          message: `ลบคิวหมายเลข ${queueNumber} แล้ว`,
          deletedData: deletedData
        };
      }
    }
    
    return {
      success: false,
      message: `ไม่พบคิวหมายเลข ${queueNumber}`
    };
    
  } catch (error) {
    console.error('Error in deleteQueue:', error);
    return {
      success: false,
      message: 'เกิดข้อผิดพลาด: ' + error.toString()
    };
  }
}

function deleteAllQueues() {
  try {
    const SHEET_ID = '1LbiLvSrjbe6B4ERQDEC552KbqOYJWV94759Kf8JWbZA';
    const SHEET_NAME = 'Customer112';
    
    const spreadsheet = SpreadsheetApp.openById(SHEET_ID);
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);
    
    if (!sheet) {
      return { 
        success: false, 
        message: 'ไม่พบ sheet: ' + SHEET_NAME 
      };
    }
    
    const lastRow = sheet.getLastRow();
    
    // ตรวจสอบว่ามีข้อมูลหรือไม่ (นอกจาก header)
    if (lastRow <= 1) {
      return {
        success: true,
        message: 'ไม่มีข้อมูลคิวให้ลบ (มีเฉพาะ header)',
        deletedCount: 0,
        timestamp: new Date().toISOString()
      };
    }
    
    // เก็บข้อมูลก่อนลบ (ถ้าต้องการ backup)
    const deletedCount = lastRow - 1;
    const allData = sheet.getRange(2, 1, deletedCount, sheet.getLastColumn()).getValues();
    
    // ลบข้อมูลทั้งหมด (เว้น header row)
    sheet.deleteRows(2, deletedCount);
    
    Logger.log(`Deleted ${deletedCount} queues from ${SHEET_NAME}`);
    
    return {
      success: true,
      message: `ลบคิวทั้งหมดเรียบร้อยแล้ว (${deletedCount} คิว)`,
      deletedCount: deletedCount,
      timestamp: new Date().toISOString(),
      sheetName: SHEET_NAME
    };
    
  } catch (error) {
    console.error('Error in deleteAllQueues:', error);
    return {
      success: false,
      message: 'เกิดข้อผิดพลาด: ' + error.toString(),
      error: error.toString()
    };
  }
}

// ฟังก์ชันสำหรับทดสอบการเชื่อมต่อ
function testConnection() {
  try {
    const SHEET_ID = '1LbiLvSrjbe6B4ERQDEC552KbqOYJWV94759Kf8JWbZA';
    const SHEET_NAME = 'Customer112';
    const FOLDER_ID = '1W8DQwreBHI_IfacLEYhP5q22QNmH1GMY';
    
    // ทดสอบ Google Sheet
    const spreadsheet = SpreadsheetApp.openById(SHEET_ID);
    const sheetName = spreadsheet.getName();
    
    // ตรวจสอบว่ามี sheet ที่ต้องการหรือไม่
    let sheet = spreadsheet.getSheetByName(SHEET_NAME);
    const sheetExists = sheet !== null;
    
    // ทดสอบ Google Drive
    const folder = DriveApp.getFolderById(FOLDER_ID);
    const folderName = folder.getName();
    
    return {
      success: true,
      message: 'การเชื่อมต่อสำเร็จทั้งหมด',
      connections: {
        spreadsheet: {
          id: SHEET_ID,
          name: sheetName,
          accessible: true
        },
        sheet: {
          name: SHEET_NAME,
          exists: sheetExists,
          rowCount: sheetExists ? sheet.getLastRow() : 0
        },
        folder: {
          id: FOLDER_ID,
          name: folderName,
          accessible: true
        }
      },
      timestamp: new Date().toISOString()
    };
    
  } catch (error) {
    console.error('Connection test failed:', error);
    return {
      success: false,
      message: 'การเชื่อมต่อล้มเหลว: ' + error.toString(),
      error: error.toString(),
      timestamp: new Date().toISOString()
    };
  }
}

// ฟังก์ชันสำหรับสร้างรายงานยอดขาย
function generateSalesReport(startDate, endDate) {
  try {
    const SHEET_ID = '1LbiLvSrjbe6B4ERQDEC552KbqOYJWV94759Kf8JWbZA';
    const SHEET_NAME = 'Customer112';
    
    const spreadsheet = SpreadsheetApp.openById(SHEET_ID);
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);
    
    if (!sheet) {
      return { 
        success: false, 
        message: 'ไม่พบ sheet: ' + SHEET_NAME 
      };
    }
    
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return {
        success: true,
        data: {
          totalSales: 0,
          totalOrders: 0,
          avgOrderValue: 0,
          orders: []
        },
        message: 'ไม่มีข้อมูลในชีต'
      };
    }
    
    const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
    
    // กรองข้อมูลตามวันที่ (ถ้ามี)
    let filteredData = data;
    if (startDate && endDate) {
      const start = new Date(startDate);
      const end = new Date(endDate);
      end.setHours(23, 59, 59, 999); // รวมทั้งวันสุดท้าย
      
      filteredData = data.filter(row => {
        const orderDate = new Date(row[8]); // Timestamp column (index 8)
        return orderDate >= start && orderDate <= end;
      });
    }
    
    // คำนวณสถิติ (เฉพาะออเดอร์ที่เสร็จแล้ว)
    const completedOrders = filteredData.filter(row => row[5] === 'completed'); // status column (index 5)
    const totalSales = completedOrders.reduce((sum, row) => sum + (row[3] || 0), 0); // price column (index 3)
    const totalOrders = completedOrders.length;
    const avgOrderValue = totalOrders > 0 ? totalSales / totalOrders : 0;
    
    // สร้างรายการออเดอร์
    const orders = completedOrders.map(row => ({
      queueNumber: row[0],
      studentName: row[1],
      itemName: row[2],
      price: row[3],
      timeSlot: row[4],
      status: row[5],
      orderDate: row[6],
      orderTime: row[7],
      timestamp: row[8]
    }));
    
    return {
      success: true,
      data: {
        totalSales: Math.round(totalSales * 100) / 100,
        totalOrders: totalOrders,
        avgOrderValue: Math.round(avgOrderValue * 100) / 100,
        period: {
          start: startDate,
          end: endDate
        },
        orders: orders
      },
      metadata: {
        totalDataRows: data.length,
        filteredRows: filteredData.length,
        completedOrders: completedOrders.length,
        generatedAt: new Date().toISOString()
      }
    };
    
  } catch (error) {
    console.error('Error in generateSalesReport:', error);
    return {
      success: false,
      message: 'เกิดข้อผิดพลาด: ' + error.toString()
    };
  }
}

// ฟังก์ชันสำหรับล้างข้อมูลทั้งหมด (ใช้ด้วยความระมัดระวัง)
function clearAllData() {
  try {
    const SHEET_ID = '1LbiLvSrjbe6B4ERQDEC552KbqOYJWV94759Kf8JWbZA';
    const SHEET_NAME = 'Customer112';
    
    const spreadsheet = SpreadsheetApp.openById(SHEET_ID);
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);
    
    if (!sheet) {
      return { 
        success: false, 
        message: 'ไม่พบ sheet: ' + SHEET_NAME 
      };
    }
    
    // เก็บ header ไว้ ลบเฉพาะข้อมูล
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const deletedRows = lastRow - 1;
      sheet.getRange(2, 1, deletedRows, sheet.getLastColumn()).clear();
      
      return {
        success: true,
        message: `ล้างข้อมูลทั้งหมดแล้ว (${deletedRows} แถว) เก็บ header ไว้`,
        deletedRows: deletedRows,
        timestamp: new Date().toISOString()
      };
    } else {
      return {
        success: true,
        message: 'ไม่มีข้อมูลให้ล้าง (มีเฉพาะ header)',
        deletedRows: 0,
        timestamp: new Date().toISOString()
      };
    }
    
  } catch (error) {
    console.error('Error in clearAllData:', error);
    return {
      success: false,
      message: 'เกิดข้อผิดพลาด: ' + error.toString()
    };
  }
}

// ฟังก์ชันสำหรับทดสอบการส่งข้อมูล
function testDataSubmission() {
  const testData = {
    queueNumber: 999,
    studentName: "ทดสอบระบบ",
    itemName: "กาแฟทดสอบ x1, ชาเขียว x2",
    price: 100,
    timeSlot: "ทดสอบ (00:00-00:01)",
    status: "waiting",
    items: [
      { name: "กาแฟทดสอบ", price: 40, quantity: 1 },
      { name: "ชาเขียว", price: 30, quantity: 2 }
    ]
  };
  
  const mockEvent = {
    postData: {
      contents: JSON.stringify(testData)
    }
  };
  
  const result = doPost(mockEvent);
  console.log('Test result:', result.getContent());
  
  return JSON.parse(result.getContent());
}// JavaScript Document