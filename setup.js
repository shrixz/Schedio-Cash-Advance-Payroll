function initializeSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  const sheets = [
    { 
      name: 'Expenses', 
      head: ['Timestamp', 'Doc Ref', 'User', 'Project', 'Line Item', 'Amount', 'Balance After', 'Receipt URL'] 
    },
    { 
      name: 'Projects', 
      head: ['Project / Office', 'Total Allocated Fund', 'Total Expenses', 'Remaining Balance'],
      data: [
        ['Main Office - Operations', 20000, '=IFERROR(SUMIF(Expenses!$D:$D, $A2, Expenses!$F:$F), 0)', '=IFERROR($B2-$C2, 0)'],
        ['Site A - Construction', 15000, '=IFERROR(SUMIF(Expenses!$D:$D, $A3, Expenses!$F:$F), 0)', '=IFERROR($B3-$C3, 0)'],
        ['Site B - Maintenance', 10000, '=IFERROR(SUMIF(Expenses!$D:$D, $A4, Expenses!$F:$F), 0)', '=IFERROR($B4-$C4, 0)']
      ]
    },
    { 
      name: 'Users', 
      head: ['Email', 'Full Name', 'Password', 'Salt', 'Role', 'Daily Salary', 'Allowed Sites'],
      data: [
        ['emp1@test.com', 'Bob Employee', 'temp123', '', 'employee', 1000, 'Main Office - Operations, Site B - Maintenance'],
        ['acct@test.com', 'Finance Team', 'temp123', '', 'accounting', 0, '']
      ]
    },
    {
      name: 'Replenishments',
      head: ['Timestamp', 'Req ID', 'Requestor Name', 'Requestor Email', 'Project ID', 'Project Name', 'Amount', 'Status', 'Receipt URL']
    },
    {
      name: 'CashAdvances',
      // Added 'Item Details' as the 8th column to cleanly separate it from 'Reason'
      head: ['Timestamp', 'Req ID', 'Requestor Name', 'Requestor Email', 'Amount', 'Reason', 'Status', 'Item Details']
    },
    {
      name: 'Check Logs',
      head: ['Timestamp', 'Encoded By', 'Project Name', 'Check Number', 'Amount', 'Due Date', 'Status', 'Date Deposited', 'Deposited By']
    },
    {
      name: 'Settings',
      head: ['Key', 'Value'],
      data: [
        ['Notification Email', 'admin@yourcompany.com']
      ]
    }
  ];

  sheets.forEach(sh => {
    let sheet = ss.getSheetByName(sh.name) || ss.insertSheet(sh.name);
    const currentCols = sheet.getLastColumn();
    const currentRows = sheet.getLastRow();

    if (currentCols === 0 || currentCols < sh.head.length) {
      sheet.getRange(1, 1, 1, sh.head.length).setValues([sh.head])
           .setFontWeight("bold").setBackground("#000000").setFontColor("white");
    }
    
    if(sheet.getFrozenRows() === 0) sheet.setFrozenRows(1);

    if (currentRows <= 1 && sh.data && sh.data.length > 0) {
      sheet.getRange(2, 1, sh.data.length, sh.head.length).setValues(sh.data);
    }
  });
}