/**
 * Main entry point: Runs both the individual current-month completed confirmations
 * and next-month upcoming payment reminders.
 */
function runMonthlyPaymentAutomation() {
  sendMonthlyCompletedSummary();
  sendNextMonthReminders();
}

/**
 * 1. Reads "Status_Sheet" for rows where Status == "Completed" in the CURRENT month,
 * and sends an INDIVIDUAL styled HTML email for each completed row (Columns A to I)
 * to the Email in Column J.
 */
function sendMonthlyCompletedSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Status_Sheet");
  if (!sheet) {
    Logger.log("Status_Sheet not found.");
    return;
  }

  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return;

  const headers = data[0].slice(0, 9); // Columns A to I
  const today = new Date();
  const targetMonth = today.getMonth();
  const targetYear = today.getFullYear();
  const monthLabel = Utilities.formatDate(today, Session.getScriptTimeZone(), "MMMM yyyy");

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const emiNo = row[0];                                     // Col A: EMI_No
    const recipientName = row[1] || "Customer";               // Col B: Name
    const dueDate = parseSheetDate_(row[2]);                  // Col C: Due_Date
    const emiAmount = formatCurrency_(row[6]);                // Col G: EMI_Amount
    const status = String(row[7] || "").trim().toLowerCase(); // Col H: Status
    const email = String(row[9] || "").trim();                // Col J: Email

    if (!email || !dueDate) continue;

    if (
      status === "completed" &&
      dueDate.getMonth() === targetMonth &&
      dueDate.getFullYear() === targetYear
    ) {
      const rowCols = row.slice(0, 9); // Columns A to I
      const formattedDueDate = Utilities.formatDate(dueDate, Session.getScriptTimeZone(), "dd MMM yyyy");

      const headerCellsHtml = headers
        .map((h, idx) => {
          const align = idx >= 3 && idx <= 6 ? "right" : idx === 7 || idx === 8 ? "center" : "left";
          return `<th style="padding:10px 8px; background-color:#1e293b; color:#ffffff; font-size:11px; font-weight:600; text-transform:uppercase; letter-spacing:0.4px; text-align:${align}; border-bottom:2px solid #0f172a; white-space:nowrap;">${escapeHtml_(h)}</th>`;
        })
        .join("");

      const bodyCellsHtml = rowCols
        .map((cell, colIndex) => {
          const align = colIndex >= 3 && colIndex <= 6 ? "right" : colIndex === 7 || colIndex === 8 ? "center" : "left";
          let content = escapeHtml_(cell);

          if (colIndex === 2) {
            content = formattedDueDate;
          } else if (colIndex >= 3 && colIndex <= 6) {
            content = `<strong>${formatCurrency_(cell)}</strong>`;
          } else if (colIndex === 7) {
            content = `<span style="display:inline-block; padding:3px 9px; border-radius:999px; background-color:#dcfce7; color:#166534; font-size:11px; font-weight:700;">${escapeHtml_(cell)}</span>`;
          } else if (colIndex === 8) {
            const checked = cell === true || String(cell).toUpperCase() === "TRUE";
            content = checked
              ? `<span style="color:#15803d; font-weight:700;">&#10003; Yes</span>`
              : `<span style="color:#64748b;">&#10007; No</span>`;
          }

          return `<td style="padding:10px 8px; border-bottom:1px solid #e2e8f0; color:#1e293b; font-size:12px; text-align:${align}; white-space:nowrap;">${content}</td>`;
        })
        .join("");

      const htmlBody = `
<!DOCTYPE html>
<html>
<body style="margin:0; padding:24px; background-color:#f1f5f9; font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;">
  <div style="max-width:860px; margin:0 auto; background-color:#ffffff; border-radius:12px; overflow:hidden; box-shadow:0 4px 16px rgba(15,23,42,0.08); border:1px solid #e2e8f0;">
    <!-- Header Banner -->
    <div style="background:linear-gradient(135deg,#0f172a 0%,#1d4ed8 100%); padding:24px 28px; color:#ffffff;">
      <div style="font-size:11px; text-transform:uppercase; letter-spacing:1px; color:#93c5fd; font-weight:700; margin-bottom:6px;">Payment Confirmation Receipt</div>
      <h2 style="margin:0; font-size:22px; font-weight:700;">EMI #${escapeHtml_(emiNo)} Completed &mdash; ${escapeHtml_(monthLabel)}</h2>
    </div>

    <!-- Body -->
    <div style="padding:24px 28px;">
      <p style="margin:0 0 12px; font-size:14px; color:#334155;">Hi <strong>${escapeHtml_(recipientName)}</strong>,</p>
      <p style="margin:0 0 20px; font-size:14px; color:#475569; line-height:1.5;">
        Your EMI payment (<strong>EMI #${escapeHtml_(emiNo)}</strong>) due on <strong>${formattedDueDate}</strong> has been marked as <strong>Completed</strong>. Here are your transaction details (Columns A&ndash;I):
      </p>

      <!-- Highlight Stat -->
      <div style="background-color:#f0fdf4; border:1px solid #bbf7d0; border-left:4px solid #16a34a; border-radius:8px; padding:12px 16px; margin-bottom:20px; display:inline-block;">
        <span style="font-size:12px; color:#15803d; font-weight:600;">Completed EMI Amount: </span>
        <span style="font-size:16px; color:#14532d; font-weight:700;">${emiAmount}</span>
      </div>

      <!-- Single Row Data Table (Columns A to I) -->
      <div style="overflow-x:auto; border:1px solid #e2e8f0; border-radius:8px;">
        <table cellpadding="0" cellspacing="0" style="width:100%; border-collapse:collapse;">
          <thead><tr>${headerCellsHtml}</tr></thead>
          <tbody><tr style="background-color:#ffffff;">${bodyCellsHtml}</tr></tbody>
        </table>
      </div>

      <p style="margin:22px 0 0; font-size:13px; color:#64748b;">
        Thank you for keeping your payments up to date.
      </p>
    </div>

    <!-- Footer -->
    <div style="background-color:#f8fafc; padding:14px 28px; border-top:1px solid #e2e8f0; font-size:12px; color:#94a3b8; text-align:center;">
      Automated EMI Receipt &bull; Mustak Ajay Sheet
    </div>
  </div>
</body>
</html>`;

      MailApp.sendEmail({
        to: email,
        subject: `EMI #${emiNo} Payment Completed (${formattedDueDate}) - ${emiAmount}`,
        htmlBody: htmlBody
      });
      Logger.log(`Sent individual Completed receipt for Row ${i + 1} (EMI #${emiNo}) to ${email}`);
    }
  }
}

/**
 * 2. Scans the 3 individual loan sheets for installments due NEXT month
 * whose status is not "Completed", and sends an individual styled reminder card.
 */
function sendNextMonthReminders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetSheets = [
    "Mustak Payment",
    "Ajay KreditBee Payment",
    "Ajay MoneyView Payment"
  ];

  const today = new Date();
  const nextMonthDate = new Date(today.getFullYear(), today.getMonth() + 1, 1);
  const nextMonth = nextMonthDate.getMonth();
  const nextYear = nextMonthDate.getFullYear();
  const nextMonthLabel = Utilities.formatDate(nextMonthDate, Session.getScriptTimeZone(), "MMMM yyyy");

  targetSheets.forEach(sheetName => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      Logger.log(`Sheet not found: ${sheetName}`);
      return;
    }

    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const emiNo = row[0];
      const name = row[1];
      const dueDate = parseSheetDate_(row[2]);
      const outstanding = row[3];
      const principal = row[4];
      const interest = row[5];
      const emiAmount = row[6];
      const status = String(row[7] || "").trim().toLowerCase();
      const email = String(row[9] || "").trim();

      if (!email || !dueDate) continue;

      if (
        dueDate.getMonth() === nextMonth &&
        dueDate.getFullYear() === nextYear &&
        status !== "completed"
      ) {
        const formattedDueDate = Utilities.formatDate(dueDate, Session.getScriptTimeZone(), "dd MMM yyyy");
        const formattedEmi = formatCurrency_(emiAmount);
        const formattedOutstanding = formatCurrency_(outstanding);
        const displayStatus = row[7] ? String(row[7]).trim() : "Pending";

        const htmlBody = `
<!DOCTYPE html>
<html>
<body style="margin:0; padding:24px; background-color:#f1f5f9; font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;">
  <div style="max-width:560px; margin:0 auto; background-color:#ffffff; border-radius:12px; overflow:hidden; box-shadow:0 4px 16px rgba(15,23,42,0.08); border:1px solid #e2e8f0;">
    <!-- Header Banner -->
    <div style="background:linear-gradient(135deg,#7c2d12 0%,#ea580c 100%); padding:22px 26px; color:#ffffff;">
      <div style="font-size:11px; text-transform:uppercase; letter-spacing:1px; color:#fed7aa; font-weight:700; margin-bottom:5px;">Upcoming Payment Reminder</div>
      <h2 style="margin:0; font-size:20px; font-weight:700;">${escapeHtml_(sheetName)} &mdash; ${escapeHtml_(nextMonthLabel)}</h2>
    </div>

    <!-- Body -->
    <div style="padding:24px 26px;">
      <p style="margin:0 0 12px; font-size:14px; color:#334155;">Hi <strong>${escapeHtml_(name)}</strong>,</p>
      <p style="margin:0 0 20px; font-size:14px; color:#475569; line-height:1.5;">
        This is a friendly reminder that your next installment for <strong>${escapeHtml_(sheetName)}</strong> is coming up in <strong>${escapeHtml_(nextMonthLabel)}</strong>.
      </p>

      <!-- Amount Callout Box -->
      <div style="background-color:#fff7ed; border:1px solid #fed7aa; border-radius:10px; padding:16px; margin-bottom:20px; text-align:center;">
        <div style="font-size:11px; text-transform:uppercase; letter-spacing:0.8px; color:#9a3412; font-weight:700;">EMI Amount Due</div>
        <div style="font-size:28px; font-weight:800; color:#c2410c; margin:4px 0;">${formattedEmi}</div>
        <div style="font-size:12px; color:#7c2d12;">Due Date: <strong>${formattedDueDate}</strong></div>
      </div>

      <!-- Details Table -->
      <table cellpadding="0" cellspacing="0" style="width:100%; border-collapse:collapse; font-size:13px; border:1px solid #e2e8f0; border-radius:8px; overflow:hidden;">
        <tr style="background-color:#f8fafc;">
          <td style="padding:10px 14px; color:#64748b; border-bottom:1px solid #e2e8f0;">EMI Number</td>
          <td style="padding:10px 14px; color:#0f172a; font-weight:600; text-align:right; border-bottom:1px solid #e2e8f0;">#${escapeHtml_(emiNo)}</td>
        </tr>
        <tr>
          <td style="padding:10px 14px; color:#64748b; border-bottom:1px solid #e2e8f0;">Current Status</td>
          <td style="padding:10px 14px; text-align:right; border-bottom:1px solid #e2e8f0;">
            <span style="display:inline-block; padding:2px 8px; border-radius:999px; background-color:#fef3c7; color:#92400e; font-size:11px; font-weight:700;">${escapeHtml_(displayStatus)}</span>
          </td>
        </tr>
        <tr style="background-color:#f8fafc;">
          <td style="padding:10px 14px; color:#64748b; border-bottom:1px solid #e2e8f0;">Principal / Interest</td>
          <td style="padding:10px 14px; color:#0f172a; font-weight:600; text-align:right; border-bottom:1px solid #e2e8f0;">${formatCurrency_(principal)} / ${formatCurrency_(interest)}</td>
        </tr>
        <tr>
          <td style="padding:10px 14px; color:#64748b;">Outstanding Principal</td>
          <td style="padding:10px 14px; color:#0f172a; font-weight:600; text-align:right;">${formattedOutstanding}</td>
        </tr>
      </table>

      <p style="margin:20px 0 0; font-size:13px; color:#64748b; line-height:1.5;">
        Please make sure sufficient funds are available on or before <strong>${formattedDueDate}</strong> to avoid any late charges.
      </p>
    </div>

    <!-- Footer -->
    <div style="background-color:#f8fafc; padding:12px 26px; border-top:1px solid #e2e8f0; font-size:12px; color:#94a3b8; text-align:center;">
      Automated EMI Reminder &bull; ${escapeHtml_(sheetName)}
    </div>
  </div>
</body>
</html>`;

        MailApp.sendEmail({
          to: email,
          subject: `Reminder: ${sheetName} EMI of ${formattedEmi} due ${formattedDueDate}`,
          htmlBody: htmlBody
        });
        Logger.log(`Sent styled Next Month Reminder to ${email} for ${sheetName} (EMI #${emiNo})`);
      }
    }
  });
}

/**
 * Helper: Parses native Date objects or string dates like "05-01-2027" (DD-MM-YYYY) or "2-Jan-2027".
 */
function parseSheetDate_(val) {
  if (!val) return null;
  if (val instanceof Date && !isNaN(val)) return val;

  const str = String(val).trim();
  const dmy = str.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})$/);
  if (dmy) {
    return new Date(Number(dmy[3]), Number(dmy[2]) - 1, Number(dmy[1]));
  }

  const parsed = new Date(str);
  return isNaN(parsed) ? null : parsed;
}

/**
 * Helper: Formats numbers cleanly with ₹ symbol while preserving pre-formatted strings.
 */
function formatCurrency_(val) {
  if (typeof val === "number") {
    return "₹" + val.toLocaleString("en-IN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }
  const str = String(val ?? "").trim();
  if (!str) return "₹0.00";
  return str.startsWith("₹") ? escapeHtml_(str) : `₹${escapeHtml_(str)}`;
}

/**
 * Helper: Escapes HTML characters to keep email tables safe.
 */
function escapeHtml_(val) {
  return String(val ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}
