/*******************************************************
 * PLANET OF GIFTS AND TOYS — Google Apps Script backend
 * -----------------------------------------------------
 * Sheets: Products, Orders, Sellers
 * Emails: new order -> seller(s) + admin; new seller
 *         registration -> admin; seller approved -> seller.
 *
 * SETUP: see SETUP-INSTRUCTIONS.md in the same folder.
 *******************************************************/

// ---------- CONFIG — edit these to match your business ----------
const SELLER_PASSWORD    = "Toys@5831";        // "store owner" override — can add a listing for ANY approved seller
const ADMIN_PASSWORD     = "Admin@5831";       // CHANGE THIS — gate for the Admin Panel
const ADMIN_EMAIL        = "planetofgiftsandtoys@gmail.com";
const UPI_ID              = "9711978206@ptyes"; // your UPI ID from the QR you shared
const PAYEE_NAME          = "Santosh Kumar";
const GST_RATE            = 0.18;               // 18% of order total (100 -> 82 + 18)
const FREE_SHIPPING_MIN   = 499;
const SHIPPING_CHARGE     = 70;

const PRODUCTS_SHEET = "Products";
const ORDERS_SHEET   = "Orders";
const SELLERS_SHEET  = "Sellers";

const PRODUCT_HEADERS = ["Product ID","Seller ID","Seller Name","Title","Category","Price (Rs)","Stock","Description","Image URLs","Video URL"];
const SELLER_HEADERS  = ["Seller ID","Timestamp","Seller Name","Business Name","Email","Contact","Address",
  "Account Holder Name","Account Number","IFSC Code","Bank Name","UPI ID","Status","Rejection Reason",
  "Login Password","Approved At"];
const ORDER_HEADERS   = ["Timestamp","Order ID","Customer Name","Phone","Address","Items","Items JSON","Seller IDs",
  "Item Subtotal (Rs)","Base Price (Rs)","GST 18% (Rs)","Shipping (Rs)","Grand Total (Rs)","Payment Mode",
  "Amount To Pay Now (Rs)","Remaining On Delivery (Rs)","Payment Status","UTR / Transaction ID","Order Status","Cancellation Reason"];

// ---------- WEB APP ENTRY POINT ----------
function doGet(e) {
  return HtmlService.createTemplateFromFile("Index")
    .evaluate()
    .setTitle("Planet of Gifts and Toys")
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ---------- SHEET SETUP ----------
function createSheetsIfMissing_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let products = ss.getSheetByName(PRODUCTS_SHEET);
  if (!products) {
    products = ss.insertSheet(PRODUCTS_SHEET);
    products.appendRow(PRODUCT_HEADERS);
    products.setFrozenRows(1);
  }

  let sellers = ss.getSheetByName(SELLERS_SHEET);
  if (!sellers) {
    sellers = ss.insertSheet(SELLERS_SHEET);
    sellers.appendRow(SELLER_HEADERS);
    sellers.setFrozenRows(1);
    const statusCol = colIndex_(SELLER_HEADERS, "Status");
    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(["Pending", "Approved", "Rejected"], true).build();
    sellers.getRange(2, statusCol, 500, 1).setDataValidation(rule);
  } else {
    // migrate older sheets that don't have the new columns yet
    const existingHeaders = sellers.getRange(1, 1, 1, sellers.getLastColumn()).getValues()[0];
    SELLER_HEADERS.forEach((h, i) => {
      if (existingHeaders.indexOf(h) === -1) {
        sellers.getRange(1, sellers.getLastColumn() + 1).setValue(h);
      }
    });
  }

  let orders = ss.getSheetByName(ORDERS_SHEET);
  if (!orders) {
    orders = ss.insertSheet(ORDERS_SHEET);
    orders.appendRow(ORDER_HEADERS);
    orders.setFrozenRows(1);
    const payCol = colIndex_(ORDER_HEADERS, "Payment Status");
    const payRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(["Pending Verification", "UTR Submitted - Verify", "Paid", "Failed", "COD - Cash Collected"], true).build();
    orders.getRange(2, payCol, 1000, 1).setDataValidation(payRule);
    const statusCol = colIndex_(ORDER_HEADERS, "Order Status");
    const statusRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(["Received", "Processing", "Shipped", "Delivered", "Cancelled"], true).build();
    orders.getRange(2, statusCol, 1000, 1).setDataValidation(statusRule);
  }
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Store Admin")
    .addItem("Initialize / repair sheets", "createSheetsIfMissing_")
    .addToUi();
}

function colIndex_(headers, name) {
  const i = headers.indexOf(name);
  if (i === -1) throw new Error("Header not found: " + name);
  return i + 1;
}

// ---------- PRODUCTS ----------
function getProducts() {
  createSheetsIfMissing_();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PRODUCTS_SHEET);
  const data = sheet.getDataRange().getValues();
  return data.slice(1).filter(r => r[0]).map(r => ({
    id: r[0], sellerId: r[1], sellerName: r[2], title: r[3], category: r[4],
    price: Number(r[5]), stock: Number(r[6]), desc: r[7],
    images: r[8] ? String(r[8]).split("|").filter(Boolean) : [],
    videoUrl: r[9] || ""
  }));
}

function verifySellerPassword(password) {
  return password === SELLER_PASSWORD;
}

function getApprovedSellers() {
  createSheetsIfMissing_();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SELLERS_SHEET);
  const data = sheet.getDataRange().getValues();
  const statusCol = colIndex_(SELLER_HEADERS, "Status") - 1;
  return data.slice(1)
    .filter(r => r[0] && r[statusCol] === "Approved")
    .map(r => ({ id: r[0], name: r[2], businessName: r[3] }));
}

// addProduct: "store owner" override — pick any approved seller from a dropdown
function addProduct(password, product) {
  if (password !== SELLER_PASSWORD) {
    return { success: false, message: "Incorrect owner password." };
  }
  if (!product.sellerId) {
    return { success: false, message: "Select which approved vendor this listing belongs to." };
  }
  return createProductRow_(product.sellerId, product);
}

// addProductAsSeller: individual seller's own dashboard — no vendor picker needed
function addProductAsSeller(email, password, product) {
  const auth = authenticateSeller_(email, password);
  if (!auth.success) return auth;
  return createProductRow_(auth.seller.id, product);
}

function createProductRow_(sellerId, product) {
  if (!product.title || !product.price || !product.stock) {
    return { success: false, message: "Title, price and stock are required." };
  }
  createSheetsIfMissing_();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PRODUCTS_SHEET);
  const id = "P" + new Date().getTime();

  const sellers = getApprovedSellers();
  const seller = sellers.find(s => s.id === sellerId);
  if (!seller) return { success: false, message: "Seller is not an approved vendor." };

  let imageUrls = [];
  if (product.images && product.images.length) {
    product.images.forEach(img => {
      try {
        imageUrls.push(saveFileToDrive_(img.base64, img.mime, product.title, "Planet of Gifts - Product Images"));
      } catch (err) { /* skip failed image, continue with others */ }
    });
  }
  let videoUrl = "";
  if (product.video && product.video.base64) {
    try {
      videoUrl = saveFileToDrive_(product.video.base64, product.video.mime, product.title + "-video", "Planet of Gifts - Product Videos");
    } catch (err) { /* skip if video upload fails */ }
  }

  sheet.appendRow([id, sellerId, seller.name, product.title, product.category || "General",
    Number(product.price), Number(product.stock), product.desc || "", imageUrls.join("|"), videoUrl]);
  return { success: true, id: id, imageUrls: imageUrls, videoUrl: videoUrl };
}

function saveFileToDrive_(base64Data, mimeType, title, folderName) {
  const folder = getOrCreateFolder_(folderName);
  const bytes = Utilities.base64Decode(base64Data);
  const ext = mimeType.indexOf("video") === 0 ? ".mp4" : ".jpg";
  const blob = Utilities.newBlob(bytes, mimeType, title.replace(/[^a-z0-9]/gi, "_") + "_" + new Date().getTime() + ext);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return "https://drive.google.com/uc?export=view&id=" + file.getId();
}

function getOrCreateFolder_(name) {
  const folders = DriveApp.getFoldersByName(name);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(name);
}

// ---------- SELLER REGISTRATION ----------
function registerSeller(sellerData) {
  if (!sellerData.sellerName || !sellerData.businessName || !sellerData.email || !sellerData.contact || !sellerData.address) {
    return { success: false, message: "Please fill in all required seller details." };
  }
  createSheetsIfMissing_();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SELLERS_SHEET);

  const existing = sheet.getDataRange().getValues();
  const emailCol = colIndex_(SELLER_HEADERS, "Email") - 1;
  if (existing.slice(1).some(r => String(r[emailCol]).toLowerCase() === sellerData.email.toLowerCase())) {
    return { success: false, message: "This email is already registered. Try logging in instead, or contact us if you're waiting on approval." };
  }

  const id = "S" + new Date().getTime();
  sheet.appendRow([
    id, new Date(), sellerData.sellerName, sellerData.businessName, sellerData.email, sellerData.contact,
    sellerData.address, sellerData.accountHolder || "", sellerData.accountNumber || "",
    sellerData.ifsc || "", sellerData.bankName || "", sellerData.upiId || "", "Pending", "", "", ""
  ]);

  try {
    MailApp.sendEmail({
      to: ADMIN_EMAIL,
      subject: "New Seller Registration - " + sellerData.businessName,
      htmlBody:
        "<h3>New seller registration request</h3>" +
        "<p><b>Seller Name:</b> " + escapeHtml_(sellerData.sellerName) + "<br>" +
        "<b>Business Name:</b> " + escapeHtml_(sellerData.businessName) + "<br>" +
        "<b>Email:</b> " + escapeHtml_(sellerData.email) + "<br>" +
        "<b>Contact:</b> " + escapeHtml_(sellerData.contact) + "<br>" +
        "<b>Address:</b> " + escapeHtml_(sellerData.address) + "<br>" +
        "<b>Account Holder:</b> " + escapeHtml_(sellerData.accountHolder || "-") + "<br>" +
        "<b>Account Number:</b> " + escapeHtml_(sellerData.accountNumber || "-") + "<br>" +
        "<b>IFSC:</b> " + escapeHtml_(sellerData.ifsc || "-") + "<br>" +
        "<b>Bank Name:</b> " + escapeHtml_(sellerData.bankName || "-") + "<br>" +
        "<b>UPI ID:</b> " + escapeHtml_(sellerData.upiId || "-") + "</p>" +
        "<p>Review and approve/reject this seller from the Admin Panel on your store.</p>"
    });
  } catch (err) { /* registration still succeeds even if email fails */ }

  return { success: true, id: id };
}

function verifyAdminPassword(password) {
  return password === ADMIN_PASSWORD;
}

// All sellers, any status — for the Admin Panel's "Sellers" tab
function getAllSellers(password) {
  if (password !== ADMIN_PASSWORD) return { success: false, message: "Incorrect admin password." };
  createSheetsIfMissing_();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SELLERS_SHEET);
  const data = sheet.getDataRange().getValues();
  const list = data.slice(1).filter(r => r[0]).map(r => ({
    id: r[0], timestamp: r[1], sellerName: r[2], businessName: r[3], email: r[4],
    contact: r[5], address: r[6], accountHolder: r[7], accountNumber: r[8],
    ifsc: r[9], bankName: r[10], upiId: r[11], status: r[12], rejectionReason: r[13]
  })).reverse();
  return { success: true, sellers: list };
}

function updateSellerStatus(password, sellerId, newStatus, reason) {
  if (password !== ADMIN_PASSWORD) return { success: false, message: "Incorrect admin password." };
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SELLERS_SHEET);
  const data = sheet.getDataRange().getValues();
  const idCol = colIndex_(SELLER_HEADERS, "Seller ID");
  const statusCol = colIndex_(SELLER_HEADERS, "Status");
  const reasonCol = colIndex_(SELLER_HEADERS, "Rejection Reason");
  const pwdCol = colIndex_(SELLER_HEADERS, "Login Password");
  const approvedAtCol = colIndex_(SELLER_HEADERS, "Approved At");
  const emailCol = colIndex_(SELLER_HEADERS, "Email") - 1;
  const nameCol = colIndex_(SELLER_HEADERS, "Seller Name") - 1;
  const businessCol = colIndex_(SELLER_HEADERS, "Business Name") - 1;

  for (let i = 1; i < data.length; i++) {
    if (data[i][idCol - 1] === sellerId) {
      const row = i + 1;
      sheet.getRange(row, statusCol).setValue(newStatus);
      if (reason) sheet.getRange(row, reasonCol).setValue(reason);

      if (newStatus === "Approved") {
        let loginPassword = data[i][pwdCol - 1];
        if (!loginPassword) {
          loginPassword = generatePassword_();
          sheet.getRange(row, pwdCol).setValue(loginPassword);
        }
        sheet.getRange(row, approvedAtCol).setValue(new Date());

        try {
          MailApp.sendEmail({
            to: data[i][emailCol],
            subject: "You're approved to sell on Planet of Gifts and Toys!",
            htmlBody:
              "<h3>Welcome, " + escapeHtml_(data[i][nameCol]) + "!</h3>" +
              "<p>Your seller account for <b>" + escapeHtml_(data[i][businessCol]) + "</b> has been approved. " +
              "You can now log in to your Seller Dashboard and start creating listings.</p>" +
              "<p><b>Login email:</b> " + escapeHtml_(data[i][emailCol]) + "<br>" +
              "<b>Login password:</b> " + escapeHtml_(loginPassword) + "</p>" +
              "<p>Please keep this password safe. You can share it with your team but avoid sending it publicly.</p>"
          });
        } catch (err) { /* approval still succeeds even if email fails */ }
      }
      return { success: true };
    }
  }
  return { success: false, message: "Seller not found." };
}

function generatePassword_() {
  const chars = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"; // no ambiguous chars (0/O, 1/I)
  let pwd = "";
  for (let i = 0; i < 8; i++) pwd += chars.charAt(Math.floor(Math.random() * chars.length));
  return pwd;
}

// ---------- SELLER DASHBOARD (individual login) ----------
function sellerLogin(email, password) {
  const auth = authenticateSeller_(email, password);
  if (!auth.success) return auth;
  return { success: true, seller: auth.seller };
}

function authenticateSeller_(email, password) {
  if (!email || !password) return { success: false, message: "Enter your email and password." };
  createSheetsIfMissing_();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SELLERS_SHEET);
  const data = sheet.getDataRange().getValues();
  const emailCol = colIndex_(SELLER_HEADERS, "Email") - 1;
  const pwdCol = colIndex_(SELLER_HEADERS, "Login Password") - 1;
  const statusCol = colIndex_(SELLER_HEADERS, "Status") - 1;
  const idCol = 0, nameCol = 2, businessCol = 3;

  const row = data.slice(1).find(r => String(r[emailCol]).toLowerCase() === String(email).toLowerCase());
  if (!row) return { success: false, message: "No seller account found for this email." };
  if (row[statusCol] !== "Approved") return { success: false, message: "Your seller account is not approved yet (status: " + row[statusCol] + ")." };
  if (String(row[pwdCol]) !== String(password)) return { success: false, message: "Incorrect password." };

  return { success: true, seller: { id: row[idCol], name: row[nameCol], businessName: row[businessCol], email: row[emailCol] } };
}

function getSellerListings(email, password) {
  const auth = authenticateSeller_(email, password);
  if (!auth.success) return auth;
  const products = getProducts().filter(p => p.sellerId === auth.seller.id);
  return { success: true, products: products };
}

function getSellerOrders(email, password) {
  const auth = authenticateSeller_(email, password);
  if (!auth.success) return auth;
  const sellerId = auth.seller.id;

  createSheetsIfMissing_();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ORDERS_SHEET);
  const data = sheet.getDataRange().getValues();
  const sellerIdsCol = colIndex_(ORDER_HEADERS, "Seller IDs") - 1;
  const itemsJsonCol = colIndex_(ORDER_HEADERS, "Items JSON") - 1;

  const matching = data.slice(1).filter(r => r[1] && String(r[sellerIdsCol]).split(",").indexOf(sellerId) !== -1);

  const orders = matching.map(r => {
    let myItems = [];
    try {
      const allItems = JSON.parse(r[itemsJsonCol] || "[]");
      myItems = allItems.filter(li => li.sellerId === sellerId);
    } catch (err) { /* ignore parse issues */ }
    const myTotal = myItems.reduce((s, li) => s + (li.lineTotal || 0), 0);
    return {
      timestamp: r[0], orderId: r[1], customerName: r[2], phone: r[3], address: r[4],
      myItems: myItems, myTotal: round2_(myTotal),
      paymentMode: r[13], paymentStatus: r[16], orderStatus: r[18]
    };
  }).reverse();

  return { success: true, orders: orders };
}

// ---------- PRICING ----------
function getAdvanceAmount_(grandTotal) {
  if (grandTotal < 299) return 30;
  if (grandTotal < 499) return 50;
  if (grandTotal < 999) return 90;
  if (grandTotal < 1499) return 150;
  if (grandTotal < 2000) return 190;
  return 250;
}

function calculateOrder(cartItems, paymentMode) {
  const products = getProducts();
  const map = {};
  products.forEach(p => map[p.id] = p);

  let subtotal = 0;
  const lineItems = [];
  cartItems.forEach(ci => {
    const p = map[ci.id];
    if (!p) return;
    const lineTotal = round2_(p.price * ci.qty);
    subtotal += lineTotal;
    lineItems.push({ id: p.id, title: p.title, price: p.price, qty: ci.qty, lineTotal: lineTotal, sellerId: p.sellerId, sellerName: p.sellerName });
  });
  subtotal = round2_(subtotal);

  const gst = round2_(subtotal * GST_RATE);
  const base = round2_(subtotal - gst);
  const shipping = subtotal < FREE_SHIPPING_MIN ? SHIPPING_CHARGE : 0;
  const grandTotal = round2_(subtotal + shipping);
  const advance = getAdvanceAmount_(grandTotal);

  let amountDueNow, remainingAmount;
  if (paymentMode === "Prepaid") {
    amountDueNow = grandTotal;
    remainingAmount = 0;
  } else {
    amountDueNow = advance;
    remainingAmount = round2_(grandTotal - advance);
  }

  return { lineItems, subtotal, base, gst, shipping, grandTotal, advance, paymentMode, amountDueNow, remainingAmount };
}

function round2_(n) { return Math.round(n * 100) / 100; }

// ---------- UPI QR ----------
function getUpiLink(amount, orderId) {
  const params = [
    "pa=" + encodeURIComponent(UPI_ID),
    "pn=" + encodeURIComponent(PAYEE_NAME),
    "am=" + encodeURIComponent(amount),
    "cu=INR",
    "tn=" + encodeURIComponent("Order " + orderId)
  ].join("&");
  return "upi://pay?" + params;
}

// ---------- ORDERS ----------
function placeOrder(orderInfo) {
  createSheetsIfMissing_();
  if (!orderInfo || !orderInfo.customer || !orderInfo.cartItems || !orderInfo.cartItems.length) {
    return { success: false, message: "Missing order details." };
  }
  const calc = calculateOrder(orderInfo.cartItems, orderInfo.paymentMode);
  if (calc.lineItems.length === 0) {
    return { success: false, message: "Cart items not found." };
  }

  const orderId = "ORD" + new Date().getTime();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ORDERS_SHEET);
  const itemsSummary = calc.lineItems.map(li => li.title + " x" + li.qty).join(", ");
  const itemsJson = JSON.stringify(calc.lineItems);
  const sellerIds = [...new Set(calc.lineItems.map(li => li.sellerId).filter(Boolean))].join(",");

  sheet.appendRow([
    new Date(), orderId, orderInfo.customer.name, orderInfo.customer.phone, orderInfo.customer.address,
    itemsSummary, itemsJson, sellerIds,
    calc.subtotal, calc.base, calc.gst, calc.shipping, calc.grandTotal,
    orderInfo.paymentMode, calc.amountDueNow, calc.remainingAmount,
    "Pending Verification", "", "Received", ""
  ]);

  reduceStock_(calc.lineItems);
  sendOrderEmails_(orderId, calc, orderInfo);

  const upiLink = getUpiLink(calc.amountDueNow, orderId);
  return { success: true, orderId: orderId, calc: calc, upiLink: upiLink };
}

function reduceStock_(lineItems) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PRODUCTS_SHEET);
  const data = sheet.getDataRange().getValues();
  lineItems.forEach(li => {
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === li.id) {
        const rowIndex = i + 1;
        const currentStock = Number(data[i][6]);
        sheet.getRange(rowIndex, 7).setValue(Math.max(currentStock - li.qty, 0));
        break;
      }
    }
  });
}

function restoreStock_(lineItems) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PRODUCTS_SHEET);
  const data = sheet.getDataRange().getValues();
  lineItems.forEach(li => {
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === li.id) {
        const rowIndex = i + 1;
        const currentStock = Number(data[i][6]);
        sheet.getRange(rowIndex, 7).setValue(currentStock + li.qty);
        break;
      }
    }
  });
}

function sendOrderEmails_(orderId, calc, orderInfo) {
  const itemsHtml = calc.lineItems.map(li => "&bull; " + escapeHtml_(li.title) + " x" + li.qty + " — Rs " + li.lineTotal).join("<br>");
  const customerHtml =
    "<b>Customer:</b> " + escapeHtml_(orderInfo.customer.name) + "<br>" +
    "<b>Phone:</b> " + escapeHtml_(orderInfo.customer.phone) + "<br>" +
    "<b>Address:</b> " + escapeHtml_(orderInfo.customer.address) + "<br><br>" +
    "<b>Items:</b><br>" + itemsHtml + "<br><br>" +
    "<b>Grand Total:</b> Rs " + calc.grandTotal + "<br>" +
    "<b>Payment Mode:</b> " + calc.paymentMode + "<br>" +
    "<b>Amount To Pay Now:</b> Rs " + calc.amountDueNow + "<br>" +
    "<b>Balance On Delivery:</b> Rs " + calc.remainingAmount;

  try {
    MailApp.sendEmail({
      to: ADMIN_EMAIL,
      subject: "New Order Received - " + orderId,
      htmlBody: "<h3>New order " + orderId + "</h3>" + customerHtml
    });
  } catch (err) { /* don't block order placement on email failure */ }

  const sellerIds = [...new Set(calc.lineItems.map(li => li.sellerId).filter(Boolean))];
  if (sellerIds.length === 0) return;
  const sellersSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SELLERS_SHEET);
  const sellerData = sellersSheet.getDataRange().getValues();
  const emailCol = colIndex_(SELLER_HEADERS, "Email") - 1;
  const idCol = colIndex_(SELLER_HEADERS, "Seller ID") - 1;

  sellerIds.forEach(sid => {
    const row = sellerData.find(r => r[idCol] === sid);
    if (!row || !row[emailCol]) return;
    const sellerItems = calc.lineItems.filter(li => li.sellerId === sid);
    const sellerItemsHtml = sellerItems.map(li => "&bull; " + escapeHtml_(li.title) + " x" + li.qty + " — Rs " + li.lineTotal).join("<br>");
    try {
      MailApp.sendEmail({
        to: row[emailCol],
        subject: "You've received a new order - " + orderId,
        htmlBody: "<h3>New order for your product(s)</h3>" +
          "<b>Your items in this order:</b><br>" + sellerItemsHtml + "<br><br>" +
          "<b>Customer:</b> " + escapeHtml_(orderInfo.customer.name) + "<br>" +
          "<b>Phone:</b> " + escapeHtml_(orderInfo.customer.phone) + "<br>" +
          "<b>Delivery Address:</b> " + escapeHtml_(orderInfo.customer.address) + "<br>" +
          "<b>Payment Mode:</b> " + calc.paymentMode +
          "<p>Log in to your Seller Dashboard to see this order under My Orders.</p>"
      });
    } catch (err) { /* skip on failure, don't block others */ }
  });
}

function escapeHtml_(str) {
  return String(str).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

// ---------- UTR SUBMISSION (customer self-service) ----------
function submitUtr(orderId, utr) {
  if (!orderId || !utr) return { success: false, message: "Order ID and UTR are required." };
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ORDERS_SHEET);
  const data = sheet.getDataRange().getValues();
  const idCol = colIndex_(ORDER_HEADERS, "Order ID") - 1;
  const utrCol = colIndex_(ORDER_HEADERS, "UTR / Transaction ID");
  const payStatusCol = colIndex_(ORDER_HEADERS, "Payment Status");
  for (let i = 1; i < data.length; i++) {
    if (data[i][idCol] === orderId) {
      const row = i + 1;
      sheet.getRange(row, utrCol).setValue(utr);
      sheet.getRange(row, payStatusCol).setValue("UTR Submitted - Verify");
      return { success: true };
    }
  }
  return { success: false, message: "Order not found." };
}

// ---------- ADMIN: ORDERS ----------
function getOrders(password, limit) {
  if (password !== ADMIN_PASSWORD) return { success: false, message: "Incorrect admin password." };
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ORDERS_SHEET);
  const data = sheet.getDataRange().getValues();
  const rows = data.slice(1).filter(r => r[1]);
  const orders = rows.map(r => ({
    timestamp: r[0], orderId: r[1], customerName: r[2], phone: r[3], address: r[4],
    items: r[5], subtotal: r[8], base: r[9], gst: r[10], shipping: r[11], grandTotal: r[12],
    paymentMode: r[13], amountDueNow: r[14], remaining: r[15], paymentStatus: r[16],
    utr: r[17], orderStatus: r[18], cancelReason: r[19]
  })).reverse();
  return { success: true, orders: limit ? orders.slice(0, limit) : orders };
}

function updateOrderStatus(password, orderId, newStatus, reason) {
  if (password !== ADMIN_PASSWORD) return { success: false, message: "Incorrect admin password." };
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ORDERS_SHEET);
  const data = sheet.getDataRange().getValues();
  const idCol = colIndex_(ORDER_HEADERS, "Order ID") - 1;
  const statusCol = colIndex_(ORDER_HEADERS, "Order Status");
  const reasonCol = colIndex_(ORDER_HEADERS, "Cancellation Reason");
  const itemsJsonCol = colIndex_(ORDER_HEADERS, "Items JSON") - 1;
  const prevStatusCol = colIndex_(ORDER_HEADERS, "Order Status") - 1;

  for (let i = 1; i < data.length; i++) {
    if (data[i][idCol] === orderId) {
      const row = i + 1;
      const prevStatus = data[i][prevStatusCol];
      sheet.getRange(row, statusCol).setValue(newStatus);
      sheet.getRange(row, reasonCol).setValue(newStatus === "Cancelled" ? (reason || "") : data[i][reasonCol - 1]);

      if (newStatus === "Cancelled" && prevStatus !== "Cancelled") {
        try {
          const items = JSON.parse(data[i][itemsJsonCol] || "[]");
          restoreStock_(items);
        } catch (err) { /* ignore restock failure */ }
      }
      return { success: true };
    }
  }
  return { success: false, message: "Order not found." };
}

function updatePaymentStatus(password, orderId, newPaymentStatus) {
  if (password !== ADMIN_PASSWORD) return { success: false, message: "Incorrect admin password." };
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ORDERS_SHEET);
  const data = sheet.getDataRange().getValues();
  const idCol = colIndex_(ORDER_HEADERS, "Order ID") - 1;
  const payCol = colIndex_(ORDER_HEADERS, "Payment Status");
  for (let i = 1; i < data.length; i++) {
    if (data[i][idCol] === orderId) {
      sheet.getRange(i + 1, payCol).setValue(newPaymentStatus);
      return { success: true };
    }
  }
  return { success: false, message: "Order not found." };
}

// ---------- PRODUCT EDIT / DELETE ----------
function findProductRow_(productId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PRODUCTS_SHEET);
  const data = sheet.getDataRange().getValues();
  const idCol = colIndex_(PRODUCT_HEADERS, "Product ID") - 1;
  for (let i = 1; i < data.length; i++) {
    if (data[i][idCol] === productId) return { sheet: sheet, rowIndex: i + 1, rowValues: data[i] };
  }
  return null;
}

function applyProductUpdate_(productId, updates) {
  const found = findProductRow_(productId);
  if (!found) return { success: false, message: "Product not found." };
  const sheet = found.sheet, row = found.rowIndex;

  if (updates.title !== undefined && updates.title !== "") sheet.getRange(row, colIndex_(PRODUCT_HEADERS, "Title")).setValue(updates.title);
  if (updates.category !== undefined && updates.category !== "") sheet.getRange(row, colIndex_(PRODUCT_HEADERS, "Category")).setValue(updates.category);
  if (updates.price !== undefined && updates.price !== "") sheet.getRange(row, colIndex_(PRODUCT_HEADERS, "Price (Rs)")).setValue(Number(updates.price));
  if (updates.stock !== undefined && updates.stock !== "") sheet.getRange(row, colIndex_(PRODUCT_HEADERS, "Stock")).setValue(Number(updates.stock));
  if (updates.desc !== undefined) sheet.getRange(row, colIndex_(PRODUCT_HEADERS, "Description")).setValue(updates.desc);

  if (updates.images && updates.images.length) {
    const urls = [];
    updates.images.forEach(img => {
      try { urls.push(saveFileToDrive_(img.base64, img.mime, updates.title || "product", "Planet of Gifts - Product Images")); }
      catch (err) { /* skip failed image */ }
    });
    if (urls.length) sheet.getRange(row, colIndex_(PRODUCT_HEADERS, "Image URLs")).setValue(urls.join("|"));
  }
  if (updates.video && updates.video.base64) {
    try {
      const url = saveFileToDrive_(updates.video.base64, updates.video.mime, (updates.title || "product") + "-video", "Planet of Gifts - Product Videos");
      sheet.getRange(row, colIndex_(PRODUCT_HEADERS, "Video URL")).setValue(url);
    } catch (err) { /* skip if video upload fails */ }
  }
  if (updates.removeVideo) {
    sheet.getRange(row, colIndex_(PRODUCT_HEADERS, "Video URL")).setValue("");
  }
  return { success: true };
}

function deleteProductRow_(productId) {
  const found = findProductRow_(productId);
  if (!found) return { success: false, message: "Product not found." };
  found.sheet.deleteRow(found.rowIndex);
  return { success: true };
}

// Seller editing/deleting their OWN listing only
function updateProductAsSeller(email, password, productId, updates) {
  const auth = authenticateSeller_(email, password);
  if (!auth.success) return auth;
  const found = findProductRow_(productId);
  if (!found) return { success: false, message: "Product not found." };
  const sellerIdCol = colIndex_(PRODUCT_HEADERS, "Seller ID") - 1;
  if (found.rowValues[sellerIdCol] !== auth.seller.id) return { success: false, message: "You can only edit your own listings." };
  return applyProductUpdate_(productId, updates);
}
function deleteProductAsSeller(email, password, productId) {
  const auth = authenticateSeller_(email, password);
  if (!auth.success) return auth;
  const found = findProductRow_(productId);
  if (!found) return { success: false, message: "Product not found." };
  const sellerIdCol = colIndex_(PRODUCT_HEADERS, "Seller ID") - 1;
  if (found.rowValues[sellerIdCol] !== auth.seller.id) return { success: false, message: "You can only delete your own listings." };
  return deleteProductRow_(productId);
}

// Admin editing/deleting ANY listing
function updateProductAsAdmin(password, productId, updates) {
  if (password !== ADMIN_PASSWORD) return { success: false, message: "Incorrect admin password." };
  return applyProductUpdate_(productId, updates);
}
function deleteProductAsAdmin(password, productId) {
  if (password !== ADMIN_PASSWORD) return { success: false, message: "Incorrect admin password." };
  return deleteProductRow_(productId);
}

// ---------- ONE-TIME MANUAL RUN: authorize the Gmail/MailApp scope ----------
// Select this function in the Apps Script editor's dropdown and click Run once.
// This forces the permission prompt for sending email BEFORE any customer/seller
// ever triggers an email from the live web app (where no prompt can be shown).
function sendTestEmail() {
  MailApp.sendEmail({
    to: ADMIN_EMAIL,
    subject: "Test email from Planet of Gifts and Toys",
    htmlBody: "If you're reading this, email sending is authorized and working correctly."
  });
}
