/*******************************************************
 * DEMO-ONLY MOCK BACKEND
 * ---------------------------------------------------
 * This file fakes google.script.run + every server
 * function from Code.gs, using in-memory arrays instead
 * of Google Sheets, so the ORIGINAL, UNMODIFIED
 * Index.html front-end can be previewed as a static
 * site (e.g. on GitHub Pages).
 *
 * Demo passwords (NOT your real ones):
 *   Store Owner password : demo123
 *   Admin password        : demo123
 * A demo seller is pre-approved:
 *   email: seller@example.com   password: demo123
 *******************************************************/
(function () {
  const GST_RATE = 0.18;
  const FREE_SHIPPING_MIN = 499;
  const SHIPPING_CHARGE = 70;
  const SELLER_PASSWORD = "demo123";
  const ADMIN_PASSWORD = "demo123";

  const round2 = n => Math.round(n * 100) / 100;
  const uid = p => p + Date.now() + Math.floor(Math.random() * 1000);

  // ---------- in-memory "sheets" ----------
  let products = [
    { id: "P1", sellerId: "S1", sellerName: "Aarav Toys Co.", title: "Glow-in-the-Dark Alien Plush", category: "Toys", price: 349, stock: 24, desc: "Soft plush alien that glows in the dark. Great gift for kids 3+.", images: [], videoUrl: "" },
    { id: "P2", sellerId: "S1", sellerName: "Aarav Toys Co.", title: "Space Explorer Building Blocks", category: "Toys", price: 799, stock: 12, desc: "120-piece rocket & space station block set.", images: [], videoUrl: "" },
    { id: "P3", sellerId: "S2", sellerName: "Gifting Galaxy", title: "Personalized Photo Mug", category: "Gifts", price: 299, stock: 40, desc: "Ceramic mug printed with your photo.", images: [], videoUrl: "" },
    { id: "P4", sellerId: "S2", sellerName: "Gifting Galaxy", title: "UFO Desk Lamp", category: "Space & Novelty", price: 899, stock: 8, desc: "USB-powered UFO lamp with 3 light modes.", images: [], videoUrl: "" }
  ];

  let sellers = [
    { id: "S1", timestamp: new Date().toISOString(), sellerName: "Aarav Sharma", businessName: "Aarav Toys Co.", email: "seller@example.com", contact: "9876500001", address: "MG Road, Noida", accountHolder: "Aarav Sharma", accountNumber: "1234567890", ifsc: "HDFC0001234", bankName: "HDFC Bank", upiId: "aarav@upi", status: "Approved", rejectionReason: "", loginPassword: "demo123" },
    { id: "S2", timestamp: new Date().toISOString(), sellerName: "Priya Mehta", businessName: "Gifting Galaxy", email: "priya@example.com", contact: "9876500002", address: "Sector 62, Noida", accountHolder: "Priya Mehta", accountNumber: "9876543210", ifsc: "ICIC0005678", bankName: "ICICI Bank", upiId: "priya@upi", status: "Approved", rejectionReason: "", loginPassword: "demo123" },
    { id: "S3", timestamp: new Date().toISOString(), sellerName: "Rohit Verma", businessName: "Rohit's Novelty Store", email: "rohit@example.com", contact: "9876500003", address: "Sector 18, Noida", accountHolder: "Rohit Verma", accountNumber: "1122334455", ifsc: "SBIN0004455", bankName: "SBI", upiId: "rohit@upi", status: "Pending", rejectionReason: "", loginPassword: "" }
  ];

  let orders = [];

  // ---------- helpers ----------
  function getAdvanceAmount(grandTotal) {
    if (grandTotal < 299) return 30;
    if (grandTotal < 499) return 50;
    if (grandTotal < 999) return 90;
    if (grandTotal < 1499) return 150;
    if (grandTotal < 2000) return 190;
    return 250;
  }

  function calculateOrder(cartItems, paymentMode) {
    const map = {};
    products.forEach(p => map[p.id] = p);
    let subtotal = 0;
    const lineItems = [];
    cartItems.forEach(ci => {
      const p = map[ci.id];
      if (!p) return;
      const lineTotal = round2(p.price * ci.qty);
      subtotal += lineTotal;
      lineItems.push({ id: p.id, title: p.title, price: p.price, qty: ci.qty, lineTotal, sellerId: p.sellerId, sellerName: p.sellerName });
    });
    subtotal = round2(subtotal);
    const gst = round2(subtotal * GST_RATE);
    const base = round2(subtotal - gst);
    const shipping = subtotal < FREE_SHIPPING_MIN ? SHIPPING_CHARGE : 0;
    const grandTotal = round2(subtotal + shipping);
    const advance = getAdvanceAmount(grandTotal);
    let amountDueNow, remainingAmount;
    if (paymentMode === "Prepaid") { amountDueNow = grandTotal; remainingAmount = 0; }
    else { amountDueNow = advance; remainingAmount = round2(grandTotal - advance); }
    return { lineItems, subtotal, base, gst, shipping, grandTotal, advance, paymentMode, amountDueNow, remainingAmount };
  }

  function authenticateSeller(email, password) {
    if (!email || !password) return { success: false, message: "Enter your email and password." };
    const row = sellers.find(s => s.email.toLowerCase() === String(email).toLowerCase());
    if (!row) return { success: false, message: "No seller account found for this email." };
    if (row.status !== "Approved") return { success: false, message: "Your seller account is not approved yet (status: " + row.status + ")." };
    if (String(row.loginPassword) !== String(password)) return { success: false, message: "Incorrect password." };
    return { success: true, seller: { id: row.id, name: row.sellerName, businessName: row.businessName, email: row.email } };
  }

  // ---------- mock server functions (mirrors Code.gs) ----------
  const API = {
    getProducts: () => products.map(p => ({ ...p })),

    verifySellerPassword: (password) => password === SELLER_PASSWORD,

    getApprovedSellers: () => sellers.filter(s => s.status === "Approved").map(s => ({ id: s.id, name: s.sellerName, businessName: s.businessName })),

    addProduct: (password, product) => {
      if (password !== SELLER_PASSWORD) return { success: false, message: "Incorrect owner password." };
      if (!product.sellerId) return { success: false, message: "Select which approved vendor this listing belongs to." };
      return API._createProductRow(product.sellerId, product);
    },

    addProductAsSeller: (email, password, product) => {
      const auth = authenticateSeller(email, password);
      if (!auth.success) return auth;
      return API._createProductRow(auth.seller.id, product);
    },

    _createProductRow: (sellerId, product) => {
      if (!product.title || !product.price || !product.stock) return { success: false, message: "Title, price and stock are required." };
      const seller = sellers.find(s => s.id === sellerId && s.status === "Approved");
      if (!seller) return { success: false, message: "Seller is not an approved vendor." };
      const id = uid("P");
      products.push({
        id, sellerId, sellerName: seller.businessName, title: product.title,
        category: product.category || "General", price: Number(product.price),
        stock: Number(product.stock), desc: product.desc || "",
        images: (product.images || []).map(() => "https://placehold.co/300x300?text=Demo+Image"),
        videoUrl: product.video ? "https://example.com/demo-video.mp4" : ""
      });
      return { success: true, id };
    },

    registerSeller: (sellerData) => {
      if (!sellerData.sellerName || !sellerData.businessName || !sellerData.email || !sellerData.contact || !sellerData.address) {
        return { success: false, message: "Please fill in all required seller details." };
      }
      if (sellers.some(s => s.email.toLowerCase() === sellerData.email.toLowerCase())) {
        return { success: false, message: "This email is already registered. Try logging in instead, or contact us if you're waiting on approval." };
      }
      const id = uid("S");
      sellers.push({
        id, timestamp: new Date().toISOString(), sellerName: sellerData.sellerName, businessName: sellerData.businessName,
        email: sellerData.email, contact: sellerData.contact, address: sellerData.address,
        accountHolder: sellerData.accountHolder || "", accountNumber: sellerData.accountNumber || "",
        ifsc: sellerData.ifsc || "", bankName: sellerData.bankName || "", upiId: sellerData.upiId || "",
        status: "Pending", rejectionReason: "", loginPassword: ""
      });
      return { success: true, id };
    },

    verifyAdminPassword: (password) => password === ADMIN_PASSWORD,

    getAllSellers: (password) => {
      if (password !== ADMIN_PASSWORD) return { success: false, message: "Incorrect admin password." };
      return { success: true, sellers: [...sellers].reverse() };
    },

    updateSellerStatus: (password, sellerId, newStatus, reason) => {
      if (password !== ADMIN_PASSWORD) return { success: false, message: "Incorrect admin password." };
      const row = sellers.find(s => s.id === sellerId);
      if (!row) return { success: false, message: "Seller not found." };
      row.status = newStatus;
      if (reason) row.rejectionReason = reason;
      if (newStatus === "Approved" && !row.loginPassword) row.loginPassword = "demo123";
      return { success: true };
    },

    sellerLogin: (email, password) => authenticateSeller(email, password),

    getSellerListings: (email, password) => {
      const auth = authenticateSeller(email, password);
      if (!auth.success) return auth;
      return { success: true, products: products.filter(p => p.sellerId === auth.seller.id) };
    },

    getSellerOrders: (email, password) => {
      const auth = authenticateSeller(email, password);
      if (!auth.success) return auth;
      const sellerId = auth.seller.id;
      const list = orders.filter(o => o.sellerIds.indexOf(sellerId) !== -1).map(o => {
        const myItems = o.itemsList.filter(li => li.sellerId === sellerId);
        const myTotal = round2(myItems.reduce((s, li) => s + li.lineTotal, 0));
        return { timestamp: o.timestamp, orderId: o.orderId, customerName: o.customerName, phone: o.phone, address: o.address, myItems, myTotal, paymentMode: o.paymentMode, paymentStatus: o.paymentStatus, orderStatus: o.orderStatus };
      }).reverse();
      return { success: true, orders: list };
    },

    calculateOrder: (cartItems, paymentMode) => calculateOrder(cartItems, paymentMode),

    getUpiLink: (amount, orderId) => {
      const params = ["pa=demo@upi", "pn=" + encodeURIComponent("Demo Store"), "am=" + encodeURIComponent(amount), "cu=INR", "tn=" + encodeURIComponent("Order " + orderId)].join("&");
      return "upi://pay?" + params;
    },

    placeOrder: (orderInfo) => {
      if (!orderInfo || !orderInfo.customer || !orderInfo.cartItems || !orderInfo.cartItems.length) return { success: false, message: "Missing order details." };
      const calc = calculateOrder(orderInfo.cartItems, orderInfo.paymentMode);
      if (calc.lineItems.length === 0) return { success: false, message: "Cart items not found." };
      const orderId = uid("ORD");
      const sellerIds = [...new Set(calc.lineItems.map(li => li.sellerId).filter(Boolean))];
      orders.push({
        timestamp: new Date().toISOString(), orderId, customerName: orderInfo.customer.name, phone: orderInfo.customer.phone,
        address: orderInfo.customer.address, items: calc.lineItems.map(li => li.title + " x" + li.qty).join(", "),
        itemsList: calc.lineItems, sellerIds, subtotal: calc.subtotal, base: calc.base, gst: calc.gst, shipping: calc.shipping,
        grandTotal: calc.grandTotal, paymentMode: calc.paymentMode, amountDueNow: calc.amountDueNow, remaining: calc.remainingAmount,
        paymentStatus: "Pending Verification", utr: "", orderStatus: "Received", cancelReason: ""
      });
      calc.lineItems.forEach(li => {
        const p = products.find(pp => pp.id === li.id);
        if (p) p.stock = Math.max(p.stock - li.qty, 0);
      });
      const upiLink = API.getUpiLink(calc.amountDueNow, orderId);
      return { success: true, orderId, calc, upiLink };
    },

    submitUtr: (orderId, utr) => {
      if (!orderId || !utr) return { success: false, message: "Order ID and UTR are required." };
      const o = orders.find(o => o.orderId === orderId);
      if (!o) return { success: false, message: "Order not found." };
      o.utr = utr; o.paymentStatus = "UTR Submitted - Verify";
      return { success: true };
    },

    getOrders: (password, limit) => {
      if (password !== ADMIN_PASSWORD) return { success: false, message: "Incorrect admin password." };
      const list = [...orders].reverse().map(o => ({
        timestamp: o.timestamp, orderId: o.orderId, customerName: o.customerName, phone: o.phone, address: o.address,
        items: o.items, subtotal: o.subtotal, base: o.base, gst: o.gst, shipping: o.shipping, grandTotal: o.grandTotal,
        paymentMode: o.paymentMode, amountDueNow: o.amountDueNow, remaining: o.remaining, paymentStatus: o.paymentStatus,
        utr: o.utr, orderStatus: o.orderStatus, cancelReason: o.cancelReason
      }));
      return { success: true, orders: limit ? list.slice(0, limit) : list };
    },

    updateOrderStatus: (password, orderId, newStatus, reason) => {
      if (password !== ADMIN_PASSWORD) return { success: false, message: "Incorrect admin password." };
      const o = orders.find(o => o.orderId === orderId);
      if (!o) return { success: false, message: "Order not found." };
      const prevStatus = o.orderStatus;
      o.orderStatus = newStatus;
      if (newStatus === "Cancelled") o.cancelReason = reason || "";
      if (newStatus === "Cancelled" && prevStatus !== "Cancelled") {
        o.itemsList.forEach(li => { const p = products.find(pp => pp.id === li.id); if (p) p.stock += li.qty; });
      }
      return { success: true };
    },

    updatePaymentStatus: (password, orderId, newPaymentStatus) => {
      if (password !== ADMIN_PASSWORD) return { success: false, message: "Incorrect admin password." };
      const o = orders.find(o => o.orderId === orderId);
      if (!o) return { success: false, message: "Order not found." };
      o.paymentStatus = newPaymentStatus;
      return { success: true };
    },

    updateProductAsSeller: (email, password, productId, updates) => {
      const auth = authenticateSeller(email, password);
      if (!auth.success) return auth;
      const p = products.find(pp => pp.id === productId);
      if (!p) return { success: false, message: "Product not found." };
      if (p.sellerId !== auth.seller.id) return { success: false, message: "You can only edit your own listings." };
      return API._applyUpdate(p, updates);
    },
    deleteProductAsSeller: (email, password, productId) => {
      const auth = authenticateSeller(email, password);
      if (!auth.success) return auth;
      const idx = products.findIndex(pp => pp.id === productId);
      if (idx === -1) return { success: false, message: "Product not found." };
      if (products[idx].sellerId !== auth.seller.id) return { success: false, message: "You can only delete your own listings." };
      products.splice(idx, 1);
      return { success: true };
    },
    updateProductAsAdmin: (password, productId, updates) => {
      if (password !== ADMIN_PASSWORD) return { success: false, message: "Incorrect admin password." };
      const p = products.find(pp => pp.id === productId);
      if (!p) return { success: false, message: "Product not found." };
      return API._applyUpdate(p, updates);
    },
    deleteProductAsAdmin: (password, productId) => {
      if (password !== ADMIN_PASSWORD) return { success: false, message: "Incorrect admin password." };
      const idx = products.findIndex(pp => pp.id === productId);
      if (idx === -1) return { success: false, message: "Product not found." };
      products.splice(idx, 1);
      return { success: true };
    },
    _applyUpdate: (p, updates) => {
      if (updates.title) p.title = updates.title;
      if (updates.category) p.category = updates.category;
      if (updates.price !== undefined && updates.price !== "") p.price = Number(updates.price);
      if (updates.stock !== undefined && updates.stock !== "") p.stock = Number(updates.stock);
      if (updates.desc !== undefined) p.desc = updates.desc;
      if (updates.images && updates.images.length) p.images = updates.images.map(() => "https://placehold.co/300x300?text=Demo+Image");
      if (updates.video && updates.video.base64) p.videoUrl = "https://example.com/demo-video.mp4";
      if (updates.removeVideo) p.videoUrl = "";
      return { success: true };
    }
  };

  // ---------- fake google.script.run ----------
  function makeRunner() {
    let successFn = null, failureFn = null;
    let proxy; // forward-declared so handler methods can return the Proxy itself
    const runner = {
      withSuccessHandler(fn) { successFn = fn; return proxy; },
      withFailureHandler(fn) { failureFn = fn; return proxy; }
    };
    proxy = new Proxy(runner, {
      get(target, prop) {
        if (prop in target) return target[prop];
        return function (...args) {
          setTimeout(() => {
            try {
              const fn = API[prop];
              if (typeof fn !== "function") throw new Error("Unknown demo function: " + prop);
              const result = fn(...args);
              if (successFn) successFn(result);
            } catch (err) {
              if (failureFn) failureFn(err); else console.error(err);
            }
          }, 250 + Math.random() * 200);
          return makeRunner(); // fresh chain for next call
        };
      }
    });
    return proxy;
  }

  window.google = { script: { run: makeRunner() } };
})();
