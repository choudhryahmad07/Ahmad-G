const CONFIG = {
  STORE_NAME: "AHMAD GROUP",
  OWNER_EMAIL: "ahmadgroupofficial@gmail.com",
  DELIVERY_CHARGE: 250,
  FREE_DELIVERY_FROM: 5000
};

function setup() {
  const props = PropertiesService.getScriptProperties();

  if (props.getProperty("SHEET_ID")) {
    return props.getProperty("SHEET_ID");
  }

  const ss = SpreadsheetApp.create("AHMAD GROUP Store Data");

  const products = ss.getSheets()[0];
  products.setName("Products");

  products.appendRow([
    "ID",
    "Name",
    "Price",
    "OldPrice",
    "Category",
    "Description",
    "Stock",
    "Images",
    "Video",
    "Active",
    "CreatedAt"
  ]);

  const orders = ss.insertSheet("Orders");

  orders.appendRow([
    "OrderID",
    "Date",
    "CustomerName",
    "Email",
    "Phone",
    "City",
    "Address",
    "Payment",
    "TransactionID",
    "ItemsJSON",
    "Subtotal",
    "Delivery",
    "Total",
    "Status"
  ]);

  const settings = ss.insertSheet("Settings");

  settings.appendRow(["Key", "Value"]);

  const defaultSettings = [
    ["jazzcashNumber", ""],
    ["jazzcashTitle", ""],
    ["bankName", ""],
    ["bankTitle", ""],
    ["bankAccount", ""],
    ["bankIban", ""]
  ];

  defaultSettings.forEach(function(row) {
    settings.appendRow(row);
  });

  props.setProperty("SHEET_ID", ss.getId());

  return ss.getId();
}


function doGet(e) {

  const action =
    e &&
    e.parameter &&
    e.parameter.action
      ? e.parameter.action
      : "ping";

  if (action === "products") {
    return jsonResponse({
      ok: true,
      products: getProducts()
    });
  }

  if (action === "settings") {
    return jsonResponse({
      ok: true,
      settings: getSettings()
    });
  }

  return jsonResponse({
    ok: true,
    service: "AHMAD GROUP",
    status: "online"
  });
}


function doPost(e) {

  try {

    const data = JSON.parse(
      (e.postData && e.postData.contents) || "{}"
    );

    if (data.action === "order") {
      return createOrder(data);
    }

    if (data.action === "saveProduct") {
      return saveProduct(data);
    }

    if (data.action === "deleteProduct") {
      return deleteProduct(data);
    }

    if (data.action === "saveSettings") {
      return saveSettings(data);
    }

    return jsonResponse({
      ok: false,
      error: "Unknown action"
    });

  } catch (error) {

    return jsonResponse({
      ok: false,
      error: String(error)
    });

  }
}


function getSpreadsheet() {

  const props =
    PropertiesService.getScriptProperties();

  let id = props.getProperty("SHEET_ID");

  if (!id) {
    id = setup();
  }

  return SpreadsheetApp.openById(id);
}


function getProducts() {

  const sheet =
    getSpreadsheet().getSheetByName("Products");

  const rows =
    sheet.getDataRange().getValues();

  return rows
    .slice(1)
    .filter(function(row) {
      return row[0];
    })
    .map(function(row) {

      return {
        id: String(row[0]),
        name: row[1],
        price: Number(row[2]),
        oldPrice: Number(row[3] || 0),
        category: row[4],
        description: row[5],
        stock: Number(row[6] || 0),

        images: String(row[7] || "")
          .split("|")
          .filter(Boolean),

        video: row[8] || "",
        active: row[9] !== false
      };

    });
}


function getSettings() {

  const sheet =
    getSpreadsheet().getSheetByName("Settings");

  const rows =
    sheet.getDataRange().getValues();

  const settings = {};

  rows.slice(1).forEach(function(row) {

    if (row[0]) {
      settings[row[0]] = row[1];
    }

  });

  return settings;
}


function saveProduct(product) {

  if (
    !product ||
    !product.name ||
    Number(product.price) <= 0
  ) {

    return jsonResponse({
      ok: false,
      error: "Product name and price are required."
    });

  }

  const sheet =
    getSpreadsheet().getSheetByName("Products");

  const id =
    String(product.id || Date.now());

  const rows =
    sheet.getDataRange().getValues();

  let existingRow = -1;

  for (
    let i = 1;
    i < rows.length;
    i++
  ) {

    if (
      String(rows[i][0]) === id
    ) {

      existingRow = i + 1;
      break;

    }

  }

  const rowData = [

    id,

    product.name,

    Number(product.price),

    Number(product.oldPrice || 0),

    product.category || "Clothes",

    product.description || "",

    Number(product.stock || 0),

    (product.images || []).join("|"),

    product.video || "",

    true,

    new Date()

  ];


  if (existingRow > 0) {

    sheet
      .getRange(
        existingRow,
        1,
        1,
        rowData.length
      )
      .setValues([rowData]);

  } else {

    sheet.appendRow(rowData);

  }


  return jsonResponse({

    ok: true,

    id: id

  });
}


function deleteProduct(data) {

  const sheet =
    getSpreadsheet().getSheetByName("Products");

  const rows =
    sheet.getDataRange().getValues();

  for (
    let i = 1;
    i < rows.length;
    i++
  ) {

    if (
      String(rows[i][0]) ===
      String(data.id)
    ) {

      sheet.deleteRow(i + 1);

      return jsonResponse({
        ok: true
      });

    }

  }

  return jsonResponse({

    ok: false,

    error: "Product not found."

  });
}


function saveSettings(data) {

  const sheet =
    getSpreadsheet().getSheetByName("Settings");

  const allowed = [

    "jazzcashNumber",
    "jazzcashTitle",

    "bankName",
    "bankTitle",
    "bankAccount",
    "bankIban"

  ];

  const settings =
    data.settings || {};

  const rows =
    sheet.getDataRange().getValues();


  allowed.forEach(function(key) {

    let found = false;

    for (
      let i = 1;
      i < rows.length;
      i++
    ) {

      if (rows[i][0] === key) {

        sheet
          .getRange(i + 1, 2)
          .setValue(settings[key] || "");

        found = true;

        break;

      }

    }

    if (!found) {

      sheet.appendRow([
        key,
        settings[key] || ""
      ]);

    }

  });


  return jsonResponse({

    ok: true

  });
}


function createOrder(order) {

  if (
    !order ||
    !order.orderId ||
    !order.name ||
    !order.phone ||
    !order.address
  ) {

    return jsonResponse({

      ok: false,

      error:
        "Customer name, phone and address are required."

    });

  }


  const sheet =
    getSpreadsheet().getSheetByName("Orders");


  const items =
    Array.isArray(order.items)
      ? order.items
      : [];


  const subtotal =
    Number(order.subtotal || 0);


  const delivery =
    subtotal >= CONFIG.FREE_DELIVERY_FROM
      ? 0
      : CONFIG.DELIVERY_CHARGE;


  const total =
    subtotal + delivery;


  sheet.appendRow([

    order.orderId,

    new Date(),

    order.name,

    order.email || "",

    order.phone,

    order.city || "",

    order.address,

    order.payment || "Cash on Delivery",

    order.transactionId || "",

    JSON.stringify(items),

    subtotal,

    delivery,

    total,

    "Pending"

  ]);


  const productLines =
    items.map(function(item) {

      return (
        item.name +
        " x " +
        item.qty +
        " — Rs. " +
        Number(
          item.price * item.qty
        ).toLocaleString()
      );

    }).join("\n");


  const ownerEmailBody =

`NEW AHMAD GROUP ORDER

Order ID: ${order.orderId}

Customer:
${order.name}

Email:
${order.email || "-"}

Phone:
${order.phone}

City:
${order.city || "-"}

Address:
${order.address}

Payment:
${order.payment || "Cash on Delivery"}

Transaction ID:
${order.transactionId || "-"}


PRODUCTS

${productLines}


Subtotal:
Rs. ${subtotal.toLocaleString()}

Delivery:
Rs. ${delivery.toLocaleString()}

TOTAL:
Rs. ${total.toLocaleString()}

Status:
Pending
`;


  MailApp.sendEmail({

    to: CONFIG.OWNER_EMAIL,

    subject:
      "AHMAD GROUP NEW ORDER — " +
      order.orderId,

    body:
      ownerEmailBody

  });


  // Customer confirmation email
  if (order.email) {

    const customerBody =

`Thank you for shopping with AHMAD GROUP.

Your order has been received.

Order ID:
${order.orderId}

Total:
Rs. ${total.toLocaleString()}

Payment:
${order.payment || "Cash on Delivery"}

Order Status:
Pending

We will contact you regarding your order.

AHMAD GROUP
03476660070
`;


    MailApp.sendEmail({

      to: order.email,

      subject:
        "AHMAD GROUP Order Confirmation — " +
        order.orderId,

      body:
        customerBody

    });

  }


  return jsonResponse({

    ok: true,

    orderId: order.orderId,

    subtotal: subtotal,

    delivery: delivery,

    total: total

  });

}


function jsonResponse(data) {

  return ContentService

    .createTextOutput(
      JSON.stringify(data)
    )

    .setMimeType(
      ContentService.MimeType.JSON
    );

}
