// Excel file data
let itemsData = [];
let selectedItems = [];

// Debounce helper for search
let searchDebounceTimeout;

// DOM elements
const excelFileInput = document.getElementById("excel-file");
const loadDefaultBtn = document.getElementById("load-default-btn");
const loadRateMasterBtn = document.getElementById("load-ratemaster-btn");
const searchInput = document.getElementById("search-input");
const searchBtn = document.getElementById("search-btn");
const fromIdInput = document.getElementById("from-id");
const toIdInput = document.getElementById("to-id");
const stickerTypeSelect = document.getElementById("sticker-type");
const printRangeBtn = document.getElementById("print-range-btn");
const itemGrid = document.getElementById("item-grid");
const selectedItemsContainer = document.getElementById(
  "selected-items-container"
);
const itemCountSpan = document.querySelector(".item-count");
const printBtn = document.getElementById("print-btn");
const resetBtn = document.getElementById("reset-btn");
const priceEditModal = document.getElementById("price-edit-modal");
const closePriceModal = document.getElementById("close-price-modal");
const cancelEditBtn = document.getElementById("cancel-edit-btn");
const confirmPrintBtn = document.getElementById("confirm-print-btn");
const priceEditContainer = document.getElementById("price-edit-container");
const printPreviewModal = document.getElementById("print-preview");
const closeModal = document.querySelector(".close");
const actualPrintBtn = document.getElementById("actual-print-btn");
const printContent = document.getElementById("print-content");

// Add product form elements
const showAddFormBtn = document.getElementById("show-add-form-btn");
const addProductForm = document.getElementById("add-product-form");
const newEancodeInput = document.getElementById("new-eancode");
const newItemIdInput = document.getElementById("new-item-id");
const newProductNameInput = document.getElementById("new-product-name");
const newMrpInput = document.getElementById("new-mrp");
const newSalePriceInput = document.getElementById("new-sale-price");
const saveProductBtn = document.getElementById("save-product-btn");
const cancelFormBtn = document.getElementById("cancel-form-btn");

// Event listeners
excelFileInput.addEventListener("change", handleFileUpload);
// loadDefaultBtn.addEventListener("click", loadDefaultCSV);
loadRateMasterBtn.addEventListener("click", loadRateMasterCSV);
searchInput.addEventListener("input", debounceSearchItems); // Real-time search
printRangeBtn.addEventListener("click", printRangeOfItems);
printBtn.addEventListener("click", showPriceEditModal);
resetBtn.addEventListener("click", resetSelectedItems);
closePriceModal.addEventListener("click", closePriceEditModalHandler);
cancelEditBtn.addEventListener("click", closePriceEditModalHandler);
confirmPrintBtn.addEventListener("click", confirmAndPrint);
closeModal.addEventListener(
  "click",
  () => (printPreviewModal.style.display = "none")
);
actualPrintBtn.addEventListener("click", () => window.print());
showAddFormBtn.addEventListener("click", showAddProductForm);
saveProductBtn.addEventListener("click", addNewProduct);
cancelFormBtn.addEventListener("click", hideAddProductForm);

// Initialize the app
document.addEventListener("DOMContentLoaded", function () {
  // Load default CSV on page load
  loadDefaultCSV();
});

// Handle Excel file upload
function handleFileUpload(e) {
  const file = e.target.files[0];
  if (!file) return;

  const fileExtension = file.name.split(".").pop().toLowerCase();

  if (fileExtension === "csv") {
    handleCSVFile(file);
  } else if (fileExtension === "xlsx" || fileExtension === "xls") {
    handleExcelFile(file);
  } else {
    alert("Please select a valid CSV or Excel file");
  }
}

// Handle CSV file
function handleCSVFile(file) {
  const reader = new FileReader();
  reader.onload = function (e) {
    const csv = e.target.result;
    itemsData = parseCSV(csv);
    displayItems(itemsData);
  };
  reader.readAsText(file);
}

// Handle Excel file
function handleExcelFile(file) {
  const reader = new FileReader();
  reader.onload = function (e) {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: "array" });

    // Assuming first sheet is the one we want
    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];

    // Convert to JSON
    itemsData = XLSX.utils.sheet_to_json(firstSheet);

    // Display all items initially
    displayItems(itemsData);
  };
  reader.readAsArrayBuffer(file);
}

// Parse CSV data
function parseCSV(csv) {
  const lines = csv.split("\n");
  const headers = [];
  const data = [];

  if (lines.length === 0) return data;

  // Parse headers
  const headerLine = lines[0];
  const headerParts = headerLine.split(",");
  for (let part of headerParts) {
    headers.push(part.trim().replace(/"/g, ""));
  }

  // Parse data rows
  for (let i = 1; i < lines.length; i++) {
    const line = lines[i].trim();
    if (line === "") continue;

    const values = line.split(",");
    const row = {};

    headers.forEach((header, index) => {
      let value = values[index] || "";
      // Remove quotes and trim
      value = value.trim().replace(/"/g, "");
      row[header] = value;
    });

    // Only add rows that have at least an ITEM_ID
    if (row.ITEM_ID && row.ITEM_ID.trim() !== "") {
      data.push(row);
    }
  }

  return data;
}

// Load default CSV file
function loadDefaultCSV() {
  fetch("itemmaster.csv")
    .then((response) => {
      if (!response.ok) {
        throw new Error("Could not load itemmaster.csv file");
      }
      return response.text();
    })
    .then((csv) => {
      itemsData = parseCSV(csv);
      displayItems(itemsData);
      // Only show alert when button is clicked, not on page load
      if (event && event.type === "click") {
        alert("Default ItemMaster.csv loaded successfully!");
      }
    })
    .catch((error) => {
      console.error("Error loading default CSV:", error);
      // Only show alert when button is clicked, not on page load
      if (event && event.type === "click") {
        alert(
          "Error loading default ItemMaster.csv file. Please upload a file manually."
        );
      }
    });
}

// Load RateMaster CSV file
function loadRateMasterCSV() {
  // Try to load the specific RateMaster file first
  fetch("RateMaster30072025.CSV")
    .then((response) => {
      if (!response.ok) {
        throw new Error("Could not load RateMaster30072025.CSV file");
      }
      return response.text();
    })
    .then((csv) => {
      itemsData = parseCSV(csv);
      displayItems(itemsData);
      alert(
        `RateMaster CSV loaded successfully! ${itemsData.length} items loaded.`
      );
      console.log("RateMaster CSV loaded:", itemsData.length, "items");
    })
    .catch((error) => {
      console.error("Error loading RateMaster CSV:", error);

      // Try to load itemmaster.csv as fallback
      fetch("itemmaster.csv")
        .then((response) => {
          if (!response.ok) {
            throw new Error("Could not load itemmaster.csv file either");
          }
          return response.text();
        })
        .then((csv) => {
          itemsData = parseCSV(csv);
          displayItems(itemsData);
          alert(
            `Fallback: ItemMaster CSV loaded successfully! ${itemsData.length} items loaded.`
          );
          console.log(
            "Fallback ItemMaster CSV loaded:",
            itemsData.length,
            "items"
          );
        })
        .catch((fallbackError) => {
          console.error("Error loading fallback CSV:", fallbackError);
          alert(
            "Error: Could not load RateMaster30072025.CSV or itemmaster.csv. Please make sure at least one of these files exists in the project folder, or upload a file manually."
          );
        });
    });
}

// Display items in the grid
function displayItems(items) {
  itemGrid.innerHTML = "";

  items.forEach((item, index) => {
    const itemCard = document.createElement("div");
    itemCard.className = "item-card";

    // Calculate the actual index in the full dataset
    const actualIndex = itemsData.indexOf(item) + 1;

    itemCard.innerHTML = `
            <div class="item-index">#${actualIndex}</div>
            <strong>${item.SHORT_NAME || "N/A"}</strong><br>
            <small>ID: ${item.ITEM_ID || "N/A"}</small><br>
            <small>MRP: ₹${item.MRP || "0"}</small>
        `;

    itemCard.addEventListener("click", () => selectItem(item));
    itemGrid.appendChild(itemCard);
  });
}

function debounceSearchItems() {
  clearTimeout(searchDebounceTimeout);
  searchDebounceTimeout = setTimeout(searchItems, 200);
}

function searchItems() {
  const searchTerm = searchInput.value.toLowerCase();
  if (!searchTerm) {
    displayItems(itemsData);
    return;
  }

  const filteredItems = itemsData.filter((item) => {
    return (
      (item.SHORT_NAME && item.SHORT_NAME.toLowerCase().includes(searchTerm)) ||
      (item.ITEM_ID &&
        item.ITEM_ID.toString().toLowerCase().includes(searchTerm)) ||
      (item.MAIN_EANCODE &&
        item.MAIN_EANCODE.toString().toLowerCase().includes(searchTerm))
    );
  });

  displayItems(filteredItems);
}

// Print range of items by product index
function printRangeOfItems() {
  const fromIndex = parseInt(fromIdInput.value.trim());
  const toIndex = parseInt(toIdInput.value.trim());

  if (!fromIndex || !toIndex || isNaN(fromIndex) || isNaN(toIndex)) {
    alert("Please enter valid index numbers for both From Index and To Index");
    return;
  }

  if (fromIndex < 1 || toIndex < 1) {
    alert("Index numbers must be 1 or greater");
    return;
  }

  if (fromIndex > toIndex) {
    alert("From Index must be less than or equal to To Index");
    return;
  }

  if (itemsData.length === 0) {
    alert("No items data loaded. Please load a CSV/Excel file first.");
    return;
  }

  // Check if index numbers are within the available data range
  const maxIndex = itemsData.length;
  if (fromIndex > maxIndex || toIndex > maxIndex) {
    alert(
      `Index numbers must be between 1 and ${maxIndex} (total available items)`
    );
    return;
  }

  // Get items in the specified index range (convert to 0-based index)
  const rangeItems = itemsData.slice(fromIndex - 1, toIndex);

  if (rangeItems.length === 0) {
    alert(`No items found in the range from index ${fromIndex} to ${toIndex}`);
    return;
  }

  if (rangeItems.length > 50) {
    const confirmPrint = confirm(
      `This will print ${rangeItems.length} items (index ${fromIndex} to ${toIndex}). This might take a while. Continue?`
    );
    if (!confirmPrint) return;
  }

  // Print the range items directly
  const stickerType = stickerTypeSelect.value;
  printRangeDirectly(rangeItems, stickerType);

  alert(
    `Range print completed for ${rangeItems.length} items (index ${fromIndex} to ${toIndex})`
  );
}

// Fallback print function without external template
function printWithInlineTemplate(items) {
  console.log("Using inline template for printing");

  let productBoxesHtml = "";

  items.forEach((item, itemIndex) => {
    const nameClass =
      item.SHORT_NAME && item.SHORT_NAME.length >= 30
        ? "product-name-sm"
        : "product-name";

    const discount =
      parseFloat(item.MRP || 0) - parseFloat(item.SALE_PRICE || 0);

    // Check if discount has decimal values to adjust font size
    const hasDecimal = discount % 1 !== 0;
    const discountFontSize = hasDecimal ? "6.5rem" : "8rem";
    if (discount > 0) {
      productBoxesHtml += `
         <div class="product-box">
                  <div class="product-discount" style="text-align: center; margin: 0; padding: 0;">
                    <div style="display: flex; align-items: flex-end; justify-content: center; position: relative; margin: 0;">
                      <span style="font-size: 2.5rem; margin-right: 2px; line-height: 1;">₹</span>
                      <span style="font-size: ${discountFontSize}; font-weight: bold; line-height: 0.8; margin: 0;">${
        discount || "0"
      }</span>
                      <span style="font-size: 1.5rem;">OFF</span>
                    </div>
                  </div>
                   <div class="${nameClass}" style="text-align: center; margin: 3mm 0 2mm 0; word-wrap: break-word;">${
        item.SHORT_NAME || "N/A"
      }</div>
                  <div style="width:100%;display:flex;align-items:center;justify-content:center;margin-top:auto;font-size:11pt;">
                    <span class="mrp-price" style="text-decoration: line-through;">MRP ₹${
                      item.MRP || "0"
                    }</span>
                    <span style="border-left:2px solid #000;height:1.2em;margin:0 8px;"></span>
                    <span class="sale-price">Mauli Mart Price ₹${
                      item.SALE_PRICE || "0"
                    }</span>
                  </div>
              </div>
    `;
    }
  });

  const fullHtml = `
    <!DOCTYPE html>
    <html>
    <head>
        <title>Product Labels</title>
        <style>
            @page {
                size: A4;
                margin: 0;
            }
            body {
                margin: 0;
                padding: 2mm;
                box-sizing: border-box;
                display: grid;
                grid-template-columns: 9.4cm 9.4cm;
                grid-template-rows: 5.6cm 5.6cm 5.6cm 5.6cm;
                gap: 2mm;
                justify-content: center;
                align-content: center;
                font-family: Arial, sans-serif;
            }
            .product-box {
                width: 9.35cm;
                height: 5.6cm;
                border: 5px solid #000;
                padding: 2mm;
                box-sizing: border-box;
                display: flex;
                flex-direction: column;
                justify-content: space-between;
                page-break-inside: avoid;
            }
            .product-name {
                font-size: 13pt;
                font-weight: bold;
                text-align: center;
                flex-grow: 1;
                display: flex;
                align-items: center;
                justify-content: center;
            }
            .product-name-sm {
                font-size: 10pt;
                font-weight: bold;
                text-align: center;
                flex-grow: 1;
                display: flex;
                align-items: center;
                justify-content: center;
            }
            .mrp-price {
                text-decoration: line-through;
                color: #000;
            }
            .sale-price {
                font-weight: bold;
                color: #000;
            }
        </style>
    </head>
    <body>
        ${productBoxesHtml}
    </body>
    </html>
  `;

  // Create a hidden iframe for printing
  const iframe = document.createElement("iframe");
  iframe.style.position = "absolute";
  iframe.style.left = "-9999px";
  document.body.appendChild(iframe);

  // Write the print content to the iframe
  const printDocument = iframe.contentWindow.document;
  printDocument.open();
  printDocument.write(fullHtml);
  printDocument.close();

  // Wait for content to load then print
  setTimeout(() => {
    console.log("Triggering print dialog with inline template");
    iframe.contentWindow.focus();
    iframe.contentWindow.print();
    document.body.removeChild(iframe);
  }, 500);
}

// Print range directly without price editing modal
function printRangeDirectly(
  itemsToPrint = selectedItems,
  stickerType = "discount"
) {
  console.log(
    "Starting printRangeDirectly with",
    itemsToPrint.length,
    "items",
    "Type:",
    stickerType
  );

  // Generate CSS and HTML content directly
  let productBoxesHtml = "";

  itemsToPrint.forEach((item, itemIndex) => {
    console.log(`Processing item ${itemIndex + 1}:`, item);

    // Check if SHORT_NAME is 30 or more characters
    const nameClass =
      item.SHORT_NAME && item.SHORT_NAME.length >= 30
        ? "product-name-sm"
        : "product-name";

    const discount =
      item.MRP && item.SALE_PRICE
        ? parseFloat(item.MRP) - parseFloat(item.SALE_PRICE)
        : 0;

    // Check if discount has decimal values to adjust font size class
    const hasDecimal = discount % 1 !== 0;
    const salePriceDigits = (item.SALE_PRICE || "0")
      .toString()
      .replace(/\./g, "").length;

    console.log(salePriceDigits);
    const discountSizeClass =
      discount > 999 || salePriceDigits > 4
        ? "discount-amount-sm"
        : discount > 99
        ? "discount-amount-medium"
        : hasDecimal
        ? "discount-amount-small"
        : "discount-amount-large";

    const priceSizeClass =
      item.SALE_PRICE > 999
        ? "price-amount-sm"
        : item.SALE_PRICE > 99
        ? "price-amount-medium"
        : hasDecimal
        ? "price-amount-small"
        : "price-amount-large";

    //  <div class="logo-container">
    //           <img src="mauliMart1.png" alt="Mauli Mart Logo" class="product-logo">
    //         </div>
    if (discount > 0 || stickerType === "price-only") {
      if (stickerType === "price-only") {
        // Price-only sticker - show only sale price
        productBoxesHtml += `
          <div class="product-box">
            <div class="logo-container">

            </div>
            <div class="product-discount">
              <div class="discount-container">
                <span class="discount-currency">₹</span>
                <span class="discount-amount ${priceSizeClass}">${
          item.SALE_PRICE || "0"
        }</span>
                <span class="only-text">Only</span>
              </div>
            </div>
            <div class="${nameClass} product-name-container">${
          item.SHORT_NAME || "N/A"
        }</div>
            <div class="price-container">
              <span class="mrp-price mrp-strikethrough">MRP ₹${
                item.MRP || "0"
              }</span>
             
             
            </div>
          </div>
        `;
      } else {
        // Discount sticker - show discount amount
        productBoxesHtml += `
          <div class="product-box">
            <div class="logo-container">

            </div>
            <div class="product-discount">
              <div class="discount-container">
                <span class="discount-currency">₹</span>
                <span class="discount-amount ${discountSizeClass}">${
          discount || "0"
        }</span>
                <span class="discount-text">OFF</span>
              </div>
            </div>
            <div class="${nameClass} product-name-container">${
          item.SHORT_NAME || "N/A"
        }</div>
            <div class="price-container">
              <span class="mrp-price mrp-strikethrough">MRP ₹${
                item.MRP || "0"
              }</span>
              <span class="price-separator"></span>
              <span class="sale-price">Mauli Mart Price ₹${
                item.SALE_PRICE || "0"
              }</span>
            </div>
          </div>
        `;
      }
    }
  });

  const fullHtml = `
    <!DOCTYPE html>
    <html>
    <head>
        <title>Product Labels</title>
        <style>
            @page {
                size: A4;
                margin: 0;
            }
            body {
                margin: 0;
                padding: 2mm;
                box-sizing: border-box;
                display: grid;
                grid-template-columns: 9.4cm 9.4cm;
                grid-template-rows: 5.6cm 5.6cm 5.6cm 5.6cm;
                gap: 2mm;
                justify-content: center;
                align-content: center;
                font-family: Arial, sans-serif;
            }
            .product-box {
                width: 9.35cm;
                height: 5.6cm;
                border: 5px solid #000;
                padding: 2mm;
                box-sizing: border-box;
                display: flex;
                flex-direction: column;
                justify-content: space-between;
                page-break-inside: avoid;
                position: relative;
            }
            .product-name {
                font-size: 13pt;
                font-weight: bold;
                text-align: center;
                flex-grow: 1;
                display: flex;
                align-items: center;
                justify-content: center;
            }
            .product-name-sm {
                font-size: 10pt;
                font-weight: bold;
                text-align: center;
                flex-grow: 1;
                display: flex;
                align-items: center;
                justify-content: center;
            }
            .mrp-price {
                text-decoration: line-through;
                color: #000;
            }
            .sale-price {
                font-weight: bold;
                color: #000;
                font-size:1.1rem
            }
            .product-discount {
                text-align: center;
                margin: 0;
                padding: 0;
            }
            .discount-container {
                display: flex;
                align-items: flex-end;
                justify-content: center;
                position: relative;
                margin: 0;
            }
            .discount-currency {
                font-size: 2.5rem;
                margin-right: 2px;
                line-height: 1;
            }
            .discount-amount {
                font-weight: bold;
                line-height: 0.8;
                margin: 0;
            }
                
            .discount-amount-large {
                font-size: 11rem;
            }
            .discount-amount-small {
                font-size: 8rem;
            }
            .discount-amount-sm {
                font-size: 7rem;
            }
            .discount-amount-medium {
                font-size: 10rem;
            }
            .discount-text {
                font-size: 1.5rem;
            }

            .price-amount-large {
                font-size: 10rem;
            }
            .price-amount-small {
                font-size: 7rem;
            }
            .price-amount-sm {
                font-size: 6rem;
            }
            .price-amount-medium {
                font-size: 9rem;
            }
            .price-text {
                font-size: 1.2rem;
            }


            .product-name-container {
                text-align: center;
                margin: 1mm 0 0mm 0;
                word-wrap: break-word;
            }
            .price-container {
                width: 100%;
                display: flex;
                align-items: center;
                justify-content: center;
                margin-top: auto;
                font-size: 11pt;
            }
            .price-separator {
                border-left: 2px solid #000;
                height: 1.2em;
                margin: 0 8px;
            }
            .mrp-strikethrough {
                text-decoration: line-through;
            }
            .logo-container {
                position: absolute;
                top: 0mm;
                right: 1mm;
                z-index: 10;
            }
            .product-logo {
                width: 16mm;
                height: 16mm;
                object-fit: contain;
                border-radius: 2px;
            }
        </style>
    </head>
    <body>
        ${productBoxesHtml}
    </body>
    </html>
  `;

  console.log("Generated HTML with class-based structure");

  // Create a hidden iframe for printing
  const iframe = document.createElement("iframe");
  iframe.style.position = "absolute";
  iframe.style.left = "-9999px";
  document.body.appendChild(iframe);

  // Write the print content to the iframe
  const printDocument = iframe.contentWindow.document;
  printDocument.open();
  printDocument.write(fullHtml);
  printDocument.close();

  // Wait for content to load then print
  setTimeout(() => {
    console.log("Triggering print dialog with class-based template");
    iframe.contentWindow.focus();
    iframe.contentWindow.print();
    document.body.removeChild(iframe);
  }, 500);
}

// Select an item
function selectItem(item) {
  // Check if already selected
  if (selectedItems.some((selected) => selected.ITEM_ID === item.ITEM_ID)) {
    alert("This item is already selected");
    return;
  }

  // Limit to 8 items
  if (selectedItems.length >= 10) {
    alert("You can select maximum 10 items");
    return;
  }

  selectedItems.push(item);
  updateSelectedItemsTable();

  // Enable print button if we have at least one item
  if (selectedItems.length > 0) {
    printBtn.disabled = false;
  }
}

// Update the selected items display
function updateSelectedItemsTable() {
  selectedItemsContainer.innerHTML = "";

  // Update item count
  itemCountSpan.textContent = `${selectedItems.length}/10`;

  selectedItems.forEach((item, index) => {
    const discount = (((item.MRP - item.SALE_PRICE) / item.MRP) * 100).toFixed(
      2
    );

    const itemDiv = document.createElement("div");
    itemDiv.className = "compact-item";
    itemDiv.innerHTML = `
      <div class="item-info">
        <div class="item-name">${item.SHORT_NAME || "N/A"}</div>
        <div class="item-details">
          ID: ${item.ITEM_ID || "N/A"} | MRP: ₹${item.MRP || "0"} | Sale: ₹${
      item.SALE_PRICE || "0"
    } | ${discount}% off
        </div>
      </div>
      <button class="remove-btn" data-index="${index}">×</button>
    `;

    selectedItemsContainer.appendChild(itemDiv);
  });

  // Add event listeners to remove buttons
  document.querySelectorAll(".remove-btn").forEach((btn) => {
    btn.addEventListener("click", function () {
      const index = parseInt(this.getAttribute("data-index"));
      selectedItems.splice(index, 1);
      updateSelectedItemsTable();

      // Disable print button if no items left
      if (selectedItems.length === 0) {
        printBtn.disabled = true;
      }
    });
  });
}

// Reset selected items
function resetSelectedItems() {
  if (selectedItems.length === 0) {
    alert("No items selected to reset");
    return;
  }

  const confirmReset = confirm(
    `Are you sure you want to remove all ${selectedItems.length} selected items?`
  );

  if (confirmReset) {
    selectedItems = [];
    updateSelectedItemsTable();

    // Disable print button
    printBtn.disabled = true;

    alert("All selected items have been cleared");
  }
}

// Show price edit modal before printing
function showPriceEditModal() {
  if (selectedItems.length === 0) {
    alert("Please select items first");
    return;
  }

  priceEditContainer.innerHTML = "";

  selectedItems.forEach((item, index) => {
    const itemDiv = document.createElement("div");
    itemDiv.className = "price-edit-item";

    const mrp = parseFloat(item.MRP) || 0;
    const salePrice = parseFloat(item.SALE_PRICE) || 0;
    const discount = mrp > 0 ? (((mrp - salePrice) / mrp) * 100).toFixed(1) : 0;

    itemDiv.innerHTML = `
      <div class="item-info">
        <div class="item-name">${item.SHORT_NAME || "N/A"}</div>
        <div class="item-id">ID: ${item.ITEM_ID || "N/A"}</div>
      </div>
      <div class="price-inputs">
        <div class="price-group">
          <label>MRP (₹)</label>
          <input type="number" 
                 class="mrp-input" 
                 data-index="${index}" 
                 value="${mrp}" 
                 min="0" 
                 step="0.01">
        </div>
        <div class="price-group">
          <label>Sale Price (₹)</label>
          <input type="number" 
                 class="sale-input" 
                 data-index="${index}" 
                 value="${salePrice}" 
                 min="0" 
                 step="0.01">
        </div>
        <div class="discount-display" data-index="${index}">
          ${discount}% OFF
        </div>
      </div>
    `;

    priceEditContainer.appendChild(itemDiv);
  });

  // Add event listeners for price inputs to update discount
  document.querySelectorAll(".mrp-input, .sale-input").forEach((input) => {
    input.addEventListener("input", updateDiscount);
  });

  priceEditModal.style.display = "block";
}

// Update discount display when prices change
function updateDiscount(e) {
  const index = e.target.getAttribute("data-index");
  const mrpInput = document.querySelector(`.mrp-input[data-index="${index}"]`);
  const saleInput = document.querySelector(
    `.sale-input[data-index="${index}"]`
  );
  const discountDisplay = document.querySelector(
    `.discount-display[data-index="${index}"]`
  );

  const mrp = parseFloat(mrpInput.value) || 0;
  const salePrice = parseFloat(saleInput.value) || 0;

  if (mrp > 0 && salePrice <= mrp) {
    const discount = (((mrp - salePrice) / mrp) * 100).toFixed(1);
    discountDisplay.textContent = `${discount}% OFF`;
    discountDisplay.style.backgroundColor = "#28a745";
  } else {
    discountDisplay.textContent = "Invalid";
    discountDisplay.style.backgroundColor = "#dc3545";
  }
}

// Close price edit modal
function closePriceEditModalHandler() {
  priceEditModal.style.display = "none";
}

// Confirm prices and proceed to print
function confirmAndPrint() {
  // Update selected items with new prices
  document.querySelectorAll(".price-edit-item").forEach((itemDiv, index) => {
    const mrpInput = itemDiv.querySelector(".mrp-input");
    const saleInput = itemDiv.querySelector(".sale-input");

    const newMrp = parseFloat(mrpInput.value) || 0;
    const newSalePrice = parseFloat(saleInput.value) || 0;

    // Validate prices
    if (newMrp <= 0 || newSalePrice < 0 || newSalePrice > newMrp) {
      alert(`Invalid prices for item: ${selectedItems[index].SHORT_NAME}`);
      return;
    }

    // Update the selected item with new prices
    selectedItems[index].MRP = newMrp;
    selectedItems[index].SALE_PRICE = newSalePrice;
  });

  // Update the sidebar display with new prices
  updateSelectedItemsTable();

  // Close modal and proceed to print
  closePriceEditModalHandler();
  showPrintPreview();
}

// Show print preview with specific template
function showPrintPreview() {
  console.log("Starting showPrintPreview with", selectedItems.length, "items");

  // Load the print template
  fetch("print-template.html")
    .then((response) => {
      if (!response.ok) {
        throw new Error(`HTTP error! status: ${response.status}`);
      }
      return response.text();
    })
    .then((templateHtml) => {
      console.log("Template loaded successfully");

      // Generate product boxes HTML
      let productBoxesHtml = "";

      selectedItems.forEach((item, itemIndex) => {
        console.log(`Processing item ${itemIndex + 1}:`, item.SHORT_NAME);

        // Check if SHORT_NAME is 30 or more characters
        const nameClass =
          item.SHORT_NAME && item.SHORT_NAME.length >= 30
            ? "product-name-sm"
            : "product-name";

        const discount =
          parseFloat(item.MRP || 0) - parseFloat(item.SALE_PRICE || 0);

        // Check if discount has decimal values to adjust font size
        const hasDecimal = discount % 1 !== 0;
        const discountFontSize = hasDecimal ? "6.5rem" : "8rem";
        if (discount > 0) {
          productBoxesHtml += `
  
          <div class="product-box">
            <div class="logo-container">

            </div>
            <div class="product-discount">
              <div class="discount-container">
                <span class="discount-currency">₹</span>
                <span class="discount-amount ${discountSizeClass}">${
            discount || "0"
          }</span>
                <span class="discount-text">OFF</span>
              </div>
            </div>
            <div class="${nameClass} product-name-container">${
            item.SHORT_NAME || "N/A"
          }</div>
            <div class="price-container">
              <span class="mrp-price mrp-strikethrough">MRP ₹${
                item.MRP || "0"
              }</span>
              <span class="price-separator"></span>
              <span class="sale-price">Mauli Mart Price ₹${
                item.SALE_PRICE || "0"
              }</span>
            </div>
          </div>
        `;
        }
      });

      console.log("Generated HTML length:", productBoxesHtml.length);

      // Insert product boxes into template
      const finalHtml = templateHtml.replace(
        "<!-- Product boxes will be dynamically inserted here -->",
        productBoxesHtml
      );

      console.log("Final HTML prepared, creating iframe");

      // Create a hidden iframe for printing
      const iframe = document.createElement("iframe");
      iframe.style.position = "absolute";
      iframe.style.left = "-9999px";
      document.body.appendChild(iframe);

      // Write the print content to the iframe
      const printDocument = iframe.contentWindow.document;
      printDocument.open();
      printDocument.write(finalHtml);
      printDocument.close();

      // Wait for content to load then print
      setTimeout(() => {
        console.log("Triggering print dialog");
        iframe.contentWindow.focus();
        iframe.contentWindow.print();
        document.body.removeChild(iframe);
      }, 500); // Increased timeout to 500ms
    })
    .catch((error) => {
      console.error("Error in showPrintPreview:", error);
      console.log("Falling back to inline template");
      printWithInlineTemplate(selectedItems);
    });
}

// Clear the add product form
function clearAddProductForm() {
  newEancodeInput.value = "";
  newItemIdInput.value = "";
  newProductNameInput.value = "";
  newMrpInput.value = "";
  newSalePriceInput.value = "";
}

// Generate next available item ID
function generateNextItemId() {
  if (itemsData.length === 0) {
    return "10001"; // Start from 10001 if no items exist
  }

  // Find the highest numeric item ID
  let maxId = 0;
  itemsData.forEach((item) => {
    const id = parseInt(item.ITEM_ID);
    if (!isNaN(id) && id > maxId) {
      maxId = id;
    }
  });

  // Return next ID
  return (maxId + 1).toString();
}

// Show add product form
function showAddProductForm() {
  // Generate and set the next item ID
  const nextId = generateNextItemId();
  newItemIdInput.value = nextId;

  // Show the form
  addProductForm.style.display = "block";
  showAddFormBtn.style.display = "none";

  // Focus on the first input field
  newEancodeInput.focus();
}

// Hide add product form
function hideAddProductForm() {
  // Hide the form and clear it
  addProductForm.style.display = "none";
  showAddFormBtn.style.display = "block";
  clearAddProductForm();
}

// Add new product to rate master
function addNewProduct() {
  // Get form values
  const eancode = newEancodeInput.value.trim();
  const itemId = newItemIdInput.value.trim(); // This is auto-generated
  const productName = newProductNameInput.value.trim();
  const mrp = parseFloat(newMrpInput.value.trim());
  const salePrice = parseFloat(newSalePriceInput.value.trim());

  // Validate required fields (no need to check itemId since it's auto-generated)
  if (!productName) {
    alert("Product Name is required");
    newProductNameInput.focus();
    return;
  }

  if (!mrp || mrp <= 0) {
    alert("Please enter a valid MRP");
    newMrpInput.focus();
    return;
  }

  if (!salePrice || salePrice < 0) {
    alert("Please enter a valid Sale Price");
    newSalePriceInput.focus();
    return;
  }

  if (salePrice > mrp) {
    alert("Sale Price cannot be greater than MRP");
    newSalePriceInput.focus();
    return;
  }

  // Check if item ID already exists (shouldn't happen with auto-generation, but safety check)
  const existingItem = itemsData.find((item) => item.ITEM_ID === itemId);
  if (existingItem) {
    // This shouldn't happen with auto-generation, but if it does, generate a new ID
    const newId = generateNextItemId();
    newItemIdInput.value = newId;
    alert(`Item ID conflict detected. New ID ${newId} has been assigned.`);
    return; // Let user review and submit again
  }

  // Create new product object
  const currentDate = new Date();
  const formattedDate = currentDate
    .toLocaleDateString("en-GB", {
      day: "2-digit",
      month: "short",
      year: "2-digit",
    })
    .replace(/ /g, "-")
    .toUpperCase();

  const formattedDateTime =
    currentDate.toLocaleDateString("en-GB", {
      day: "2-digit",
      month: "short",
      year: "numeric",
    }) +
    " " +
    currentDate.toLocaleTimeString("en-GB", {
      hour12: false,
    });

  const newProduct = {
    SITE_CODE: "ST01",
    MAIN_EANCODE: eancode || "",
    ITEM_ID: itemId,
    SHORT_NAME: productName,
    MRP: mrp,
    SALE_PRICE: salePrice,
    ST_DATE: formattedDate,
    END_DATE: "31-DEC-99",
    TRAN_USER_ID: "USER",
    TRAN_DATE: formattedDateTime,
  };

  // Add new item (no update logic needed since IDs are unique)
  itemsData.push(newProduct);
  alert(
    `Product "${productName}" has been added successfully with ID: ${itemId}`
  );

  // Refresh the display
  displayItems(itemsData);

  // Hide the form and clear it
  hideAddProductForm();

  // Generate and download updated CSV
  downloadUpdatedCSV();
}

// Generate CSV content from itemsData
function generateCSVContent() {
  // CSV Headers
  const headers = [
    "SITE_CODE",
    "MAIN_EANCODE",
    "ITEM_ID",
    "SHORT_NAME",
    "MRP",
    "SALE_PRICE",
    "ST_DATE",
    "END_DATE",
    "TRAN_USER_ID",
    "TRAN_DATE",
  ];

  let csvContent = headers.join(",") + "\n";

  // Add data rows
  itemsData.forEach((item) => {
    const row = [
      item.SITE_CODE || "",
      item.MAIN_EANCODE || "",
      item.ITEM_ID || "",
      `"${(item.SHORT_NAME || "").replace(/"/g, '""')}"`, // Escape quotes in product names
      item.MRP || "",
      item.SALE_PRICE || "",
      item.ST_DATE || "",
      item.END_DATE || "",
      item.TRAN_USER_ID || "",
      item.TRAN_DATE || "",
    ];
    csvContent += row.join(",") + "\n";
  });

  return csvContent;
}

// Download updated CSV file
function downloadUpdatedCSV() {
  try {
    const csvContent = generateCSVContent();
    const blob = new Blob([csvContent], { type: "text/csv;charset=utf-8;" });

    // Create download link
    const link = document.createElement("a");
    const url = URL.createObjectURL(blob);
    link.setAttribute("href", url);

    // Generate filename with current date
    const currentDate = new Date();
    const dateString = currentDate.toISOString().slice(0, 10).replace(/-/g, "");
    link.setAttribute("download", `RateMaster_${dateString}.csv`);

    // Trigger download
    link.style.visibility = "hidden";
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);

    console.log("CSV file downloaded successfully");
  } catch (error) {
    console.error("Error downloading CSV:", error);
    alert("Error downloading CSV file. Please try again.");
  }
}
