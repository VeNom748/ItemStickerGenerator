// DOM elements
const stickerForm = document.getElementById("sticker-form");
const productNameInput = document.getElementById("product-name");
const mrpInput = document.getElementById("mrp");
const salePriceInput = document.getElementById("sale-price");
const quantityInput = document.getElementById("quantity");
const discountTypeBtn = document.getElementById("discount-type");
const priceOnlyTypeBtn = document.getElementById("price-only-type");

let selectedStickerType = "discount"; // default type

// Event listeners
stickerForm.addEventListener("submit", handleFormSubmit);
discountTypeBtn.addEventListener("click", () => setStickerType("discount"));
priceOnlyTypeBtn.addEventListener("click", () => setStickerType("price-only"));

// Set sticker type
function setStickerType(type) {
  selectedStickerType = type;
  if (type === "discount") {
    discountTypeBtn.classList.add("active");
    priceOnlyTypeBtn.classList.remove("active");
  } else {
    priceOnlyTypeBtn.classList.add("active");
    discountTypeBtn.classList.remove("active");
  }
}

// Handle form submission
function handleFormSubmit(e) {
  e.preventDefault();

  const productName = productNameInput.value.trim();
  const mrp = parseFloat(mrpInput.value);
  const salePrice = parseFloat(salePriceInput.value);
  const quantity = parseInt(quantityInput.value);

  if (
    !productName ||
    isNaN(mrp) ||
    isNaN(salePrice) ||
    isNaN(quantity) ||
    quantity < 1
  ) {
    alert("Please fill in all fields correctly");
    return;
  }

  if (salePrice > mrp) {
    alert("Sale price cannot be greater than MRP");
    return;
  }

  // Create item object
  const item = {
    SHORT_NAME: productName,
    MRP: mrp.toFixed(2),
    SALE_PRICE: salePrice.toFixed(2),
  };

  // Create array with the item repeated by quantity
  const items = Array(quantity).fill(item);

  // Print the stickers
  printStickers(items, selectedStickerType);
}

// Print stickers function
function printStickers(items, stickerType = "discount") {
  let productBoxesHtml = "";

  items.forEach((item) => {
    const nameClass =
      item.SHORT_NAME && item.SHORT_NAME.length >= 30
        ? "product-name-sm"
        : "product-name";

    const discount =
      parseFloat(item.MRP || 0) - parseFloat(item.SALE_PRICE || 0);
    const salePrice = parseFloat(item.SALE_PRICE || 0);

    if (stickerType === "discount") {
      // Discount OFF sticker
      let discountAmountClass = "discount-amount-large";
      if (discount >= 1000) {
        discountAmountClass = "discount-amount-small";
      } else if (discount >= 100) {
        discountAmountClass = "discount-amount-medium";
      }

      productBoxesHtml += `
        <div class="product-box">
          <div class="product-discount">
            <div class="discount-container">
              <span class="discount-currency">₹</span>
              <span class="discount-amount ${discountAmountClass}">${Math.round(
        discount
      )}</span>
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
    } else {
      // Price Only sticker
      let priceAmountClass = "discount-amount-large";
      if (salePrice >= 1000) {
        priceAmountClass = "discount-amount-small";
      } else if (salePrice >= 100) {
        priceAmountClass = "discount-amount-medium";
      }

      productBoxesHtml += `
        <div class="product-box">
          <div class="product-discount">
            <div class="discount-container">
              <span class="discount-currency">₹</span>
              <span class="discount-amount ${priceAmountClass}">${Math.round(
        salePrice
      )}</span>
              <span class="discount-text">Only</span>
            </div>
          </div>
          <div class="${nameClass} product-name-container">${
        item.SHORT_NAME || "N/A"
      }</div>
          <div class="price-container" style="justify-content: center;">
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
          padding: 1mm;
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
        .discount-amount-medium {
          font-size: 10rem;
        }
        .discount-amount-small {
          font-size: 7.5rem;
        }
        .discount-text {
          font-size: 1.5rem;
        }
        .product-name-container {
          text-align: center;
          margin: 2mm 0 1mm 0;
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
      </style>
    </head>
    <body>
      ${productBoxesHtml}
    </body>
    </html>
  `;

  // Open new window and print
  const printWindow = window.open("", "_blank");
  printWindow.document.write(fullHtml);
  printWindow.document.close();
  printWindow.focus();

  // Wait for content to load, then print
  setTimeout(() => {
    printWindow.print();
  }, 500);
}
