// DOM elements
const stickerForm = document.getElementById("sticker-form");
const productNameInput = document.getElementById("product-name");
const mrpInput = document.getElementById("mrp");
const salePriceInput = document.getElementById("sale-price");
const quantityInput = document.getElementById("quantity");
const discountTypeBtn = document.getElementById("discount-type");
const priceOnlyTypeBtn = document.getElementById("price-only-type");
const itemsListEl = document.getElementById("items-list");
const itemsCountEl = document.getElementById("items-count");
const printBtn = document.getElementById("print-btn");
const qtyHint = document.getElementById("qty-hint");

let selectedStickerType = "discount";
let items = [];
const MAX_STICKERS = 10;

stickerForm.addEventListener("submit", handleFormSubmit);
discountTypeBtn.addEventListener("click", () => setStickerType("discount"));
priceOnlyTypeBtn.addEventListener("click", () => setStickerType("price-only"));
printBtn.addEventListener("click", printAll);
quantityInput.addEventListener("input", updateQtyHint);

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

function usedStickers() {
  return items.reduce((sum, item) => sum + item.quantity, 0);
}

function remainingStickers() {
  return MAX_STICKERS - usedStickers();
}

function updateQtyHint() {
  const remaining = remainingStickers();
  quantityInput.max = remaining;
  if (remaining <= 0) {
    qtyHint.textContent = "No stickers remaining";
    qtyHint.classList.add("qty-hint-warn");
  } else {
    qtyHint.textContent = `${remaining} sticker${remaining === 1 ? "" : "s"} remaining`;
    qtyHint.classList.remove("qty-hint-warn");
  }
}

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

  const remaining = remainingStickers();
  if (quantity > remaining) {
    alert(`Only ${remaining} sticker${remaining === 1 ? "" : "s"} remaining. Reduce the quantity.`);
    quantityInput.value = remaining > 0 ? remaining : 1;
    return;
  }

  items.push({
    productName,
    mrp: mrp.toFixed(2),
    salePrice: salePrice.toFixed(2),
    quantity,
    stickerType: selectedStickerType,
  });

  renderItemsList();
  stickerForm.reset();
  setStickerType("discount");
  updateQtyHint();
  productNameInput.focus();
}

function removeItem(index) {
  items.splice(index, 1);
  renderItemsList();
  updateQtyHint();
}

function renderItemsList() {
  const used = usedStickers();
  itemsCountEl.textContent = `${used} / ${MAX_STICKERS} stickers`;
  printBtn.disabled = items.length === 0;

  if (items.length === 0) {
    itemsListEl.innerHTML = '<p class="empty-message">No items added yet</p>';
    return;
  }

  const totalStickers = items.reduce((sum, item) => sum + item.quantity, 0);

  itemsListEl.innerHTML =
    items
      .map(
        (item, index) => `
    <div class="item-card">
      <div class="item-info">
        <span class="item-name">${item.productName}</span>
        <span class="item-details">
          MRP: ₹${item.mrp} &nbsp;|&nbsp; Price: ₹${item.salePrice} &nbsp;|&nbsp;
          Qty: ${item.quantity} sticker${item.quantity > 1 ? "s" : ""} &nbsp;|&nbsp;
          ${item.stickerType === "discount" ? "Discount OFF" : "Price Only"}
        </span>
      </div>
      <button class="remove-btn" onclick="removeItem(${index})" title="Remove">✕</button>
    </div>
  `
      )
      .join("") +
    `<p class="total-stickers">Total stickers to print: <strong>${totalStickers}</strong></p>`;
}

function printAll() {
  if (items.length === 0) return;

  const allStickers = [];
  items.forEach((item) => {
    for (let i = 0; i < item.quantity; i++) {
      allStickers.push({
        SHORT_NAME: item.productName,
        MRP: item.mrp,
        SALE_PRICE: item.salePrice,
        stickerType: item.stickerType,
      });
    }
  });

  printStickers(allStickers);
}

function printStickers(items) {
  let productBoxesHtml = "";

  items.forEach((item) => {
    const nameClass =
      item.SHORT_NAME && item.SHORT_NAME.length >= 30
        ? "product-name-sm"
        : "product-name";

    const discount =
      parseFloat(item.MRP || 0) - parseFloat(item.SALE_PRICE || 0);
    const salePrice = parseFloat(item.SALE_PRICE || 0);

    if (item.stickerType === "discount") {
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
              <span class="discount-amount ${discountAmountClass}">${Math.round(discount)}</span>
              <span class="discount-text">OFF</span>
            </div>
          </div>
          <div class="${nameClass} product-name-container">${item.SHORT_NAME || "N/A"}</div>
          <div class="price-container">
            <span class="mrp-price mrp-strikethrough">MRP ₹${item.MRP || "0"}</span>
            <span class="price-separator"></span>
            <span class="sale-price">Mauli Mart Price ₹${item.SALE_PRICE || "0"}</span>
          </div>
        </div>
      `;
    } else {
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
              <span class="discount-amount ${priceAmountClass}">${Math.round(salePrice)}</span>
              <span class="discount-text">Only</span>
            </div>
          </div>
          <div class="${nameClass} product-name-container">${item.SHORT_NAME || "N/A"}</div>
          <div class="price-container" style="justify-content: center;">
            <span class="sale-price">Mauli Mart Price ₹${item.SALE_PRICE || "0"}</span>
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

  const printWindow = window.open("", "_blank");
  printWindow.document.write(fullHtml);
  printWindow.document.close();
  printWindow.focus();

  setTimeout(() => {
    printWindow.print();
  }, 500);
}

// initialise hint on page load
updateQtyHint();
