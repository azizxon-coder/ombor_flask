// Sotuv va kirim sahifalarida mahsulotni nomi yoki kodi bo'yicha tanlash.
(function () {
  var dataEl = document.getElementById('products-data');
  var input = document.getElementById('product_label');
  if (!dataEl || !input) return;

  var products = JSON.parse(dataEl.textContent);
  var byKey = {};
  products.forEach(function (p) {
    byKey[p.label.toLowerCase()] = p;
    if (p.code) byKey[p.code.toLowerCase()] = p;
  });

  var hidden = document.getElementById('product_id');
  var price = document.getElementById('price');
  var qty = document.getElementById('qty');
  var info = document.getElementById('stock_info');
  var last = null;

  function fmt(n) {
    return Number(n).toLocaleString('ru-RU', { maximumFractionDigits: 3 });
  }

  function pick() {
    var p = byKey[input.value.trim().toLowerCase()];
    if (!p) {
      hidden.value = '';
      info.textContent = '';
      last = null;
      return null;
    }
    hidden.value = p.id;
    info.textContent = 'Ombordagi qoldiq: ' + fmt(p.stock) + ' ' + p.unit;
    if (price && last !== p.id) {
      price.value = price.dataset.field === 'buy' ? p.buy_price : p.sell_price;
    }
    last = p.id;
    return p;
  }

  input.addEventListener('input', pick);
  input.addEventListener('change', function () {
    var p = pick();
    if (p) input.value = p.label;
  });
  // Shtrix-kod skaneri Enter bosadi: formani yubormasdan miqdorga o'tamiz.
  input.addEventListener('keydown', function (e) {
    if (e.key === 'Enter') {
      e.preventDefault();
      var p = pick();
      if (p) { input.value = p.label; if (qty) qty.focus(); }
    }
  });
  input.form.addEventListener('submit', function (e) {
    if (!hidden.value) {
      e.preventDefault();
      alert("Mahsulotni ro'yxatdan tanlang (nomini yozib, variantlardan birini bosing).");
      input.focus();
    }
  });
})();
