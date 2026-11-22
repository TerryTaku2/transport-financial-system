/* Transport Fleet ERP — Client JS */

document.addEventListener('DOMContentLoaded', function () {

  // ── Feather icons ──
  if (typeof feather !== 'undefined') feather.replace();

  // ── Sidebar: remember scroll position across page loads, so navigating
  // to a link further down a section doesn't dump you back at the top on
  // the next page and force you to scroll down again to find it. ──
  var sidebar = document.getElementById('sidebar');
  if (sidebar) {
    var savedScroll = sessionStorage.getItem('sidebarScrollTop');
    if (savedScroll !== null) {
      sidebar.scrollTop = parseInt(savedScroll, 10) || 0;
    } else {
      var activeLink = sidebar.querySelector('.nav-item.active');
      if (activeLink) activeLink.scrollIntoView({ block: 'center' });
    }
    sidebar.addEventListener('scroll', function () {
      sessionStorage.setItem('sidebarScrollTop', sidebar.scrollTop);
    });
  }

  // ── Main content: remember scroll position across a form-submit page
  // reload. Recording an entry on a long list (Franchise Collections,
  // Daily/Weekly Income, etc.) POSTs and redirects back to the same page —
  // the browser starts that fresh page scrolled to the top, forcing a
  // rescroll down to keep working. Same idea as the sidebar scroll memory
  // above, but keyed to the page itself and only armed by a form submit
  // (not every navigation), so it doesn't fight the browser's own
  // back/forward scroll restoration on ordinary link clicks. ──
  var pageScrollKey = 'pageScrollTop:' + window.location.pathname;
  var savedPageScroll = sessionStorage.getItem(pageScrollKey);
  if (savedPageScroll !== null) {
    sessionStorage.removeItem(pageScrollKey);
    var restoreY = parseInt(savedPageScroll, 10) || 0;
    window.scrollTo(0, restoreY);
    // Re-apply after layout settles (icons/tables can still be reflowing).
    requestAnimationFrame(function () { window.scrollTo(0, restoreY); });
  }
  document.addEventListener('submit', function (e) {
    if (e.target && e.target.tagName === 'FORM') {
      try { sessionStorage.setItem('pageScrollTop:' + window.location.pathname, window.scrollY); } catch (_) {}
    }
  }, true);

  // ── Mobile nav: hamburger toggle + backdrop ──
  var sidebarToggle = document.getElementById('sidebarToggle');
  var sidebarOverlay = document.getElementById('sidebarOverlay');
  var mobileNavQuery = window.matchMedia('(max-width: 768px)');

  function openSidebar() {
    if (sidebar) sidebar.classList.add('open');
    if (sidebarOverlay) sidebarOverlay.classList.add('show');
    document.body.classList.add('sidebar-locked');
    if (sidebarToggle) sidebarToggle.setAttribute('aria-expanded', 'true');
  }
  function closeSidebar() {
    if (sidebar) sidebar.classList.remove('open');
    if (sidebarOverlay) sidebarOverlay.classList.remove('show');
    document.body.classList.remove('sidebar-locked');
    if (sidebarToggle) sidebarToggle.setAttribute('aria-expanded', 'false');
  }
  if (sidebarToggle) {
    sidebarToggle.addEventListener('click', function () {
      if (sidebar && sidebar.classList.contains('open')) closeSidebar();
      else openSidebar();
    });
  }
  if (sidebarOverlay) sidebarOverlay.addEventListener('click', closeSidebar);
  document.addEventListener('keydown', function (e) {
    if (e.key === 'Escape') closeSidebar();
  });
  if (sidebar) {
    sidebar.querySelectorAll('.nav-item').forEach(function (link) {
      link.addEventListener('click', function () {
        if (mobileNavQuery.matches) closeSidebar();
      });
    });
  }
  // Dropping below/above the mobile breakpoint (rotation, resize) shouldn't
  // leave the sidebar open+locked when the layout no longer needs a toggle.
  mobileNavQuery.addEventListener('change', function (e) {
    if (!e.matches) closeSidebar();
  });

  // ── Auto-dismiss flash alerts ──
  setTimeout(function () {
    document.querySelectorAll('.alert:not([data-persist])').forEach(function (el) {
      el.style.transition = 'opacity .4s';
      el.style.opacity = '0';
      setTimeout(() => el.remove(), 400);
    });
  }, 4500);

  // ── Maintenance log: auto-compute total ──
  var partsInput = document.getElementById('parts_cost');
  var laborInput = document.getElementById('labor_cost');
  var maintTotal = document.getElementById('maint_total_preview');
  function updateMaintTotal() {
    if (!partsInput || !laborInput || !maintTotal) return;
    var p = parseFloat(partsInput.value) || 0;
    var l = parseFloat(laborInput.value) || 0;
    maintTotal.textContent = '$' + (p + l).toFixed(2);
  }
  if (partsInput) partsInput.addEventListener('input', updateMaintTotal);
  if (laborInput) laborInput.addEventListener('input', updateMaintTotal);

  // ── Store purchase: auto-compute total ──
  var purQty  = document.getElementById('pur_qty');
  var purCost = document.getElementById('pur_cost');
  var purTotal = document.getElementById('pur_total_preview');
  function updatePurchaseTotal() {
    if (!purQty || !purCost || !purTotal) return;
    var q = parseFloat(purQty.value) || 0;
    var c = parseFloat(purCost.value) || 0;
    purTotal.textContent = '$' + (q * c).toFixed(2);
  }
  if (purQty)  purQty.addEventListener('input', updatePurchaseTotal);
  if (purCost) purCost.addEventListener('input', updatePurchaseTotal);

  // ── Store sale: prefill price/stock cap from selected part, auto-compute total ──
  var salePart  = document.getElementById('sale_part');
  var saleQty   = document.getElementById('sale_qty');
  var salePrice = document.getElementById('sale_price');
  var saleTotal = document.getElementById('sale_total_preview');
  var saleTotalPrice = document.getElementById('sale_total_price');
  var salePriceReq = document.getElementById('sale_price_req');
  var saleStockHint = document.getElementById('sale_stock_hint');
  function updateSaleTotal() {
    if (!saleQty || !salePrice || !saleTotal) return;
    // A manually entered Total Price overrides Unit Price x Quantity — the
    // preview just mirrors it directly, matching what the backend will do.
    if (saleTotalPrice && saleTotalPrice.value.trim() !== '') {
      saleTotal.textContent = '$' + (parseFloat(saleTotalPrice.value) || 0).toFixed(2);
      return;
    }
    var q = parseFloat(saleQty.value) || 0;
    var p = parseFloat(salePrice.value) || 0;
    saleTotal.textContent = '$' + (q * p).toFixed(2);
  }
  // Total Price and Unit Price are mutually exclusive — entering a Total
  // Price disables Unit Price (so it's neither required nor submitted,
  // and can't be left stale) until Total Price is cleared again.
  function onSaleTotalPriceChange() {
    if (!saleTotalPrice || !salePrice) return;
    var overriding = saleTotalPrice.value.trim() !== '';
    salePrice.disabled = overriding;
    salePrice.required = !overriding;
    if (salePriceReq) salePriceReq.style.display = overriding ? 'none' : '';
    updateSaleTotal();
  }
  function onSalePartChange() {
    if (!salePart) return;
    var opt = salePart.options[salePart.selectedIndex];
    var price = opt ? parseFloat(opt.getAttribute('data-price')) || 0 : 0;
    var stock = opt ? parseFloat(opt.getAttribute('data-stock')) || 0 : 0;
    if (salePrice && opt && opt.value) salePrice.value = price.toFixed(2);
    if (saleQty && opt && opt.value) saleQty.setAttribute('max', stock);
    if (saleStockHint) saleStockHint.textContent = opt && opt.value ? stock + ' in stock' : '';
    updateSaleTotal();
  }
  if (salePart)  salePart.addEventListener('change', onSalePartChange);
  if (saleQty)   saleQty.addEventListener('input', updateSaleTotal);
  if (salePrice) salePrice.addEventListener('input', updateSaleTotal);
  if (saleTotalPrice) saleTotalPrice.addEventListener('input', onSaleTotalPriceChange);

  // ── Store sale: hide the free-text Customer field once a company vehicle is picked ──
  var saleVehicle = document.getElementById('sale_vehicle');
  var saleCustomerGroup = document.getElementById('sale_customer_group');
  var saleCustomer = document.getElementById('sale_customer');
  function onSaleVehicleChange() {
    if (!saleVehicle || !saleCustomerGroup) return;
    var toVehicle = !!saleVehicle.value;
    saleCustomerGroup.style.display = toVehicle ? 'none' : '';
    if (toVehicle && saleCustomer) saleCustomer.value = '';
  }
  if (saleVehicle) saleVehicle.addEventListener('change', onSaleVehicleChange);

  // ── Multi-line entry forms (several expenses/parts/purchases/sales at once) ──
  initLineItems();

  // ── Confirm delete ──
  document.querySelectorAll('form[data-confirm]').forEach(function (form) {
    form.addEventListener('submit', function (e) {
      var msg = form.getAttribute('data-confirm') || 'Are you sure?';
      if (!confirm(msg)) e.preventDefault();
    });
  });

  // ── Dashboard charts ──
  initDashboardCharts();

  // ── Searchable driver/vehicle selects ──
  enhanceSearchableSelects();

  // ── Table scroll hints: fade the edge of any wide table that has more
  // columns off-screen, so a swipeable table doesn't look "complete" on a
  // narrow phone. Re-checked on scroll/resize since which edges are faded
  // depends on scroll position. ──
  document.querySelectorAll('.table-wrap').forEach(function (wrap) {
    function update() {
      wrap.classList.toggle('is-scrollable', wrap.scrollWidth > wrap.clientWidth + 1);
      wrap.classList.toggle('at-start', wrap.scrollLeft <= 1);
      wrap.classList.toggle('at-end', wrap.scrollLeft + wrap.clientWidth >= wrap.scrollWidth - 1);
    }
    update();
    wrap.addEventListener('scroll', update, { passive: true });
    window.addEventListener('resize', update);
  });

  // ── Install App (PWA) ──
  var installBtn = document.getElementById('installAppBtn');
  var iosBanner = document.getElementById('iosInstallBanner');
  var iosBannerClose = document.getElementById('iosInstallBannerClose');
  var isStandalone = window.matchMedia('(display-mode: standalone)').matches || window.navigator.standalone === true;
  // iPadOS Safari reports as desktop Safari (no "iPad" in the UA) — the
  // touch-point check below is the standard way to still catch it.
  var isIOS = /iphone|ipad|ipod/i.test(window.navigator.userAgent) ||
    (window.navigator.platform === 'MacIntel' && window.navigator.maxTouchPoints > 1);
  var deferredInstallPrompt = null;

  if (!isStandalone && installBtn) {
    // Chrome/Edge/Android fire this when the site qualifies as installable;
    // capturing it lets the button trigger the native prompt on demand
    // instead of the browser's own (easy to miss) address-bar icon.
    window.addEventListener('beforeinstallprompt', function (e) {
      e.preventDefault();
      deferredInstallPrompt = e;
      installBtn.style.display = '';
    });
    // Safari never fires beforeinstallprompt, so the button is shown
    // unconditionally on iOS and falls back to the instructions banner.
    if (isIOS) installBtn.style.display = '';

    window.addEventListener('appinstalled', function () {
      installBtn.style.display = 'none';
      deferredInstallPrompt = null;
    });

    installBtn.addEventListener('click', function () {
      if (deferredInstallPrompt) {
        deferredInstallPrompt.prompt();
        deferredInstallPrompt.userChoice.finally(function () { deferredInstallPrompt = null; });
      } else if (isIOS && iosBanner) {
        iosBanner.style.display = 'block';
      }
    });
  }
  if (iosBannerClose && iosBanner) {
    iosBannerClose.addEventListener('click', function () { iosBanner.style.display = 'none'; });
  }
});

// Turns every plain <select data-refdata="drivers|vehicles|franchise_vehicles">
// (or any <select data-searchable>) into a type-to-filter combobox, so a fleet with a long driver/vehicle list
// doesn't force scrolling through a native dropdown. The original <select> is
// kept in the DOM (invisible, overlaid) so form submission, `required`
// validation, and offline.js's repopulateSelects() all keep working exactly
// as before — this only changes how the value gets picked.
/* Multi-line entry: lets one form submit several items (Add Expense, store
   purchases/sales, Add Spare Part). Markup contract:

     <div data-line-items data-line-title="Part">
       <div data-lines>
         <div data-line>
           <span data-line-title></span>
           <button type="button" data-remove-line>Remove</button>
           <input data-field="quantity" name="quantity_0" data-default="">
           <span data-line-output></span>   (cleared on a new line)
         </div>
       </div>
       <button type="button" data-add-line>Add another</button>
     </div>

   "Add another" clones the first line with its values reset (inputs to
   their data-default, selects to the first option). Every [data-field] is
   renamed <field>_<index> so names stay contiguous after a removal —
   indexed rather than repeated names because offline.js flattens queued
   forms with Object.fromEntries (see form_line_suffixes() in app.py).
   Page scripts react through the bubbling events "line-added"
   (detail.line) and "lines-changed". */
function initLineItems() {
  document.querySelectorAll('[data-line-items]').forEach(function (wrap) {
    var list = wrap.querySelector('[data-lines]');
    if (!list) return;
    var addBtn = wrap.querySelector('[data-add-line]');
    var titlePrefix = wrap.getAttribute('data-line-title') || 'Item';

    function lines() { return list.querySelectorAll('[data-line]'); }

    function renumber() {
      var all = lines();
      all.forEach(function (line, idx) {
        line.querySelectorAll('[data-field]').forEach(function (f) {
          f.name = f.getAttribute('data-field') + '_' + idx;
        });
        var title = line.querySelector('[data-line-title]');
        if (title) title.textContent = titlePrefix + ' ' + (idx + 1);
        var rm = line.querySelector('[data-remove-line]');
        if (rm) rm.style.display = all.length > 1 ? '' : 'none';
      });
      wrap.dispatchEvent(new CustomEvent('lines-changed', { bubbles: true }));
    }

    list.addEventListener('click', function (e) {
      var rm = e.target.closest('[data-remove-line]');
      if (!rm || lines().length < 2) return;
      rm.closest('[data-line]').remove();
      renumber();
    });

    if (addBtn) addBtn.addEventListener('click', function () {
      var line = lines()[0].cloneNode(true);
      line.querySelectorAll('input:not([type="hidden"]), textarea').forEach(function (f) {
        f.value = f.getAttribute('data-default') || '';
        f.disabled = false;
      });
      line.querySelectorAll('select').forEach(function (s) { s.selectedIndex = 0; });
      line.querySelectorAll('[data-line-output]').forEach(function (o) { o.textContent = ''; });
      list.appendChild(line);
      renumber();
      wrap.dispatchEvent(new CustomEvent('line-added', { bubbles: true, detail: { line: line } }));
      if (typeof feather !== 'undefined') feather.replace();
      var first = line.querySelector('select, input:not([type="hidden"]), textarea');
      if (first) first.focus();
    });

    // offline.js resets the form after queueing it — drop the extra lines too.
    var form = wrap.closest('form');
    if (form) form.addEventListener('reset', function () {
      setTimeout(function () {
        lines().forEach(function (l, i) { if (i > 0) l.remove(); });
        renumber();
      }, 0);
    });

    renumber();
  });
}

function enhanceSearchableSelects() {
  document.querySelectorAll('select[data-refdata="drivers"], select[data-refdata="vehicles"], select[data-refdata="franchise_vehicles"], select[data-searchable]').forEach(function (select) {
    if (select.dataset.searchEnhanced) return;
    select.dataset.searchEnhanced = '1';
    buildSearchableSelect(select);
  });
}

function buildSearchableSelect(select) {
  var wrap = document.createElement('div');
  wrap.className = 'searchable-select';
  select.parentNode.insertBefore(wrap, select);

  var input = document.createElement('input');
  input.type = 'text';
  input.className = 'searchable-select-input';
  input.autocomplete = 'off';
  input.placeholder = 'Type to search…';
  wrap.appendChild(input);

  var clearBtn = document.createElement('button');
  clearBtn.type = 'button';
  clearBtn.className = 'searchable-select-clear';
  clearBtn.innerHTML = '&times;';
  clearBtn.setAttribute('aria-label', 'Clear selection');
  wrap.appendChild(clearBtn);

  var toggleBtn = document.createElement('button');
  toggleBtn.type = 'button';
  toggleBtn.className = 'searchable-select-toggle';
  toggleBtn.innerHTML = '&#9662;';
  toggleBtn.setAttribute('aria-label', 'Show all options');
  wrap.appendChild(toggleBtn);

  wrap.appendChild(select);
  select.classList.add('searchable-select-native');
  select.setAttribute('tabindex', '-1');

  var dropdown = document.createElement('div');
  dropdown.className = 'searchable-select-dropdown';
  wrap.appendChild(dropdown);

  var activeIndex = -1;
  var visibleOptions = [];

  function realOptions() {
    return Array.prototype.slice.call(select.options).filter(function (o) { return o.value !== ''; });
  }

  function labelFor(value) {
    var opt = Array.prototype.slice.call(select.options).filter(function (o) { return o.value === value; })[0];
    return opt ? opt.textContent : '';
  }

  function syncInputFromSelect() {
    input.value = select.value ? labelFor(select.value) : '';
    clearBtn.style.display = select.value ? '' : 'none';
  }

  function closeDropdown() {
    dropdown.style.display = 'none';
    activeIndex = -1;
  }

  function updateActive(rows) {
    rows.forEach(function (r, i) { r.classList.toggle('active', i === activeIndex); });
    if (activeIndex >= 0 && rows[activeIndex]) rows[activeIndex].scrollIntoView({ block: 'nearest' });
  }

  function renderDropdown(filter) {
    var q = (filter || '').trim().toLowerCase();
    dropdown.innerHTML = '';
    visibleOptions = realOptions().filter(function (o) {
      return !q || o.textContent.toLowerCase().indexOf(q) !== -1;
    });
    if (!visibleOptions.length) {
      var empty = document.createElement('div');
      empty.className = 'searchable-select-empty';
      empty.textContent = 'No matches';
      dropdown.appendChild(empty);
    } else {
      visibleOptions.forEach(function (o) {
        var row = document.createElement('div');
        row.className = 'searchable-select-option';
        row.textContent = o.textContent;
        row.addEventListener('mousedown', function (e) {
          e.preventDefault();
          selectValue(o.value);
        });
        dropdown.appendChild(row);
      });
    }
    activeIndex = -1;
    dropdown.style.display = 'block';
  }

  function selectValue(value) {
    select.value = value;
    select.dispatchEvent(new Event('change', { bubbles: true }));
    syncInputFromSelect();
    closeDropdown();
  }

  input.addEventListener('focus', function () { renderDropdown(''); });
  input.addEventListener('input', function () { renderDropdown(input.value); });
  input.addEventListener('keydown', function (e) {
    if (e.key === 'Escape') { closeDropdown(); syncInputFromSelect(); return; }
    if (dropdown.style.display === 'none') return;
    var rows = dropdown.querySelectorAll('.searchable-select-option');
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      activeIndex = Math.min(activeIndex + 1, rows.length - 1);
      updateActive(rows);
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      activeIndex = Math.max(activeIndex - 1, 0);
      updateActive(rows);
    } else if (e.key === 'Enter') {
      e.preventDefault();
      if (activeIndex >= 0 && visibleOptions[activeIndex]) selectValue(visibleOptions[activeIndex].value);
    }
  });

  clearBtn.addEventListener('click', function () {
    selectValue('');
    input.focus();
  });

  toggleBtn.addEventListener('mousedown', function (e) {
    e.preventDefault();
    if (dropdown.style.display === 'none' || !dropdown.style.display) {
      input.focus();
      renderDropdown(input.value === labelFor(select.value) ? '' : input.value);
    } else {
      closeDropdown();
      syncInputFromSelect();
    }
  });

  document.addEventListener('click', function (e) {
    if (!wrap.contains(e.target)) { closeDropdown(); syncInputFromSelect(); }
  });

  // offline.js rewrites select.options wholesale when refdata is refreshed
  // (see repopulateSelects in offline.js); pick up the new label + value.
  select.addEventListener('refdata-repopulated', syncInputFromSelect);

  syncInputFromSelect();
}

function initDashboardCharts() {
  var ctx7 = document.getElementById('chart7Days');
  if (ctx7 && typeof Chart !== 'undefined' && window.REVENUE_7DAYS) {
    var data = window.REVENUE_7DAYS;
    new Chart(ctx7, {
      type: 'line',
      data: {
        labels: data.map(d => d.date),
        datasets: [{
          label: 'Revenue (USD)',
          data: data.map(d => d.revenue),
          borderColor: '#16181a',
          backgroundColor: 'rgba(22,24,26,0.08)',
          borderWidth: 2.5,
          pointBackgroundColor: '#16181a',
          pointRadius: 4,
          fill: true,
          tension: 0.3,
        }]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: { legend: { display: false } },
        scales: {
          y: {
            beginAtZero: true,
            grid: { color: '#f1f5f9' },
            ticks: {
              callback: v => '$' + v.toLocaleString(),
              font: { size: 11 },
            }
          },
          x: {
            grid: { display: false },
            ticks: { font: { size: 11 } }
          }
        }
      }
    });
  }

  // Monthly revenue vs expenses
  var ctxMonthly = document.getElementById('chartMonthly');
  if (ctxMonthly && typeof Chart !== 'undefined') {
    fetch('/api/revenue/monthly')
      .then(r => r.json())
      .then(data => {
        new Chart(ctxMonthly, {
          type: 'bar',
          data: {
            labels: data.map(d => d.month),
            datasets: [
              {
                label: 'Revenue',
                data: data.map(d => d.revenue),
                backgroundColor: 'rgba(22,24,26,0.85)',
                borderRadius: 4,
              },
              {
                label: 'Expenses',
                data: data.map(d => d.expenses),
                backgroundColor: 'rgba(220,38,38,0.7)',
                borderRadius: 4,
              },
            ]
          },
          options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
              legend: { position: 'top', labels: { font: { size: 11 } } }
            },
            scales: {
              y: {
                beginAtZero: true,
                grid: { color: '#f1f5f9' },
                ticks: { callback: v => '$' + v.toLocaleString(), font: { size: 11 } }
              },
              x: { grid: { display: false }, ticks: { font: { size: 11 } } }
            }
          }
        });
      });
  }

  // Dashboard KPIs and these two charts share the same date-range filter
  // (set via window.DASHBOARD_DATE_FROM/TO in dashboard.html) so the
  // breakdown and per-vehicle figures always match what's on screen.
  var dashboardRangeQS = '';
  if (window.DASHBOARD_DATE_FROM && window.DASHBOARD_DATE_TO) {
    dashboardRangeQS = '?date_from=' + encodeURIComponent(window.DASHBOARD_DATE_FROM) +
      '&date_to=' + encodeURIComponent(window.DASHBOARD_DATE_TO);
  }

  // Expense breakdown doughnut
  var ctxDonut = document.getElementById('chartExpenses');
  if (ctxDonut && typeof Chart !== 'undefined') {
    fetch('/api/expenses/breakdown' + dashboardRangeQS)
      .then(r => r.json())
      .then(data => {
        new Chart(ctxDonut, {
          type: 'doughnut',
          data: {
            labels: ['Fuel', 'Maintenance'],
            datasets: [{
              data: [data.fuel, data.maintenance],
              backgroundColor: ['#f59e0b', '#ef4444'],
              borderWidth: 0,
            }]
          },
          options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
              legend: { position: 'bottom', labels: { font: { size: 11 } } },
              tooltip: {
                callbacks: {
                  label: ctx => ' $' + ctx.raw.toFixed(2)
                }
              }
            },
            cutout: '68%',
          }
        });
      });
  }

  // Vehicle performance bar
  var ctxVeh = document.getElementById('chartVehicles');
  if (ctxVeh && typeof Chart !== 'undefined') {
    fetch('/api/vehicles/performance' + dashboardRangeQS)
      .then(r => r.json())
      .then(data => {
        if (!data.length) return;
        new Chart(ctxVeh, {
          type: 'bar',
          data: {
            labels: data.map(d => d.vehicle),
            datasets: [{
              label: 'Revenue (USD)',
              data: data.map(d => d.revenue),
              backgroundColor: 'rgba(22,163,74,0.8)',
              borderRadius: 4,
            }]
          },
          options: {
            indexAxis: 'y',
            responsive: true,
            maintainAspectRatio: false,
            plugins: { legend: { display: false } },
            scales: {
              x: {
                beginAtZero: true,
                ticks: { callback: v => '$' + v.toLocaleString(), font: { size: 11 } },
                grid: { color: '#f1f5f9' }
              },
              y: { grid: { display: false }, ticks: { font: { size: 11 } } }
            }
          }
        });
      });
  }
}
