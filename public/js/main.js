/**
 * TravelMate — main.js
 * Client-side interactivity: nav, forms, trip builder, budget calculator
 */

document.addEventListener('DOMContentLoaded', () => {
  initHamburger();
  initCharCounters();
  initDateValidation();
  initPasswordMatch();
  initBudgetCalculator();
  initDestinationBuilder();
  initTabSwitcher();
  initFilterTabs();
  initLogout();
});

/* ── Hamburger / mobile nav ──────────────────────────────────── */
function initHamburger() {
  const btn = document.querySelector('.hamburger');
  const nav = document.querySelector('.navbar-nav');
  if (!btn || !nav) return;

  btn.addEventListener('click', () => {
    const open = nav.classList.toggle('open');
    btn.classList.toggle('open', open);
    btn.setAttribute('aria-expanded', open);
  });

  // Close when clicking a nav link
  nav.querySelectorAll('a').forEach(link => {
    link.addEventListener('click', () => {
      nav.classList.remove('open');
      btn.classList.remove('open');
      btn.setAttribute('aria-expanded', false);
    });
  });

  // Close on outside click
  document.addEventListener('click', (e) => {
    if (!btn.contains(e.target) && !nav.contains(e.target)) {
      nav.classList.remove('open');
      btn.classList.remove('open');
    }
  });
}

/* ── Character counters ─────────────────────────────────────── */
function initCharCounters() {
  document.querySelectorAll('[data-maxlength]').forEach(el => {
    const max = parseInt(el.dataset.maxlength, 10);
    const counter = document.createElement('span');
    counter.className = 'form-hint char-counter';
    counter.textContent = `0 / ${max}`;
    el.parentNode.insertBefore(counter, el.nextSibling);

    el.addEventListener('input', () => {
      const len = el.value.length;
      counter.textContent = `${len} / ${max}`;
      counter.style.color = len > max * 0.9 ? '#EF4444' : '';
    });
  });
}

/* ── Date validation: end must be after start ───────────────── */
function initDateValidation() {
  const startField = document.getElementById('startDate');
  const endField   = document.getElementById('endDate');
  if (!startField || !endField) return;

  function validate() {
    const start = new Date(startField.value);
    const end   = new Date(endField.value);
    if (startField.value && endField.value && end <= start) {
      endField.setCustomValidity('End date must be after start date.');
      showFieldError(endField, 'End date must be after start date.');
    } else {
      endField.setCustomValidity('');
      clearFieldError(endField);
    }
  }

  startField.addEventListener('change', validate);
  endField.addEventListener('change', validate);

  // Set min for start date to today
  const today = new Date().toISOString().split('T')[0];
  startField.setAttribute('min', today);

  startField.addEventListener('change', () => {
    if (startField.value) endField.setAttribute('min', startField.value);
  });
}

/* ── Password match (register page) ────────────────────────── */
function initPasswordMatch() {
  const pw  = document.getElementById('password');
  const cpw = document.getElementById('confirmPassword');
  if (!pw || !cpw) return;

  function checkMatch() {
    if (cpw.value && pw.value !== cpw.value) {
      cpw.setCustomValidity('Passwords do not match.');
      showFieldError(cpw, 'Passwords do not match.');
    } else {
      cpw.setCustomValidity('');
      clearFieldError(cpw);
    }
  }

  pw.addEventListener('input',  checkMatch);
  cpw.addEventListener('input', checkMatch);

  // Password strength indicator
  pw.addEventListener('input', () => {
    const strength = getPasswordStrength(pw.value);
    let indicator = document.getElementById('pw-strength');
    if (!indicator) {
      indicator = document.createElement('div');
      indicator.id = 'pw-strength';
      indicator.className = 'form-hint';
      pw.parentNode.insertBefore(indicator, pw.nextSibling);
    }
    if (pw.value.length === 0) { indicator.textContent = ''; return; }
    indicator.textContent = `Strength: ${strength.label}`;
    indicator.style.color = strength.color;
  });
}

function getPasswordStrength(pw) {
  let score = 0;
  if (pw.length >= 8)   score++;
  if (/[A-Z]/.test(pw)) score++;
  if (/[0-9]/.test(pw)) score++;
  if (/[^A-Za-z0-9]/.test(pw)) score++;
  const map = [
    { label: 'Very weak', color: '#EF4444' },
    { label: 'Weak',      color: '#F97316' },
    { label: 'Fair',      color: '#F59E0B' },
    { label: 'Good',      color: '#10B981' },
    { label: 'Strong',    color: '#059669' }
  ];
  return map[score] || map[0];
}

/* ── Budget calculator ──────────────────────────────────────── */
function initBudgetCalculator() {
  const categories = ['accommodation', 'transport', 'food', 'activities', 'other'];
  const totalField = document.getElementById('budgetTotal');
  if (!totalField) return;

  function recalculate() {
    let sum = 0;
    categories.forEach(cat => {
      const input = document.getElementById(`budget_${cat}`);
      if (input) sum += parseFloat(input.value) || 0;
    });
    totalField.value = sum.toFixed(2);
    // Highlight if breakdown exceeds declared total
    const declared = parseFloat(document.getElementById('declaredBudget')?.value) || 0;
    if (declared > 0 && sum > declared) {
      totalField.style.color = '#EF4444';
    } else {
      totalField.style.color = '';
    }
  }

  categories.forEach(cat => {
    const input = document.getElementById(`budget_${cat}`);
    if (input) input.addEventListener('input', recalculate);
  });
}

/* ── Dynamic destination rows ───────────────────────────────── */
function initDestinationBuilder() {
  const container = document.getElementById('destinationsContainer');
  const addBtn    = document.getElementById('addDestinationBtn');
  if (!addBtn || !container) return;

  let rowIndex = container.querySelectorAll('.destination-row').length;

  addBtn.addEventListener('click', () => {
    const row = createDestinationRow(rowIndex++);
    container.appendChild(row);
    row.querySelector('input')?.focus();
  });

  // Delegate remove clicks
  container.addEventListener('click', (e) => {
    if (e.target.closest('.remove-dest-btn')) {
      const row = e.target.closest('.destination-row');
      if (row) {
        row.style.opacity = '0';
        row.style.transform = 'translateY(-8px)';
        row.style.transition = 'all 0.2s ease';
        setTimeout(() => row.remove(), 200);
      }
    }
  });
}

function createDestinationRow(index) {
  const row = document.createElement('div');
  row.className = 'destination-row';
  row.innerHTML = `
    <div class="form-group" style="margin:0">
      <label class="form-label">City</label>
      <input type="text" name="destinations[${index}][city]" class="form-control" placeholder="e.g. Paris" required>
    </div>
    <div class="form-group" style="margin:0">
      <label class="form-label">Arrival</label>
      <input type="date" name="destinations[${index}][arrivalDate]" class="form-control">
    </div>
    <div class="form-group" style="margin:0">
      <label class="form-label">Departure</label>
      <input type="date" name="destinations[${index}][departureDate]" class="form-control">
    </div>
    <div class="form-group" style="margin:0">
      <label class="form-label">Notes</label>
      <input type="text" name="destinations[${index}][notes]" class="form-control" placeholder="Optional notes">
    </div>
    <button type="button" class="btn btn-ghost btn-sm remove-dest-btn" title="Remove destination"
            style="margin-bottom:0; align-self:flex-end;">
      ✕
    </button>
  `;
  return row;
}

/* ── Tab switcher (trip detail page) ────────────────────────── */
function initTabSwitcher() {
  document.querySelectorAll('.tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      const tabId = btn.dataset.tab;
      const tabsEl = btn.closest('.tabs');
      if (!tabsEl) return;

      tabsEl.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
      tabsEl.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));

      btn.classList.add('active');
      const panel = tabsEl.querySelector(`#tab-${tabId}`);
      if (panel) panel.classList.add('active');

      // Update URL hash without scrolling
      history.replaceState(null, '', `#${tabId}`);
    });
  });

  // Activate tab from URL hash on load
  const hash = window.location.hash.replace('#', '');
  if (hash) {
    const btn = document.querySelector(`.tab-btn[data-tab="${hash}"]`);
    if (btn) btn.click();
  }
}

/* ── Dashboard filter tabs ──────────────────────────────────── */
function initFilterTabs() {
  document.querySelectorAll('.filter-tab').forEach(tab => {
    tab.addEventListener('click', () => {
      document.querySelectorAll('.filter-tab').forEach(t => t.classList.remove('active'));
      tab.classList.add('active');

      const filter = tab.dataset.filter;
      const cards = document.querySelectorAll('.trip-card[data-status]');
      cards.forEach(card => {
        if (filter === 'all' || card.dataset.status === filter) {
          card.style.display = '';
        } else {
          card.style.display = 'none';
        }
      });

      // Show empty state if no visible cards
      const grid = document.querySelector('.trips-grid');
      const emptyState = document.querySelector('.empty-state');
      if (grid && emptyState) {
        const visible = grid.querySelectorAll('.trip-card:not([style*="display: none"])').length;
        emptyState.style.display = visible === 0 ? 'block' : 'none';
      }
    });
  });
}

/* ── Logout handler ─────────────────────────────────────────── */
function initLogout() {
  document.querySelectorAll('.logout-btn').forEach(btn => {
    btn.addEventListener('click', async (e) => {
      e.preventDefault();
      try {
        await fetch('/auth/logout', { method: 'POST', credentials: 'same-origin' });
      } finally {
        window.location.href = '/';
      }
    });
  });
}

/* ── Form field error helpers ───────────────────────────────── */
function showFieldError(field, message) {
  clearFieldError(field);
  field.classList.add('is-invalid');
  const err = document.createElement('span');
  err.className = 'form-error';
  err.textContent = message;
  field.parentNode.appendChild(err);
}

function clearFieldError(field) {
  field.classList.remove('is-invalid');
  const existing = field.parentNode.querySelector('.form-error');
  if (existing) existing.remove();
}

/* ── Generic alert helper (usable from inline scripts) ─────── */
window.showAlert = function(message, type = 'info') {
  const container = document.getElementById('alertContainer');
  if (!container) return;
  const alert = document.createElement('div');
  alert.className = `alert alert-${type}`;
  alert.innerHTML = `<span class="alert-icon">${
    type === 'success' ? '✓' : type === 'danger' ? '✕' : type === 'warning' ? '⚠' : 'ℹ'
  }</span><span>${message}</span>`;
  container.prepend(alert);
  setTimeout(() => {
    alert.style.opacity = '0';
    alert.style.transition = 'opacity 0.3s';
    setTimeout(() => alert.remove(), 300);
  }, 4000);
};
