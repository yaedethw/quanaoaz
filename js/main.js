// QUANAOAZ — sảnh resort
const topbar = document.getElementById('topbar');
addEventListener('scroll', () => {
  topbar.classList.toggle('scrolled', scrollY > innerHeight * 0.55);
}, { passive: true });

// Menu điện thoại
document.getElementById('burger').addEventListener('click', () => {
  document.getElementById('menu').classList.toggle('open');
  topbar.classList.add('scrolled');
});

// Tìm kiếm: lọc sản phẩm theo tên
const searchBar = document.getElementById('search-bar');
const searchInput = document.getElementById('search-input');
document.getElementById('search-btn').addEventListener('click', () => {
  searchBar.classList.toggle('open');
  if (searchBar.classList.contains('open')) searchInput.focus();
});
searchInput.addEventListener('input', () => {
  const q = searchInput.value.trim().toLowerCase();
  filterCards(card => card.dataset.name.toLowerCase().includes(q));
  if (q) document.getElementById('san-pham').scrollIntoView({ behavior: 'smooth' });
});

// Lọc theo danh mục
document.getElementById('chips').addEventListener('click', e => {
  const chip = e.target.closest('.chip');
  if (!chip) return;
  document.querySelectorAll('.chip').forEach(c => c.classList.toggle('active', c === chip));
  const cat = chip.dataset.cat;
  filterCards(card => cat === 'all' || card.dataset.cat.split(' ').includes(cat));
});

function filterCards(match) {
  let shown = 0;
  document.querySelectorAll('.card').forEach(card => {
    const ok = match(card);
    card.style.display = ok ? '' : 'none';
    if (ok) shown++;
  });
  document.getElementById('empty').hidden = shown > 0;
}

// Giỏ hàng
let cart = 0;
const toast = document.getElementById('toast');
let toastTimer;
function showToast(msg) {
  toast.textContent = msg;
  toast.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => toast.classList.remove('show'), 2600);
}
document.querySelectorAll('.buy').forEach(btn => {
  btn.addEventListener('click', () => {
    cart++;
    document.getElementById('cart-count').textContent = cart;
    showToast('Đã thêm "' + btn.closest('.card').dataset.name + '" vào giỏ hàng');
  });
});
document.getElementById('cart-btn').addEventListener('click', () => {
  showToast(cart ? 'Giỏ hàng của bạn có ' + cart + ' sản phẩm' : 'Giỏ hàng đang trống, bạn chọn đồ nhé');
});
