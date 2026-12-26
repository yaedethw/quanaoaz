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

// Hộp đăng nhập / đăng ký QUANAOAZ CLUB (mẫu 5: thẻ nổi lệch trên ảnh full)
// Chưa nối Firebase: không lưu mật khẩu, không giả vờ đăng nhập thành công.
const authOverlay = document.getElementById('auth-overlay');
const authEmailForm = document.getElementById('auth-email-form');
const authPasswordForm = document.getElementById('auth-password-form');
const authEmail = document.getElementById('auth-email');
const authPassword = document.getElementById('auth-password');

function authShow(el, msg) { el.textContent = msg; el.hidden = !msg; }
function openAuth() {
  authOverlay.hidden = false;
  document.body.classList.add('auth-open');
  authEmail.focus();
}
function closeAuth() {
  authOverlay.hidden = true;
  document.body.classList.remove('auth-open');
  authPassword.value = '';
}
document.getElementById('account-btn').addEventListener('click', openAuth);
document.getElementById('auth-close').addEventListener('click', closeAuth);
authOverlay.addEventListener('click', e => { if (e.target === authOverlay) closeAuth(); });
addEventListener('keydown', e => { if (e.key === 'Escape' && !authOverlay.hidden) closeAuth(); });

document.querySelectorAll('.social-btn').forEach(btn => {
  btn.addEventListener('click', () => {
    authShow(document.getElementById('auth-notice'),
      'Đăng nhập bằng ' + btn.dataset.provider + ' sắp kết nối, bạn dùng email giúp mình nhé.');
  });
});

authEmailForm.addEventListener('submit', e => {
  e.preventDefault();
  const email = authEmail.value.trim();
  const emailOk = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email);
  authShow(document.getElementById('auth-email-error'),
    emailOk ? '' : 'Bạn nhập địa chỉ email hợp lệ giúp mình nhé, ví dụ ten@gmail.com.');
  const ageOk = document.getElementById('auth-age').checked;
  const termsOk = document.getElementById('auth-terms').checked;
  authShow(document.getElementById('auth-check-error'),
    (ageOk && termsOk) ? '' : 'Bạn tick đủ hai ô bắt buộc (trên 16 tuổi và đồng ý điều khoản) giúp mình nhé.');
  if (!emailOk) { authEmail.focus(); return; }
  if (!ageOk || !termsOk) return;
  authShow(document.getElementById('auth-notice'), '');
  document.getElementById('auth-email-shown').textContent = email;
  authEmailForm.hidden = true;
  authPasswordForm.hidden = false;
  authPassword.focus();
});

document.getElementById('auth-back').addEventListener('click', () => {
  authPasswordForm.hidden = true;
  authEmailForm.hidden = false;
  authPassword.value = '';
  authEmail.focus();
});

document.getElementById('auth-toggle-password').addEventListener('click', e => {
  const show = authPassword.type === 'password';
  authPassword.type = show ? 'text' : 'password';
  e.currentTarget.textContent = show ? 'Ẩn' : 'Hiện';
  authPassword.focus();
});

document.getElementById('auth-forgot').addEventListener('click', e => {
  e.preventDefault();
  authShow(document.getElementById('auth-password-notice'),
    'Tính năng quên mật khẩu sắp kết nối, bạn chờ shop mở đăng nhập thật nhé.');
});

authPasswordForm.addEventListener('submit', e => {
  e.preventDefault();
  if (authPassword.value.length < 6) {
    authShow(document.getElementById('auth-password-error'), 'Mật khẩu cần ít nhất 6 ký tự nhé bạn.');
    authPassword.focus();
    return;
  }
  authShow(document.getElementById('auth-password-error'), '');
  authPassword.value = '';
  authShow(document.getElementById('auth-password-notice'),
    'Đăng nhập sắp kết nối, shop chưa mở tài khoản thật nên mình chưa lưu mật khẩu của bạn đâu nhé.');
});
