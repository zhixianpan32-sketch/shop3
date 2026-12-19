const gallery = document.querySelector('#gallery');
const filters = document.querySelector('#filters');
const search = document.querySelector('#query');
const viewer = document.querySelector('dialog');
const large = document.querySelector('#large');
const prev = document.querySelector('#prev');
const next = document.querySelector('#next');
const categories = ['全部', ...new Set(photographs.map(row => row[1]))];
let category = categories[0];
let results = [];
let current = 0;

function photoPath(id) {
  return 'images/archive/' + id + '.jpg';
}

function label(className, text) {
  const node = document.createElement('span');
  node.className = className;
  node.textContent = text;
  return node;
}

function tile([id, group, title, note], index) {
  const button = document.createElement('button');
  button.className = 'tile';
  button.type = 'button';
  button.setAttribute('aria-haspopup', 'dialog');

  const mat = label('mat', '');
  const photo = new Image();
  photo.alt = '';
  photo.loading = index < 10 ? 'eager' : 'lazy';
  photo.src = photoPath(id);
  mat.append(photo, label('meta', group));

  button.append(mat, label('label', title), label('note', note));
  button.addEventListener('click', () => {
    showPhoto(index);
    viewer.showModal();
  });
  return button;
}

function render() {
  const terms = search.value.toLowerCase().trim().split(/\s+/);
  results = photographs.filter(([,group,title,note]) => {
    if (category !== '全部' && group !== category) return false;
    const text = [group, title, note].join(' ').toLowerCase();
    return terms.every(term => text.includes(term));
  });
  for (const button of filters.children) {
    button.setAttribute('aria-pressed', String(button.textContent === category));
  }
  document.querySelector('#count').textContent = category + ' · ' + results.length + ' 张照片';
  document.querySelector('.empty').hidden = results.length !== 0;
  gallery.replaceChildren(...results.map(tile));
}

for (const name of categories) {
  const button = document.createElement('button');
  button.type = 'button';
  button.textContent = name;
  button.addEventListener('click', () => {
    category = name;
    render();
  });
  filters.append(button);
}
search.addEventListener('input', render);
document.querySelector('#reset').addEventListener('click', () => {
  search.value = '';
  category = '全部';
  render();
  search.focus();
});

function showPhoto(index) {
  current = (index + results.length) % results.length;
  const [id, group, title, note] = results[current];
  large.src = photoPath(id);
  large.alt = title;
  document.querySelector('#position').textContent = group + ' · ' + (current + 1) + ' / ' + results.length;
  document.querySelector('#photo-title').textContent = title;
  document.querySelector('#detail').textContent = note;
  prev.disabled = next.disabled = results.length === 1;
}

// 避免把柜拍小图过度放大。
large.addEventListener('load', () => {
  large.style.maxWidth = large.naturalWidth * 2 + 'px';
  large.style.maxHeight = large.naturalHeight * 2 + 'px';
});
prev.addEventListener('click', () => showPhoto(current - 1));
next.addEventListener('click', () => showPhoto(current + 1));
document.querySelector('#close').addEventListener('click', () => viewer.close());
viewer.addEventListener('click', event => {
  if (event.target === viewer) viewer.close();
});
viewer.addEventListener('keydown', event => {
  if (event.key === 'ArrowLeft') showPhoto(current - 1);
  if (event.key === 'ArrowRight') showPhoto(current + 1);
});

let touchStart;
const stage = document.querySelector('.photo');
stage.addEventListener('touchstart', event => {
  touchStart = event.touches.length === 1 ? event.touches[0] : null;
}, { passive: true });
stage.addEventListener('touchend', event => {
  if (!touchStart || event.touches.length) return;
  const dx = event.changedTouches[0].clientX - touchStart.clientX;
  const dy = event.changedTouches[0].clientY - touchStart.clientY;
  if (Math.abs(dx) > 48 && Math.abs(dx) > 2 * Math.abs(dy)) {
    showPhoto(current + (dx < 0 ? 1 : -1));
  }
  touchStart = null;
});
render();
