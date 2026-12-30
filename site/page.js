const root = document.documentElement;
const systemDark = matchMedia('(prefers-color-scheme: dark)');

// Tema
const themes = document.querySelector('.themes');
const buttons = [...themes.querySelectorAll('button')];
function markTheme() {
  const theme = root.dataset.theme || (systemDark.matches ? 'dark' : 'light');
  for (const button of buttons) button.setAttribute('aria-pressed', button.dataset.set === theme);
}
for (const button of buttons) {
  button.addEventListener('click', () => {
    root.dataset.theme = button.dataset.set;
    try { localStorage.setItem('theme', button.dataset.set); } catch {}
    markTheme();
  });
}
systemDark.addEventListener('change', markTheme);
markTheme();
themes.hidden = false;

// O botão principal baixa o pacote do sistema de quem visita. Em celulares, leva à lista.
const agent = navigator.userAgent;
const mobile = /Android|iPhone|iPad|Mobile/.test(agent) || (/Mac/.test(agent) && navigator.maxTouchPoints > 1);
const system = mobile ? null
  : /Windows/.test(agent) ? ['windows', 'Windows']
  : /Mac/.test(agent) ? ['macos', 'macOS']
  : /Linux/.test(agent) ? ['linux', 'Linux'] : null;
if (system) {
  const item = document.getElementById(system[0]);
  const file = item.querySelector('.file');
  const button = document.getElementById('baixar');
  button.href = file.href;
  button.textContent = `Baixar para ${system[1]}`;
  document.getElementById('detalhe').textContent =
    `Versão 1.2.0, ${file.querySelector('span').textContent}. Para ${item.querySelector('h3').textContent}.`;
}

// Marca na árvore a parte que está na tela.
const links = new Map([...document.querySelectorAll('.tree a')].map(link => [link.hash.slice(1), link]));
const sections = [...document.querySelectorAll('main > section')];
function markSection() {
  const end = innerHeight + scrollY >= document.body.scrollHeight - 2;
  const current = end ? sections.at(-1) : sections.findLast(section => section.getBoundingClientRect().top < innerHeight * 0.35);
  for (const section of sections) {
    const link = links.get(section.id);
    if (section === current) link.setAttribute('aria-current', 'true'); else link.removeAttribute('aria-current');
  }
}
addEventListener('scroll', markSection, { passive: true });
addEventListener('resize', markSection);
markSection();

// Clicar no nome de uma pasta também a abre.
for (const link of document.querySelectorAll('.tree summary a')) {
  link.addEventListener('click', () => { link.closest('details').open = true; });
}
