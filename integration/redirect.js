(() => {
  const target = document.documentElement.dataset.target;
  const url = new URL(target, location.href);
  const format = new URLSearchParams(location.search).get('format');
  if (target === 'docs/' && ['xlsx', 'pptx'].includes(format)) {
    url.pathname = url.pathname.replace(/docs\/$/, format === 'xlsx' ? 'sheets/' : 'slides/');
  }
  url.search = location.search;
  url.hash = location.hash;
  location.replace(url);
})();
