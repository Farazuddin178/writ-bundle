// Light or dark before the page paints
try { document.documentElement.dataset.theme = localStorage.getItem('wb-theme') || (matchMedia('(prefers-color-scheme: dark)').matches ? 'night' : 'day'); } catch (e) { document.documentElement.dataset.theme = 'day'; }
