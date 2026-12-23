// Day or night before the page paints
try{var t=localStorage.getItem('wb-theme');document.documentElement.dataset.theme=t||((new Date().getHours()>=19||new Date().getHours()<6)?'night':'day')}catch(e){document.documentElement.dataset.theme='day'}
