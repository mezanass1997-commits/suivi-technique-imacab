/* runs first, before the page is drawn */
/* the application never works inside a frame of another site (protection against clickjacking) */
if (window.top !== window.self) document.documentElement.style.display = 'none';
/* phone layout: each table cell gets the name of its column */
new MutationObserver(()=>{for(const c of document.querySelectorAll('.stack td:not([data-l])')){let i=0,p=c;while(p=p.previousElementSibling)i+=p.colSpan;c.dataset.l=c.closest('table').rows[0].cells[i]?.textContent||''}}).observe(document,{childList:true,subtree:true})
