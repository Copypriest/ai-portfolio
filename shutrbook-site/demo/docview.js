/* Daily books: draws a receipt or invoice. Used by the app and by the public doc.html page. */
(function(){
const e=s=>String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const nf=new Intl.NumberFormat("en-NG",{style:"currency",currency:"NGN",maximumFractionDigits:0});
const m=n=>nf.format(Math.round(n||0));
const dt=s=>{if(!/^\d{4}-\d{2}-\d{2}$/.test(s||""))return e(s);const[a,b,c]=s.split("-").map(Number);return new Date(a,b-1,c).toLocaleDateString("en-GB",{day:"numeric",month:"short",year:"numeric"})};
const LABEL={paid:"Paid",part:"Part paid",unpaid:"Unpaid",overdue:"Overdue",void:"Cancelled"};
window.DocView={
  money:m,date:dt,label:s=>LABEL[s]||s,
  html(d,p){
    p=p||{};const inv=d.kind==="invoice",bal=Math.max(0,(d.total||0)-(d.paid||0));
    const head=p.logo?`<img class="dv-logo" src="${e(p.logo)}" alt="${e(p.name)} logo">`:`<div class="dv-biz">${e(p.name)}</div>`;
    const contact=[p.logo?`<b>${e(p.name)}</b>`:"",e(p.address),e(p.phone),e(p.email)].filter(Boolean).join("<br>");
    const rows=(d.items||[]).map(i=>`<tr><td>${e(i.name)}</td><td class="c">${e(i.qty)}</td><td class="r">${m(i.price)}</td><td class="r">${m(i.qty*i.price)}</td></tr>`).join("");
    const line=(l,v,cls="")=>`<div class="dv-tl ${cls}"><span>${l}</span><span>${v}</span></div>`;
    return `<article class="dv ${inv?"dv-inv":"dv-rct"}">
<header class="dv-top"><div>${head}<div class="dv-contact">${contact}</div></div>
<div class="dv-meta"><div class="dv-title">${inv?"INVOICE":"RECEIPT"}</div><div><b>${e(d.number)}</b></div><div>${dt(d.date)}</div>${inv&&d.due?`<div>Due ${dt(d.due)}</div>`:""}${d.status?`<span class="dv-st dv-${e(d.status)}">${e(LABEL[d.status]||d.status)}</span>`:""}</div></header>
<div class="dv-to"><span>${inv?"Bill to":"Received from"}</span><b>${e(d.client)}</b>${d.email?`<span>${e(d.email)}</span>`:""}${d.phone?`<span>${e(d.phone)}</span>`:""}</div>
<table class="dv-items"><thead><tr><th>Item</th><th class="c">Qty</th><th class="r">Price</th><th class="r">Amount</th></tr></thead><tbody>${rows}</tbody></table>
<div class="dv-totals">${line("Subtotal",m(d.subtotal))}${d.discount?line("Discount","−"+m(d.discount)):""}${d.vat?line("VAT (7.5%)",m(d.vat)):""}${line("Total",m(d.total),"big")}${inv&&d.paid?line("Paid so far",m(d.paid)):""}${inv?line("Balance due",m(bal),"big due"):line("Paid by",e(d.method||"Paid"))}</div>
${inv&&p.accountNumber&&bal>0?`<div class="dv-bank"><b>Pay by bank transfer</b><br>${e(p.bankName)} · ${e(p.accountNumber)}<br>${e(p.accountName)}</div>`:""}
${d.note?`<p class="dv-note">${e(d.note)}</p>`:""}
<footer class="dv-foot">${e(p.footer||(inv?"Thank you for your business.":"Thank you for your patronage."))}</footer></article>`;
  },
  css:`.dv{background:#fff;color:#0b1f4b;border-radius:14px;padding:22px;font:14px/1.45 "Red Hat Text",Arial,sans-serif;box-shadow:0 1px 3px rgba(11,31,75,.12)}
.dv-top{display:flex;justify-content:space-between;gap:14px;align-items:flex-start}.dv-top>div:first-child{min-width:0}.dv-meta{flex:none}
.dv-logo{max-height:60px;max-width:170px;display:block;object-fit:contain}
.dv-biz{font:800 20px/1.2 "Red Hat Display",Arial,sans-serif;overflow-wrap:anywhere}
.dv-contact{color:#5a6683;font-size:12.5px;margin-top:6px}
.dv-meta{text-align:right;font-size:13px;color:#5a6683}.dv-meta b{color:#0b1f4b}
.dv-title{font:800 21px/1.1 "Red Hat Display",Arial,sans-serif;color:#e0115f;letter-spacing:.04em;margin-bottom:4px}
.dv-st{display:inline-block;margin-top:6px;border-radius:999px;padding:2px 10px;font-size:12px;font-weight:700;background:#f5f7fc;color:#5a6683}
.dv-paid{background:#e3f4ea;color:#1f6f43}.dv-part{background:#fff2d9;color:#8a5200}.dv-overdue{background:#e0115f;color:#fff}.dv-void{background:#eee;color:#666}
.dv-to{display:grid;margin:20px 0 12px;font-size:13.5px}.dv-to span:first-child{color:#5a6683;font-size:12.5px}.dv-to b{font-size:15px}
.dv-items{width:100%;border-collapse:collapse;font-size:13.5px}
.dv-items th{text-align:left;color:#5a6683;font-weight:600;padding:6px 0;border-bottom:2px solid #0b1f4b}
.dv-items td{padding:8px 0;border-bottom:1px solid #e3e8f2;vertical-align:top}
.dv-items .c{text-align:center;width:44px}.dv-items .r{text-align:right;white-space:nowrap;padding-left:8px}
.dv-totals{margin:10px 0 0 auto;width:min(100%,260px)}
.dv-tl{display:flex;justify-content:space-between;padding:3px 0;color:#5a6683}.dv-tl span:last-child{color:#0b1f4b}
.dv-tl.big span{font-weight:800;color:#0b1f4b;font-size:16px}.dv-tl.due span:last-child{color:#e0115f}
.dv-bank{margin-top:16px;background:#f5f7fc;border-radius:10px;padding:12px 14px;font-size:13.5px}
.dv-note{margin:14px 0 0}
.dv-foot{margin-top:20px;text-align:center;color:#5a6683;font-size:12.5px}`
};
})();
