// ניהול פיננסי · © 2026 בנימין אמבאו · כל הזכויות שמורות
// ניהול פיננסי – Service Worker
// בכל עדכון של index.html מעלים את מספר הגרסה כאן, כדי שהטלפונים יקבלו את העדכון.
const CACHE = "maatafot-v127";
const ICONS = ["a11y.webp", "add.webp", "aichat.webp", "appearance.webp", "appliance.webp", "backup.webp", "bankloan.webp", "bonus.webp", "business.webp", "calcheck.webp", "calcoins.webp", "car.webp", "card3d.webp", "carloan.webp", "chart.webp", "cinema.webp", "clothes.webp", "club.webp", "coins.webp", "contact.webp", "creditcard.webp", "cycle.webp", "daily.webp", "debtdone.webp", "debtpay.webp", "editbudget.webp", "electric.webp", "eyedrops.webp", "fastfood.webp", "freetv.webp", "fridge.webp", "fuel.webp", "fun.webp", "furniture.webp", "giftmoney.webp", "grocery.webp", "health.webp", "help.webp", "home.webp", "hotel.webp", "insight.webp", "insoles.webp", "install.webp", "installments.webp", "insurance.webp", "internet.webp", "jar.webp", "kitchen.webp", "late.webp", "loan.webp", "loandoc.webp", "lock.webp", "logo3d.webp", "mfe-fixed.webp", "mfe-icons.webp", "mfe-icons2.webp", "mfe-inst.webp", "mfe-loans.webp", "mfe-wallet.webp", "mortgage.webp", "nav-add.webp", "nav-exp.webp", "nav-home.webp", "nav-save.webp", "nav-set.webp", "overdraft.webp", "owedme.webp", "payments.webp", "perfume.webp", "phone.webp", "piggy.webp", "policy.webp", "privacy.webp", "privateloan.webp", "profile.webp", "reminders.webp", "rent.webp", "report.webp", "restaurant.webp", "safety.webp", "salary.webp", "smart.webp", "spl-coin.webp", "spl-logo.webp", "spl-stack.webp", "standing.webp", "study.webp", "target.webp", "terms.webp", "tour.webp", "tv.webp", "vacation.webp", "wallet.webp", "water.webp", "whatsnew.webp", "youtube.webp"].map(f => "ic/" + f);
const ASSETS = ["./", "index.html", "manifest.webmanifest", "icon-180.png", "icon-192.png", "icon-512.png", "icon-maskable-512.png", "fonts/heebo.woff2"].concat(ICONS);

self.addEventListener("install", e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(ASSETS)).then(() => self.skipWaiting()));
});
self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", e => {
  const req = e.request;
  if(req.method !== "GET" || new URL(req.url).origin !== location.origin) return;
  if(req.mode === "navigate"){
    // רשת קודם כדי לקבל עדכונים, ואם אין אינטרנט – מהמטמון
    e.respondWith(fetch(req).then(res => { const copy = res.clone(); caches.open(CACHE).then(c => c.put("index.html", copy)); return res; })
      .catch(() => caches.match("index.html")));
    return;
  }
  e.respondWith(caches.match(req).then(hit => hit || fetch(req)));
});
