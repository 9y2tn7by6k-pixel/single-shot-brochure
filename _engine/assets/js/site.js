/* Single Shot Construction – website interactions */
(function () {
  const P = window.PROJECTS || [];
  const $ = (s, el = document) => el.querySelector(s);
  const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const params = new URLSearchParams(location.search);

  /* --- mobile nav --- */
  const toggle = $(".nav-toggle"), links = $(".nav-links");
  toggle && toggle.addEventListener("click", () => {
    const open = links.classList.toggle("open");
    toggle.setAttribute("aria-expanded", open);
  });
  links && links.addEventListener("click", (e) => { if (e.target.tagName === "A") links.classList.remove("open"); });

  /* --- reveal on scroll --- */
  const io = "IntersectionObserver" in window ? new IntersectionObserver((ents) => {
    ents.forEach((en) => { if (en.isIntersecting) { en.target.classList.add("in"); io.unobserve(en.target); } });
  }, { threshold: 0.12 }) : null;
  const observe = (root = document) => root.querySelectorAll(".reveal:not(.in)").forEach((el) => io ? io.observe(el) : el.classList.add("in"));
  observe();

  /* --- count-up stats --- */
  const counters = document.querySelectorAll("[data-count]");
  const cio = "IntersectionObserver" in window ? new IntersectionObserver((ents) => {
    ents.forEach((en) => {
      if (!en.isIntersecting) return;
      const el = en.target, raw = el.dataset.count, m = raw.match(/^(\D*)([\d,.]+)(.*)$/);
      cio.unobserve(el);
      if (!m) return;
      const target = parseFloat(m[2].replace(/,/g, "")), dec = (m[2].split(".")[1] || "").length, t0 = performance.now();
      if (!target) return;
      const tick = (t) => {
        const k = Math.min(1, (t - t0) / 1200), v = target * (1 - Math.pow(1 - k, 3));
        el.textContent = m[1] + v.toLocaleString(undefined, { minimumFractionDigits: dec, maximumFractionDigits: dec }) + m[3];
        if (k < 1) requestAnimationFrame(tick);
      };
      requestAnimationFrame(tick);
    });
  }, { threshold: 0.6 }) : null;
  if (cio && !matchMedia("(prefers-reduced-motion: reduce)").matches) counters.forEach((c) => cio.observe(c));

  /* --- copy buttons --- */
  document.addEventListener("click", (e) => {
    const b = e.target.closest(".copy");
    if (!b) return;
    navigator.clipboard && navigator.clipboard.writeText(b.dataset.copy).then(() => {
      const t = b.textContent; b.textContent = "Copied"; b.classList.add("done");
      setTimeout(() => { b.textContent = t; b.classList.remove("done"); }, 1400);
    });
  });

  /* --- projects: filter + grid --- */
  const grid = $("#proj-grid"), q = $("#q"), fType = $("#f-type"), fSector = $("#f-sector"), count = $("#count");
  const tagFilter = (params.get("tag") || "").toLowerCase();
  if (params.get("type") && fType) fType.value = params.get("type");
  if (params.get("sector") && fSector) fSector.value = params.get("sector");

  function filtered() {
    const term = (q && q.value || "").trim().toLowerCase();
    return P.filter((p) =>
      (!tagFilter || p.tags.includes(tagFilter)) &&
      (!fType || !fType.value || p.client_type === fType.value) &&
      (!fSector || !fSector.value || p.sector === fSector.value) &&
      (!term || [p.name, p.client, p.location, p.sector, p.summary, p.role, ...(p.scope || [])].join(" ").toLowerCase().includes(term))
    );
  }

  function card(p) {
    return `<button class="card reveal ${p.featured ? "featured" : ""}" data-id="${esc(p.id)}" aria-label="Open ${esc(p.name)}">
      <div class="card-img"><img src="${esc((p.featured ? p.hero : p.hero_card).src)}" alt="" loading="lazy">
        ${p.featured ? '<span class="badge">Featured</span>' : ""}
        ${p.prior_firm ? '<span class="badge alt">Key personnel</span>' : ""}</div>
      <div class="card-body">
        <p class="card-meta">${esc([p.client_type, p.sector].filter(Boolean).join(" · "))}</p>
        <h3>${esc(p.name)}</h3>
        <p>${esc(p.summary)}</p>
        <div class="card-facts">${p.location ? `<span>${esc(p.location)}</span>` : ""}${p.year ? `<span><b>${esc(p.year)}</b></span>` : ""}${p.value ? `<span><b>${esc(p.value)}</b></span>` : ""}</div>
      </div></button>`;
  }

  let markers = [];
  function render() {
    if (!grid) return;
    const list = filtered();
    grid.innerHTML = list.length ? list.map(card).join("") : '<p class="empty">No projects match these filters.</p>';
    count && (count.textContent = `${list.length} project${list.length === 1 ? "" : "s"}${tagFilter ? ` · filtered: ${tagFilter}` : ""}`);
    const note = $("#prior-note"); if (note) note.hidden = !list.some((p) => p.prior_firm);
    observe(grid);
    updateMap(list);
  }
  [q, fType, fSector].forEach((el) => el && el.addEventListener("input", render));
  grid && grid.addEventListener("click", (e) => { const c = e.target.closest(".card"); if (c) openProject(c.dataset.id); });

  /* --- map --- */
  let map = null, layer = null;
  const mapEl = $("#map");
  if (mapEl && window.L) {
    try {
      map = L.map(mapEl, { scrollWheelZoom: false });
      L.tileLayer("https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png", { maxZoom: 18, attribution: "© OpenStreetMap contributors" }).addTo(map);
      layer = L.layerGroup().addTo(map);
    } catch (err) { mapEl.remove(); map = null; }
  } else if (mapEl) { mapEl.remove(); }
  function updateMap(list) {
    if (!map) return;
    layer.clearLayers();
    const pts = list.filter((p) => p.lat != null && p.lon != null);
    if (!pts.length) { mapEl.style.display = "none"; return; }
    mapEl.style.display = "";
    const icon = L.divIcon({ className: "", html: '<div class="pin"></div>', iconSize: [16, 16], iconAnchor: [8, 8] });
    pts.forEach((p) => {
      const mk = L.marker([p.lat, p.lon], { icon }).addTo(layer);
      mk.bindPopup(`<b>${esc(p.name)}</b>${esc(p.location)}<br><button data-open="${esc(p.id)}">View project</button>`);
    });
    map.fitBounds(L.latLngBounds(pts.map((p) => [p.lat, p.lon])).pad(0.3), { maxZoom: 9 });
    setTimeout(() => map.invalidateSize(), 50);
  }
  mapEl && mapEl.addEventListener("click", (e) => { const b = e.target.closest("[data-open]"); if (b) openProject(b.dataset.open); });

  /* --- modal --- */
  const modal = $("#modal"), body = $("#modal-body");
  let lastFocus = null;
  function factsHtml(p) {
    const rows = [["Owner", p.client], ["Location", p.location], ["Our role", p.role], [p.prior_firm ? "Performed by" : "", p.prior_firm ? p.performed_by : ""], ["Delivery", p.delivery], ["Completed", p.year], ["Contract value", p.value], ["Size", p.size]];
    return rows.filter((r) => r[0] && r[1]).map((r) => `<div><dt>${esc(r[0])}</dt><dd>${esc(r[1])}</dd></div>`).join("");
  }
  function openProject(id) {
    const p = P.find((x) => x.id === id);
    if (!p) return;
    lastFocus = document.activeElement;
    const ba = p.before && p.after ? `<div class="ba"><img src="${esc(p.before.src)}" alt="Before"><img class="ba-after" src="${esc(p.after.src)}" alt="After">
        <span class="lbl l">Before</span><span class="lbl r">After</span><div class="ba-line"></div>
        <input type="range" min="0" max="100" value="50" aria-label="Before/after slider"></div>` : "";
    body.innerHTML = `
      <div class="m-hero"><img src="${esc(p.hero.src)}" alt="${esc(p.name)}"></div>
      <div class="m-body">
        <div>
          <p class="eyebrow">${esc([p.client_type, p.sector].filter(Boolean).join(" · "))}</p>
          <h2 id="modal-title">${esc(p.name)}</h2>
          <p class="lead">${esc(p.summary)}</p>
          ${p.scope.length ? `<h4>Scope</h4><ul class="ticks">${p.scope.map((s) => `<li>${esc(s)}</li>`).join("")}</ul>` : ""}
          ${p.highlights.length ? `<h4>Results</h4><ul class="ticks accent">${p.highlights.map((s) => `<li>${esc(s)}</li>`).join("")}</ul>` : ""}
          <button class="share" data-share="${esc(p.id)}">Copy link to this project</button>
        </div>
        <dl class="m-facts">${factsHtml(p)}</dl>
      </div>
      ${ba}
      ${p.gallery.length ? `<div class="m-gallery">${p.gallery.map((g) => `<a href="${esc(g.src)}" target="_blank" rel="noopener"><img src="${esc(g.src)}" alt="" loading="lazy"></a>`).join("")}</div>` : ""}`;
    modal.hidden = false;
    document.body.style.overflow = "hidden";
    const slider = body.querySelector(".ba input");
    if (slider) slider.addEventListener("input", () => {
      body.querySelector(".ba-after").style.clipPath = `inset(0 0 0 ${slider.value}%)`;
      body.querySelector(".ba-line").style.left = slider.value + "%";
    });
    history.replaceState(null, "", `?project=${encodeURIComponent(p.id)}#projects`);
    modal.querySelector(".modal-close").focus();
  }
  function closeModal() {
    modal.hidden = true; document.body.style.overflow = "";
    const u = new URL(location.href); u.searchParams.delete("project"); history.replaceState(null, "", u.pathname + u.search + "#projects");
    lastFocus && lastFocus.focus();
  }
  modal && modal.addEventListener("click", (e) => {
    if (e.target.closest("[data-close]")) closeModal();
    const s = e.target.closest("[data-share]");
    if (s && navigator.clipboard) { navigator.clipboard.writeText(location.href); s.textContent = "Link copied"; }
  });
  document.addEventListener("keydown", (e) => { if (e.key === "Escape" && modal && !modal.hidden) closeModal(); });

  render();
  if (params.get("project")) openProject(params.get("project"));
})();
