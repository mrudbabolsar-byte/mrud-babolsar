/**
 * منطق اصلی رابط کاربری سامانه اداره راه و شهرسازی شهرستان بابلسر و فریدونکنار
 */
(function () {
  const cfg = window.OFFICE_CONFIG;
  const J = window.JalaliKit;
  const API = window.OfficeApi;

  const state = {
    services: [],
    newsAndGuide: { guide_steps: [], announcements: [], news: [], faqs: [] },
    bookingRules: {
      closed_weekdays: cfg.CLOSED_WEEKDAYS || [4, 5],
      holidays_jalali: [],
      max_days_ahead: cfg.MAX_BOOKING_DAYS_AHEAD || 30,
      buffer_minutes: cfg.BUFFER_MINUTES || 15,
    },
    activeCategory: 'همه',
    selectedServiceId: '',
    selectedFiles: [],
    calYear: 1405,
    calMonth: 10,
    selectedDateJalali: '',
    selectedDateIso: '',
    selectedSlot: '',
    currentTracked: null,
    selectedCsatScore: 0,
  };

  /* ---------------- ابزارهای عمومی UI ---------------- */
  function $(id) { return document.getElementById(id); }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  let toastTimer = null;
  function showToast(msg, isError = false) {
    const el = $('toast');
    el.textContent = msg;
    el.className = 'toast is-show' + (isError ? ' is-error' : '');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { el.className = 'toast'; }, 3800);
  }

  function stepIconSvg(name) {
    const icons = {
      checklist: `<svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M9 11l3 3L22 4"/><path d="M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11"/></svg>`,
      calendar: `<svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="4" width="18" height="18" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/></svg>`,
      track: `<svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/></svg>`,
      star: `<svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"/></svg>`,
    };
    return icons[name] || icons.checklist;
  }

  function navigateTo(viewName) {
    document.querySelectorAll('.view').forEach((v) => v.classList.remove('is-active'));
    const target = $(`view-${viewName}`);
    if (target) target.classList.add('is-active');

    document.querySelectorAll('.nav-btn').forEach((b) => {
      b.classList.toggle('is-active', b.dataset.nav === viewName);
    });

    $('mainNav').classList.remove('is-open');
    window.scrollTo({ top: 0, behavior: 'smooth' });

    // دکمه بازگشت بومی درون مینی‌اپ بله (بدون اثر روی مرورگرهای عادی)
    try {
      const baleApp = window.Bale && window.Bale.WebApp;
      if (baleApp && baleApp.BackButton) {
        if (viewName === 'home') baleApp.BackButton.hide?.();
        else baleApp.BackButton.show?.();
      }
    } catch (e) {}
  }

  function initBaleMiniApp() {
    try {
      const baleApp = window.Bale && window.Bale.WebApp;
      if (!baleApp) return;
      baleApp.ready?.();
      baleApp.expand?.();
      if (baleApp.BackButton && typeof baleApp.BackButton.onClick === 'function') {
        baleApp.BackButton.onClick(() => navigateTo('home'));
        baleApp.BackButton.hide?.();
      }
      const sp = String(baleApp.initDataUnsafe?.start_param || '').trim().toLowerCase();
      if (sp === 'notary') {
        navigateTo('intake');
        $('tabIntakeNotary')?.click();
      } else if (['rules', 'ai', 'intake', 'track', 'feedback', 'civic'].includes(sp)) {
        navigateTo(sp);
      }
    } catch (e) {}
  }

  /* ---------------- بارگذاری اولیه ---------------- */
  async function init() {
    applyOfficeBranding();

    const now = new Date();
    const [jy, jm] = J.gregorianToJalali(now.getFullYear(), now.getMonth() + 1, now.getDate());
    state.calYear = jy;
    state.calMonth = jm;

    if (!API.isLiveMode()) {
      $('previewBanner').classList.remove('hidden');
    }

    bindGlobalEvents();
    initBaleMiniApp();

    try {
      const boot = await API.getBootstrap();
      state.services = boot.services || [];
      state.newsAndGuide = boot.news_and_guide || state.newsAndGuide;
      state.bookingRules = { ...state.bookingRules, ...(boot.booking_rules || {}) };

      if (boot.booking_rules?.working_hours) {
        const wh = J.toFaDigits(boot.booking_rules.working_hours.replace('-', ' تا '));
        const mb = J.toFaDigits(`${boot.booking_rules.morning_start} تا ${boot.booking_rules.morning_end}`);
        const fb = J.toFaDigits((boot.booking_rules.afternoon_followup_locked || '12:00-13:00').replace('-', ' تا '));
        $('infoWorkingHours').textContent = wh;
        $('infoMorningBlock').textContent = mb;
        $('infoFollowupBlock').textContent = fb;
        $('heroHoursBadge').textContent = `ساعات کاری: ${boot.booking_rules.working_days_label || cfg.WORKING_DAYS_LABEL}، ${wh}`;
      }

      renderGuideSteps();
      renderNews();
      renderPublicStats(boot.public_stats);
      renderRulesCategories();
      renderRulesList();
      loadAndRenderGuidesForms();
      populateServiceSelects();
      renderCalendar();
    } catch (err) {
      showToast(err.message || 'خطا در دریافت اطلاعات سامانه.', true);
    }
  }

  function applyOfficeBranding() {
    $('headerOfficeName').textContent = cfg.OFFICE_NAME;
    $('headerOfficeSubtitle').textContent = cfg.OFFICE_SUBTITLE;
    $('footerOfficeName').textContent = cfg.OFFICE_NAME;
    document.title = `${cfg.OFFICE_NAME} | سامانه پذیرش و پیگیری`;
  }

  /* ---------------- ۱. صفحه اصلی ---------------- */
  function renderGuideSteps() {
    const container = $('guideStepsContainer');
    const steps = state.newsAndGuide.guide_steps || [];
    if (steps.length === 0) {
      container.innerHTML = `<div class="card">راهنمای مراحل در حال به‌روزرسانی است.</div>`;
      return;
    }
    container.innerHTML = steps
      .map((s, idx) => `
        <div class="step-card">
          <span class="step-num">${J.toFaDigits(idx + 1)}</span>
          <div class="step-icon">${stepIconSvg(s.icon_or_image_url)}</div>
          <h4>${escapeHtml(s.title)}</h4>
          <p>${escapeHtml(s.summary)}</p>
        </div>
      `)
      .join('');
  }

  function renderPublicStats(stats) {
    const bar = $('publicStatsBar');
    if (!bar || !stats) return;
    const total = Number(stats.total_requests);
    const reviewed = Number(stats.reviewed_requests);
    const avgDays = Number(stats.avg_response_days);
    if (!Number.isFinite(total) || total < 0) return;
    $('statTotalReqs').textContent = `${J.toFaDigits(total)} مورد`;
    $('statReviewedReqs').textContent = `${J.toFaDigits(Number.isFinite(reviewed) ? reviewed : 0)} مورد`;
    $('statAvgDays').textContent = avgDays > 0 ? `حدود ${J.toFaDigits(avgDays)} روز کاری` : '—';
    bar.classList.remove('hidden');
  }

  function renderNews() {
    const container = $('newsContainer');
    const list = [
      ...(state.newsAndGuide.announcements || []),
      ...(state.newsAndGuide.news || []),
    ];
    if (list.length === 0) {
      container.innerHTML = `<div class="card">در حال حاضر اطلاعیه جدیدی ثبت نشده است.</div>`;
      return;
    }

    container.innerHTML = list
      .map((item) => {
        const isAnn = item.type === 'announcement';
        const prioClass = item.priority === 'urgent' ? 'is-urgent' : item.priority === 'important' ? 'is-important' : '';
        const badgeClass = item.priority === 'urgent' ? 'badge-danger' : isAnn ? 'badge-accent' : 'badge-info';
        const badgeText = item.template_kind && item.template_kind !== 'عمومی'
          ? item.template_kind
          : (item.priority === 'urgent' ? 'فوری' : isAnn ? 'اطلاعیه' : 'خبر');
        const srcTag = item.source_name && item.source_name !== 'اداره شهرستان'
          ? `<span class="badge" style="background:#f1f5f9;color:#334155;font-size:0.72rem;">منبع: ${escapeHtml(item.source_name)}</span>`
          : '';
        return `
          <article class="news-card ${prioClass}">
            ${item.has_media ? `<div class="news-media-slot" data-news-img="${escapeHtml(item.item_id)}" style="margin:-4px 0 6px; border-radius:10px; overflow:hidden;"></div>` : ''}
            <div class="news-meta">
              <div style="display:flex;gap:6px;flex-wrap:wrap;align-items:center;">
                <span class="badge ${badgeClass}">${escapeHtml(badgeText)}</span>
                ${srcTag}
              </div>
              <span>${J.toFaDigits(J.normalizeJalali(item.publish_date_jalali || ''))}</span>
            </div>
            <h4>${escapeHtml(item.title)}</h4>
            <p>${escapeHtml(item.summary)}</p>
            <button type="button" class="btn btn-outline" data-open-news="${escapeHtml(item.item_id)}" style="align-self:flex-start; padding:6px 14px; font-size:0.84rem;">
              مشاهده متن کامل
            </button>
          </article>
        `;
      })
      .join('');

    container.querySelectorAll('[data-news-img]').forEach(async (slot) => {
      const id = slot.dataset.newsImg;
      try {
        const m = await API.getNewsMediaBase64(id);
        if (m && m.has_media && m.kind === 'url') {
          slot.innerHTML = `<img src="${escapeHtml(m.url)}" style="width:100%; max-height:220px; object-fit:cover; display:block;" alt="" />`;
        } else if (m && m.has_media && m.kind === 'base64') {
          slot.innerHTML = `<img src="data:${escapeHtml(m.mimeType || 'image/png')};base64,${m.base64}" style="width:100%; max-height:220px; object-fit:cover; display:block;" alt="" />`;
        }
      } catch (e) {}
    });

    container.querySelectorAll('[data-open-news]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const item = list.find((x) => x.item_id === btn.dataset.openNews);
        if (!item) return;
        $('modalTitle').textContent = item.title;
        const srcText = item.source_name && item.source_name !== 'اداره شهرستان' ? ` | منبع: ${item.source_name}` : '';
        $('modalMeta').textContent = `تاریخ انتشار: ${J.toFaDigits(J.normalizeJalali(item.publish_date_jalali || ''))}${srcText}`;
        const bodyEl = $('modalBody');
        bodyEl.textContent = item.body || item.summary;
        if (item.source_url && /^https?:\/\//i.test(item.source_url)) {
          const linkWrap = document.createElement('div');
          linkWrap.style.marginTop = '14px';
          const a = document.createElement('a');
          a.href = item.source_url;
          a.target = '_blank';
          a.rel = 'noopener noreferrer';
          a.className = 'btn btn-outline';
          a.textContent = 'مشاهده خبر در پایگاه رسمی ←';
          linkWrap.appendChild(a);
          bodyEl.appendChild(linkWrap);
        }
        $('infoModal').classList.add('is-open');
      });
    });
  }

  /* ---------------- ۲. قوانین و مدارک (مخصوص موضوعات متقاضی‌محور) ---------------- */
  function getPublicApplicantServices() {
    return state.services.filter((s) => s.allow_intake !== false && s.category !== 'امورات جاری');
  }

  function getServiceGroup(s) {
    if (s && (s.service_group === 'مسکن' || s.service_group === 'املاک' || s.service_group === 'سایر')) {
      return s.service_group;
    }
    const sid = String((s && s.service_id) || '').trim().toUpperCase();
    const sname = String((s && s.service_name) || '');
    if (['SRV-01', 'SRV-02', 'SRV-03'].includes(sid)) return 'مسکن';
    if (['SRV-04', 'SRV-05', 'SRV-12', 'SRV-13', 'SRV-14', 'SRV-15'].includes(sid)) return 'املاک';
    if (sid === 'SRV-OTHER') return 'سایر';
    if (/نهضت|جوانی|معاملات ثانویه/.test(sname)) return 'مسکن';
    if (/املاک|تصرف|عرصه|اخذ سند|صدور سند|سابقه|فرم ج|نقشه‌برداری|قراردادهای واگذاری|الحاق/.test(sname)) return 'املاک';
    return 'سایر';
  }

  function renderRulesCategories() {
    const publicServices = getPublicApplicantServices();
    const active = state.activeCategory === 'همه' ? 'همه موضوعات' : state.activeCategory;
    const housing = publicServices.filter((s) => getServiceGroup(s) === 'مسکن');
    const land = publicServices.filter((s) => getServiceGroup(s) === 'املاک');
    const other = publicServices.filter((s) => getServiceGroup(s) !== 'مسکن' && getServiceGroup(s) !== 'املاک');

    const activeSrvObj = publicServices.find((s) => s.service_id === active);
    const activeGroup = active.startsWith('GROUP:')
      ? active.slice(6)
      : (activeSrvObj ? getServiceGroup(activeSrvObj) : 'ALL');

    const topTabs = [
      { key: 'همه موضوعات', label: 'همه موضوعات', isAct: active === 'همه موضوعات', accent: '#1e3a5f' },
      { key: 'GROUP:مسکن', label: '🏠 بخش مسکن', isAct: active === 'GROUP:مسکن' || activeGroup === 'مسکن', accent: '#0369a1' },
      { key: 'GROUP:املاک', label: '🗺 بخش املاک', isAct: active === 'GROUP:املاک' || activeGroup === 'املاک', accent: '#15803d' },
    ];

    const mainTabBtn = (t) => `
      <button type="button" data-cat="${escapeHtml(t.key)}" class="rules-main-tab" style="
        appearance:none; cursor:pointer; font-family:inherit;
        padding:10px 18px; border-radius:10px 10px 2px 2px;
        font-size:0.93rem; font-weight:800; line-height:1.3;
        border:1.5px solid ${t.isAct ? t.accent : '#cbd5e1'};
        border-bottom:3px solid ${t.isAct ? t.accent : '#cbd5e1'};
        background:${t.isAct ? t.accent : '#f8fafc'};
        color:${t.isAct ? '#ffffff' : '#334155'};
        box-shadow:${t.isAct ? '0 3px 10px rgba(15,23,42,0.14)' : 'none'};
        transition:all 0.15s ease;
      ">${escapeHtml(t.label)}</button>
    `;

    const subChipBtn = (srv, accent) => {
      const label = srv.service_name || srv.service_id;
      const isAct = active === srv.service_id;
      return `
        <button type="button" data-cat="${escapeHtml(srv.service_id)}" class="rules-sub-item" style="
          appearance:none; cursor:pointer; font-family:inherit;
          padding:5px 12px; border-radius:999px;
          font-size:0.81rem; font-weight:${isAct ? '700' : '500'}; line-height:1.4;
          border:1px solid ${isAct ? accent : '#cbd5e1'};
          background:${isAct ? accent : '#ffffff'};
          color:${isAct ? '#ffffff' : '#334155'};
          transition:all 0.15s ease;
        ">↳ ${escapeHtml(label)}</button>
      `;
    };

    const subSectionHtml = (title, accent, bg, border, list) => !list.length ? '' : `
      <div style="display:flex; flex-direction:column; gap:8px; background:${bg}; border:1px solid ${border}; border-top:3px solid ${accent}; border-radius:8px; padding:10px 12px;">
        <div style="font-size:0.87rem; font-weight:800; color:${accent}; border-bottom:1px solid ${border}; padding-bottom:6px;">
          ${title}
        </div>
        <div style="display:flex; flex-wrap:wrap; gap:6px; padding-right:4px;">
          ${list.map((srv) => subChipBtn(srv, accent)).join('')}
        </div>
      </div>
    `;

    const showAll = active === 'همه موضوعات';
    const subRows = showAll
      ? subSectionHtml('🏠 زیرمجموعه‌های بخش مسکن', '#0369a1', '#f0f9ff', '#bae6fd', housing) +
        subSectionHtml('🗺 زیرمجموعه‌های بخش املاک', '#15803d', '#f0fdf4', '#bbf7d0', land) +
        subSectionHtml('📌 سایر موارد', '#475569', '#f8fafc', '#e2e8f0', other)
      : (activeGroup === 'مسکن'
        ? subSectionHtml('🏠 زیرمجموعه‌های بخش مسکن', '#0369a1', '#f0f9ff', '#bae6fd', housing)
        : (activeGroup === 'املاک'
          ? subSectionHtml('🗺 زیرمجموعه‌های بخش املاک', '#15803d', '#f0fdf4', '#bbf7d0', land)
          : subSectionHtml('📌 سایر موارد', '#475569', '#f8fafc', '#e2e8f0', other)));

    const el = $('rulesCategories');
    el.style.display = 'flex';
    el.style.flexDirection = 'column';
    el.style.alignItems = 'stretch';
    el.style.gap = '10px';
    el.style.width = '100%';
    el.innerHTML = `
      <div style="display:flex; flex-wrap:wrap; gap:8px; align-items:flex-end; border-bottom:2px solid #e2e8f0; padding-bottom:8px;">
        ${topTabs.map(mainTabBtn).join('')}
      </div>
      <div style="display:flex; flex-direction:column; gap:8px;">
        ${subRows}
      </div>
    `;

    el.querySelectorAll('[data-cat]').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.activeCategory = btn.dataset.cat;
        renderRulesCategories();
        renderRulesList();
      });
    });
  }

  function renderRuleCardHtml(s) {
    const grp = getServiceGroup(s);
    const grpBadge = grp === 'مسکن'
      ? '<span class="badge" style="background:#e0f2fe; color:#0369a1;">🏠 بخش مسکن</span>'
      : grp === 'املاک'
        ? '<span class="badge" style="background:#dcfce7; color:#15803d;">🗺 بخش املاک</span>'
        : '<span class="badge" style="background:#f1f5f9; color:#475569;">سایر موارد</span>';
    return `
      <div class="card">
        <div class="rule-card-head">
          <div>
            <div style="margin-bottom:6px;">${grpBadge}</div>
            <h3>${escapeHtml(s.service_name)}</h3>
            <p>${escapeHtml(s.short_description)}</p>
          </div>
          <div style="display:flex; flex-direction:column; align-items:flex-end; gap:8px;">
            <div style="display:flex; gap:6px; flex-wrap:wrap;">
              <span class="badge badge-accent">زمان رسیدگی: حدود ${J.toFaDigits(s.sla_hours)} ساعت کاری</span>
              <span class="badge ${s.requires_in_person ? 'badge-info' : 'badge-success'}">${s.requires_in_person ? `امکان مراجعه حضوری (حدود ${J.toFaDigits(s.estimated_duration_min)} دقیقه؛ هماهنگی زمان برای کاهش معطلی)` : 'قابل انجام به‌صورت غیرحضوری'}</span>
            </div>
            <button type="button" class="btn btn-primary" data-start-service="${escapeHtml(s.service_id)}">شروع ثبت درخواست ←</button>
          </div>
        </div>
        <div class="rule-cols">
          <div class="rule-box">
            <h4>شرایط و نکات مهم</h4>
            <ul class="clean-list">
              ${(s.rules || []).map((r) => `<li>${escapeHtml(r)}</li>`).join('') || '<li>مورد خاصی ثبت نشده است.</li>'}
            </ul>
          </div>
          <div class="rule-box">
            <h4>مدارک مورد نیاز</h4>
            <ul class="clean-list">
              ${(s.required_docs || []).map((d) => `<li>${escapeHtml(d)}</li>`).join('') || '<li>مدرک الزامی ثبت نشده است.</li>'}
            </ul>
          </div>
        </div>
      </div>
    `;
  }

  function renderRulesList() {
    const q = J.toEnDigits($('rulesSearch').value || '').trim().toLowerCase();
    const active = state.activeCategory === 'همه' ? 'همه موضوعات' : state.activeCategory;
    const filtered = getPublicApplicantServices().filter((s) => {
      const grp = getServiceGroup(s);
      const catOk = active === 'همه موضوعات'
        || (active.startsWith('GROUP:') && grp === active.slice(6))
        || s.service_id === active
        || s.category === active;
      if (!catOk) return false;
      if (!q) return true;
      const hay = [s.service_name, grp, s.short_description, ...(s.rules || []), ...(s.required_docs || [])].join(' ').toLowerCase();
      return hay.includes(q);
    });

    const container = $('rulesListContainer');
    if (filtered.length === 0) {
      container.innerHTML = `<div class="card">موضوعی مطابق جست‌وجوی شما یافت نشد.</div>`;
      return;
    }

    const housing = filtered.filter((s) => getServiceGroup(s) === 'مسکن');
    const land = filtered.filter((s) => getServiceGroup(s) === 'املاک');
    const other = filtered.filter((s) => getServiceGroup(s) !== 'مسکن' && getServiceGroup(s) !== 'املاک');
    const sectionHtml = (title, color, list) => !list.length ? '' : `
      <div style="margin:14px 0 8px; padding:8px 14px; border-right:4px solid ${color}; background:#f8fafc; border-radius:8px; font-weight:800; color:var(--text);">${title}</div>
      ${list.map(renderRuleCardHtml).join('')}
    `;

    container.innerHTML =
      sectionHtml('🏠 خدمات بخش مسکن', '#0369a1', housing) +
      sectionHtml('🗺 خدمات بخش املاک', '#15803d', land) +
      sectionHtml('📌 سایر درخواست‌ها', '#64748b', other);

    container.querySelectorAll('[data-start-service]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const sid = btn.dataset.startService;
        navigateTo('intake');
        $('tabIntakeMain')?.click();
        setIntakeStep(1);
        $('intakeServiceSelect').value = sid;
        onSelectIntakeService(sid);
      });
    });
  }

  let cachedGuidesForms = [];
  let activeGfFilter = 'ALL';

  async function loadAndRenderGuidesForms() {
    const box = $('guidesFormsContainer');
    if (!box) return;
    try {
      cachedGuidesForms = (await API.getGuidesAndForms('')) || [];
    } catch (e) {
      cachedGuidesForms = [];
    }
    renderGuidesForms();
    document.querySelectorAll('[data-gffilter]').forEach((chip) => {
      chip.onclick = () => {
        activeGfFilter = chip.dataset.gffilter;
        document.querySelectorAll('[data-gffilter]').forEach((c) => c.classList.toggle('is-active', c === chip));
        renderGuidesForms();
      };
    });
  }

  function renderGuidesForms() {
    const box = $('guidesFormsContainer');
    if (!box) return;
    const q = J.toEnDigits(($('rulesSearch') && $('rulesSearch').value) || '').trim().toLowerCase();
    const list = cachedGuidesForms.filter((g) => {
      const typeOk = activeGfFilter === 'ALL' || g.doc_type === activeGfFilter;
      if (!typeOk) return false;
      if (!q) return true;
      const hay = [g.title, g.description, g.doc_type, g.external_system_name].join(' ').toLowerCase();
      return hay.includes(q);
    });
    if (!list.length) {
      box.innerHTML = '<div style="grid-column:1/-1; color:var(--text-muted); font-size:0.88rem;">در حال حاضر فایل راهنما یا فرم خامی ثبت نشده است.</div>';
      return;
    }
    box.innerHTML = list.map((g) => {
      const noVisit = String(g.next_step_type || '').includes('نیازی');
      const stepCls = noVisit ? 'badge-success' : 'badge-info';
      const isAudio = Boolean(g.is_audio || g.doc_type === 'راهنمای صوتی');
      const dlBtn = g.download_kind === 'direct_url' && g.direct_url
        ? `<a class="btn btn-primary" href="${escapeHtml(g.direct_url)}" target="_blank" rel="noopener noreferrer" style="padding:6px 12px; font-size:0.82rem;">${isAudio ? 'شنیدن راهنمای صوتی' : 'دانلود PDF'}</a>`
        : g.download_kind === 'drive_proxy'
          ? `<button type="button" class="btn btn-primary" data-dl-gf="${escapeHtml(g.doc_id)}" data-is-audio="${isAudio ? '1' : '0'}" style="padding:6px 12px; font-size:0.82rem;">${isAudio ? 'شنیدن راهنمای صوتی' : 'دانلود PDF'}</button>`
          : g.download_kind === 'bale_only'
            ? `<span class="badge" style="font-size:0.78rem;">دریافت از پیام‌رسان بله</span>`
            : '';
      const extBtn = g.external_system_url
        ? `<a class="btn btn-outline" href="${escapeHtml(g.external_system_url)}" target="_blank" rel="noopener noreferrer" style="padding:6px 12px; font-size:0.82rem;">ورود به ${escapeHtml(g.external_system_name || 'سامانه')} ←</a>`
        : '';
      return `
        <article class="news-card">
          <div class="news-meta">
            <span class="badge badge-accent">${escapeHtml(g.doc_type)}</span>
            <span class="badge ${stepCls}">${escapeHtml(g.next_step_type)}</span>
          </div>
          <h4>${escapeHtml(g.title)}</h4>
          <p style="white-space:pre-line; line-height:1.85;">${escapeHtml(g.description || '')}</p>
          <div style="display:flex; gap:8px; flex-wrap:wrap; margin-top:auto;">
            ${dlBtn}
            ${extBtn}
          </div>
          <div class="audio-slot" data-audio-slot="${escapeHtml(g.doc_id)}"></div>
        </article>`;
    }).join('');

    box.querySelectorAll('[data-dl-gf]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const docId = btn.dataset.dlGf;
        const isAudio = btn.dataset.isAudio === '1';
        btn.disabled = true;
        try {
          const f = await API.getGuideFileBase64(docId);
          const bin = atob(f.base64);
          const arr = new Uint8Array(bin.length);
          for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
          const blob = new Blob([arr], { type: f.mimeType || (isAudio ? 'audio/mpeg' : 'application/pdf') });
          const objUrl = URL.createObjectURL(blob);
          if (isAudio) {
            const slot = box.querySelector(`[data-audio-slot="${docId}"]`);
            if (slot) {
              slot.innerHTML = `<audio class="audio-guide-player" controls autoplay src="${objUrl}"></audio>`;
            }
          } else {
            const a = document.createElement('a');
            a.href = objUrl;
            a.download = f.name || (docId + '.pdf');
            a.click();
          }
        } catch (err) {
          showToast(err.message || 'خطا در دریافت فایل.', true);
        } finally {
          btn.disabled = false;
        }
      });
    });
  }

  /* ---------------- ۳. ثبت درخواست و پیگیری روند ---------------- */
  function populateServiceSelects() {
    // ثبت درخواست فقط شامل امورات متقاضی محور (+ گزینه «سایر درخواست‌ها») در یک منوی کشویی واحد است
    const intakeItems = state.services.filter((s) => s.allow_intake !== false && s.category !== 'امورات جاری');
    const renderGroupOpt = (label, list) => !list.length ? '' : `<optgroup label="${label}">${list.map((s) => `<option value="${escapeHtml(s.service_id)}">${escapeHtml(s.service_name)}</option>`).join('')}</optgroup>`;
    const hItems = intakeItems.filter((s) => getServiceGroup(s) === 'مسکن');
    const lItems = intakeItems.filter((s) => getServiceGroup(s) === 'املاک');
    const oItems = intakeItems.filter((s) => getServiceGroup(s) !== 'مسکن' && getServiceGroup(s) !== 'املاک');
    $('intakeServiceSelect').innerHTML = `<option value="">— یک موضوع را انتخاب کنید —</option>` +
      renderGroupOpt('🏠 بخش مسکن', hItems) +
      renderGroupOpt('🗺 بخش املاک', lItems) +
      renderGroupOpt('📌 سایر موارد', oItems);

    const allOpts = state.services
      .map((s) => `<option value="${escapeHtml(s.service_id)}">${escapeHtml(s.service_name)}</option>`)
      .join('');
    $('fbRelatedService').innerHTML = `<option value="">— عمومی / نامشخص —</option>${allOpts}`;
  }

  function getSelectedService() {
    return state.services.find((s) => s.service_id === state.selectedServiceId) || null;
  }

  function onSelectIntakeService(serviceId) {
    state.selectedServiceId = serviceId;
    state.selectedDateJalali = '';
    state.selectedDateIso = '';
    state.selectedSlot = '';

    const preview = $('intakeServicePreview');
    const btnNext = $('btnToStep2');
    const srv = getSelectedService();

    if (!srv) {
      preview.classList.add('hidden');
      btnNext.disabled = true;
      return;
    }

    const docs = srv.required_docs || [];
    const rules = srv.rules || [];

    preview.innerHTML = `
      <div class="alert alert-info" style="margin-top:16px;">
        <strong>${escapeHtml(srv.service_name)}</strong> — مهلت استاندارد رسیدگی: <strong>${J.toFaDigits(srv.sla_hours)} ساعت کاری</strong>
        | نوع مراجعه: <strong>${srv.requires_in_person ? `حضوری (حدود ${J.toFaDigits(srv.estimated_duration_min)} دقیقه)` : 'غیرحضوری'}</strong>
      </div>

      ${rules.length ? `
        <div style="margin-top:14px;">
          <h4 style="margin:0 0 8px; color:var(--primary);">قوانین این خدمت:</h4>
          <ul class="clean-list">${rules.map((r) => `<li>${escapeHtml(r)}</li>`).join('')}</ul>
        </div>
      ` : ''}

      <div class="poka-checklist">
        <h4 style="margin:0 0 10px; color:var(--primary);">چک‌لیست پیشگیری از نقص مدارک (لطفاً تمام موارد را تایید کنید):</h4>
        ${docs.map((d, i) => `
          <label class="check-row" id="chkRow_${i}">
            <input type="checkbox" class="poka-chk" data-idx="${i}" />
            <span>${escapeHtml(d)}</span>
          </label>
        `).join('')}
        <label class="check-row" id="chkRowFinal">
          <input type="checkbox" class="poka-chk" data-idx="final" />
          <span><strong>تایید می‌کنم تمامی قوانین فوق را مطالعه کرده و مدارک کامل را آماده کرده‌ام.</strong></span>
        </label>
      </div>
    `;

    preview.classList.remove('hidden');
    btnNext.disabled = true;

    const checks = preview.querySelectorAll('.poka-chk');
    checks.forEach((chk) => {
      chk.addEventListener('change', () => {
        chk.closest('.check-row').classList.toggle('is-checked', chk.checked);
        const allChecked = Array.from(checks).every((c) => c.checked);
        btnNext.disabled = !allChecked;
      });
    });

    $('intakeSelectedServiceLabel').value = srv.service_name;
    $('intakeUploadLabel').textContent = srv.requires_upload
      ? `بارگذاری تصویر مدارک الزامی است * (حداکثر ${J.toFaDigits(cfg.MAX_FILES)} فایل، هر فایل ${J.toFaDigits(cfg.MAX_FILE_MB)} مگابایت)`
      : `بارگذاری مدارک (اختیاری — حداکثر ${J.toFaDigits(cfg.MAX_FILES)} فایل، هر فایل ${J.toFaDigits(cfg.MAX_FILE_MB)} مگابایت)`;
  }

  function setIntakeStep(step) {
    [1, 2, 3, 4].forEach((n) => {
      $(`intakeStep${n}`).classList.toggle('hidden', n !== step);
    });
    document.querySelectorAll('#wizardIndicator .w-step').forEach((el) => {
      const n = Number(el.dataset.step);
      el.classList.toggle('is-active', n === step);
      el.classList.toggle('is-done', n < step);
    });

    if (step === 3) {
      const srv = getSelectedService();
      const isInPerson = srv?.requires_in_person;
      $('inPersonBookingArea').classList.toggle('hidden', !isInPerson);
      $('bookingBlockNotice').classList.toggle('hidden', !isInPerson);
      $('remoteServiceArea').classList.toggle('hidden', isInPerson);
      if (isInPerson) renderCalendar();
    }
  }

  function handleSelectedFiles(fileList) {
    const incoming = Array.from(fileList || []);
    for (const file of incoming) {
      if (state.selectedFiles.length >= cfg.MAX_FILES) {
        showToast(`حداکثر ${J.toFaDigits(cfg.MAX_FILES)} فایل مجاز است.`, true);
        break;
      }
      const ext = '.' + (file.name.split('.').pop() || '').toLowerCase();
      if (!cfg.ALLOWED_EXTENSIONS.includes(ext)) {
        showToast(`فرمت فایل «${file.name}» مجاز نیست.`, true);
        continue;
      }
      if (file.size > cfg.MAX_FILE_MB * 1024 * 1024) {
        showToast(`حجم فایل «${file.name}» بیشتر از ${J.toFaDigits(cfg.MAX_FILE_MB)} مگابایت است.`, true);
        continue;
      }
      state.selectedFiles.push(file);
    }
    renderSelectedFiles();
  }

  function renderSelectedFiles() {
    $('selectedFilesList').innerHTML = state.selectedFiles
      .map((f, idx) => `
        <div class="file-item">
          <span>${escapeHtml(f.name)} <small style="color:var(--text-muted);">(${J.toFaDigits((f.size / 1024).toFixed(0))} KB)</small></span>
          <button type="button" class="file-remove" data-rm-file="${idx}">حذف</button>
        </div>
      `)
      .join('');
    $('selectedFilesList').querySelectorAll('[data-rm-file]').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.selectedFiles.splice(Number(btn.dataset.rmFile), 1);
        renderSelectedFiles();
      });
    });
  }

  function renderCalendar() {
    const container = $('jalaliCalendarContainer');
    if (!container) return;
    J.renderJalaliCalendar(container, {
      year: state.calYear,
      month: state.calMonth,
      selectedJalali: state.selectedDateJalali,
      closedWeekdays: state.bookingRules.closed_weekdays || [4, 5],
      holidaysJalali: state.bookingRules.holidays_jalali || [],
      maxDaysAhead: state.bookingRules.max_days_ahead || 30,
      onMonthChange: (y, m) => {
        state.calYear = y;
        state.calMonth = m;
        renderCalendar();
      },
      onSelect: (jStr, isoStr) => {
        state.selectedDateJalali = jStr;
        state.selectedDateIso = isoStr;
        state.selectedSlot = '';
        renderCalendar();
        loadSlotsForDate(jStr, isoStr);
      },
    });
  }

  async function loadSlotsForDate(jStr, isoStr) {
    const statusBox = $('slotsStatusBox');
    const grid = $('slotsContainer');
    statusBox.className = 'alert alert-info';
    statusBox.innerHTML = `<span class="loading-spinner dark"></span> در حال بررسی ساعت‌های آزاد برای ${J.formatJalaliPretty(jStr)}...`;
    grid.innerHTML = '';

    try {
      const res = await API.getAvailableSlots(state.selectedServiceId, jStr, isoStr);
      if (!res.is_working_day) {
        statusBox.className = 'alert alert-warn';
        statusBox.textContent = res.reason || 'این روز تعطیل است.';
        return;
      }
      const slots = res.slots || [];
      const openCount = slots.filter((s) => s.available).length;
      if (openCount === 0) {
        statusBox.className = 'alert alert-warn';
        statusBox.textContent = `تمام نوبت‌های صبح ${J.formatJalaliPretty(jStr)} تکمیل است. لطفاً روز دیگری انتخاب کنید.`;
        return;
      }

      statusBox.className = 'alert alert-success';
      statusBox.textContent = `${J.toFaDigits(openCount)} زمان آزاد در ${J.formatJalaliPretty(jStr)}`;

      grid.innerHTML = slots
        .map((s) => `
          <button type="button" class="slot-btn ${state.selectedSlot === s.slot ? 'is-selected' : ''}" data-slot="${escapeHtml(s.slot)}" ${!s.available ? 'disabled' : ''}>
            ${J.toFaDigits(s.start)} تا ${J.toFaDigits(s.end)}
            <small>${s.available ? (s.capacity_level === 'limited' ? 'ظرفیت محدود' : 'آزاد') : (s.reason || 'تکمیل')}</small>
          </button>
        `)
        .join('');

      grid.querySelectorAll('.slot-btn:not([disabled])').forEach((btn) => {
        btn.addEventListener('click', () => {
          state.selectedSlot = btn.dataset.slot;
          grid.querySelectorAll('.slot-btn').forEach((b) => b.classList.remove('is-selected'));
          btn.classList.add('is-selected');
        });
      });
    } catch (err) {
      statusBox.className = 'alert alert-danger';
      statusBox.textContent = err.message || 'خطا در دریافت ساعت‌های آزاد.';
    }
  }

  async function submitIntake() {
    const srv = getSelectedService();
    if (!srv) return;
    if (srv.requires_in_person && (!state.selectedDateJalali || !state.selectedSlot)) {
      showToast('لطفاً روز و ساعت آزاد را از تقویم انتخاب کنید.', true);
      return;
    }

    const btn = $('btnSubmitRequest');
    const origText = btn.textContent;
    btn.disabled = true;
    btn.innerHTML = `<span class="loading-spinner"></span> در حال ثبت درخواست و بارگذاری مدارک...`;

    try {
      const encodedFiles = await Promise.all(state.selectedFiles.map((f) => API.fileToBase64(f)));
      const isForOther = Boolean($('intakeForOther')?.checked);
      const payload = {
        full_name: $('intakeFullName').value.trim(),
        national_id: J.toEnDigits($('intakeNationalId').value).replace(/\D/g, ''),
        phone: J.toEnDigits($('intakePhone').value).replace(/\D/g, ''),
        is_for_other: isForOther,
        rep_name: isForOther ? $('intakeRepName').value.trim() : '',
        rep_phone: isForOther ? J.toEnDigits($('intakeRepPhone').value).replace(/\D/g, '') : '',
        service_id: srv.service_id,
        checklist_confirmed: true,
        description: $('intakeDescription').value.trim(),
        appointment_date_jalali: srv.requires_in_person ? state.selectedDateJalali : '',
        appointment_date_iso: srv.requires_in_person ? state.selectedDateIso : '',
        appointment_slot: srv.requires_in_person ? state.selectedSlot : '',
        files: encodedFiles,
      };

      const res = await API.submitRequest(payload);
      renderReceipt(res);
      setIntakeStep(4);
      showToast('درخواست شما با موفقیت ثبت شد.');

      // پاک‌سازی فرم برای ثبت بعدی
      state.selectedFiles = [];
      renderSelectedFiles();
    } catch (err) {
      showToast(err.message || 'خطا در ثبت درخواست.', true);
    } finally {
      btn.disabled = false;
      btn.textContent = origText;
    }
  }

  function renderReceipt(res) {
    $('receiptContent').innerHTML = `
      <span class="badge badge-success" style="font-size:0.9rem; padding:5px 14px;">درخواست با موفقیت ثبت شد</span>
      <h3 style="margin:14px 0 6px; color:var(--primary);">رسید ثبت درخواست و کد رهگیری</h3>
      <p style="margin:0; color:var(--text-muted);">لطفاً این کد رهگیری را برای پیگیری آنلاین نزد خود نگه دارید.</p>

      <div class="tracking-code-pill">${escapeHtml(res.request_id)}</div>
      <div class="no-print" style="margin-bottom:14px;">
        <button type="button" class="btn btn-outline" id="btnCopyReqCode">کپی کد رهگیری</button>
        <button type="button" class="btn btn-outline" onclick="window.print()">چاپ رسید</button>
      </div>
      ${res.bale_notify_url && /^https:\/\/ble\.ir\//i.test(String(res.bale_notify_url)) ? `
      <div class="no-print" style="margin:0 auto 16px; max-width:460px; padding:12px 14px; border-radius:12px; border:1px solid #99f6e4; background:linear-gradient(135deg,#f0fdfa,#ecfdf5); text-align:center;">
        <div style="font-weight:700; color:#115e59; font-size:0.92rem; margin-bottom:4px;">📲 فعال‌سازی اطلاع‌رسانی خودکار در بله</div>
        <div style="color:#334155; font-size:0.8rem; line-height:1.6; margin-bottom:9px;">برای دریافت خودکار تغییر وضعیت و پیام‌های این درخواست، دکمه زیر را بزنید و در ربات فقط «شروع» را لمس کنید.</div>
        <a href="${escapeHtml(String(res.bale_notify_url))}" target="_blank" rel="noopener noreferrer" class="btn btn-primary" style="display:inline-flex; align-items:center; justify-content:center; gap:6px; background:#0f766e; border-color:#0f766e; text-decoration:none;">فعال‌سازی پیام در بله ←</a>
      </div>` : ''}

      <div class="summary-grid">
        <div class="summary-item"><span>نام خدمت</span><strong>${escapeHtml(res.service_name)}</strong></div>
        <div class="summary-item"><span>زمان ثبت</span><strong>${J.toFaDigits(res.created_jalali)}</strong></div>
        ${res.appointment_jalali ? `<div class="summary-item"><span>نوبت حضوری</span><strong>${J.formatJalaliPretty(res.appointment_jalali)} | ${J.toFaDigits(res.appointment_slot.replace('-', ' تا '))}</strong></div>` : `<div class="summary-item"><span>نوع رسیدگی</span><strong>غیرحضوری</strong></div>`}
        <div class="summary-item"><span>مهلت استاندارد رسیدگی</span><strong>${J.toFaDigits(res.sla_deadline_jalali)}</strong></div>
        <div class="summary-item"><span>تاریخ پیگیری بعدی</span><strong>${J.toFaDigits(res.next_followup_date || '—')}</strong></div>
        <div class="summary-item"><span>تعداد مدارک بارگذاری‌شده</span><strong>${J.toFaDigits(res.uploaded_count || 0)} فایل</strong></div>
      </div>

      <div class="no-print" style="display:flex; gap:10px; justify-content:center; flex-wrap:wrap; margin-top:16px;">
        <button type="button" class="btn btn-primary" id="btnGoTrackNow">رفتن به پورتال پیگیری</button>
        <button type="button" class="btn btn-outline" id="btnNewRequest">ثبت درخواست جدید</button>
      </div>
    `;

    $('btnCopyReqCode').addEventListener('click', () => {
      navigator.clipboard?.writeText(res.request_id);
      showToast('کد رهگیری کپی شد.');
    });
    $('btnGoTrackNow').addEventListener('click', () => {
      $('trackRequestId').value = res.request_id;
      navigateTo('track');
    });
    $('btnNewRequest').addEventListener('click', () => {
      $('intakeServiceSelect').value = '';
      onSelectIntakeService('');
      $('intakeFullName').value = '';
      $('intakeNationalId').value = '';
      $('intakePhone').value = '';
      $('intakeDescription').value = '';
      setIntakeStep(1);
    });
  }

  /* ---------------- ۴. پورتال پیگیری و CSAT ---------------- */
  async function handleTrackSubmit(e) {
    e.preventDefault();
    const nid = J.toEnDigits($('trackNationalId').value).replace(/\D/g, '');
    const rid = J.toEnDigits($('trackRequestId').value).trim().toUpperCase();
    const box = $('trackResultContainer');

    if (!J.isValidIranianNationalId(nid)) {
      showToast('لطفاً کد ملی ۱۰ رقمی معتبر وارد کنید.', true);
      return;
    }
    if (!rid) {
      showToast('لطفاً کد رهگیری پرونده را وارد کنید.', true);
      return;
    }

    const btn = $('btnTrackSubmit');
    btn.disabled = true;
    btn.innerHTML = `<span class="loading-spinner"></span> در حال جست‌وجو...`;

    try {
      const data = await API.trackRequest(nid, rid);
      state.currentTracked = { nid, rid, data };
      state.selectedCsatScore = 0;
      renderTrackResult(data);
      box.classList.remove('hidden');
    } catch (err) {
      box.classList.remove('hidden');
      box.innerHTML = `<div class="alert alert-danger">${escapeHtml(err.message)}</div>`;
    } finally {
      btn.disabled = false;
      btn.textContent = 'جست‌وجو و نمایش وضعیت';
    }
  }

  function renderTrackResult(d) {
    const box = $('trackResultContainer');
    const stages = d.stages || [
      { step: 1, label: 'ثبت درخواست و تشکیل پرونده' },
      { step: 2, label: 'بررسی مدارک و کارشناسی' },
      { step: 3, label: 'تایید و آماده‌سازی نهایی' },
      { step: 4, label: 'تکمیل پرونده' },
    ];

    const statusBadgeClass = d.is_defect
      ? 'badge-warn'
      : d.is_cancelled
        ? 'badge-danger'
        : d.stage_number === 4
          ? 'badge-success'
          : 'badge-info';

    const stagesHtml = stages
      .map((st) => {
        let cls = 'p-stage';
        if (d.is_defect && st.step === d.stage_number) cls += ' is-defect';
        else if (st.step < d.stage_number || d.stage_number === 4) cls += ' is-done';
        else if (st.step === d.stage_number) cls += ' is-current';
        return `
          <div class="${cls}">
            <div class="p-dot">${st.step < d.stage_number || d.stage_number === 4 ? '✓' : J.toFaDigits(st.step)}</div>
            <strong style="font-size:0.86rem;">${escapeHtml(st.label)}</strong>
          </div>
        `;
      })
      .join('');

    let csatHtml = '';
    if (d.can_submit_csat) {
      csatHtml = `
        <div class="card" style="background:var(--surface-alt); margin-top:20px; text-align:center;">
          <h4 style="margin:0 0 4px; color:var(--primary);">نظرسنجی رضایت از خدمات</h4>
          <p style="margin:0; font-size:0.86rem; color:var(--text-muted);">لطفاً میزان رضایت خود را از ۱ تا ۵ ستاره ثبت کنید.</p>
          <div class="stars" id="csatStars">
            ${[1, 2, 3, 4, 5].map((n) => `<button type="button" class="star-btn" data-star="${n}" aria-label="${n} ستاره">★</button>`).join('')}
          </div>
          <div class="field" style="max-width:460px; margin:10px auto;">
            <textarea id="csatComment" rows="2" placeholder="نظر یا پیشنهاد تکمیلی شما (اختیاری)..."></textarea>
          </div>
          <button type="button" class="btn btn-accent" id="btnSubmitCsat" disabled>ثبت امتیاز رضایت</button>
        </div>
      `;
    } else if (d.csat_score) {
      csatHtml = `
        <div class="alert alert-success" style="margin-top:20px; text-align:center;">
          امتیاز رضایت شما ثبت شده است: <strong>${'★'.repeat(d.csat_score)}${'☆'.repeat(5 - d.csat_score)}</strong> (${J.toFaDigits(d.csat_score)} از ۵) — سپاس از همراهی شما.
        </div>
      `;
    }

    box.innerHTML = `
      <div style="display:flex; justify-content:space-between; align-items:center; gap:12px; flex-wrap:wrap;">
        <div>
          <h3 style="margin:0; color:var(--primary);">${escapeHtml(d.service_name)}</h3>
          <span style="font-size:0.85rem; color:var(--text-muted);">کد رهگیری: <strong dir="ltr">${escapeHtml(d.request_id)}</strong> | متقاضی: ${escapeHtml(d.full_name)}</span>
        </div>
        <span class="badge ${statusBadgeClass}" style="font-size:0.9rem; padding:6px 14px;">${escapeHtml(d.status)}</span>
      </div>

      ${d.is_defect ? `<div class="alert alert-warn" style="margin-top:14px;"><strong>توجه: نقص مدارک ثبت شده است.</strong> لطفاً یادداشت کارشناس را در زیر مطالعه و نسبت به رفع آن اقدام فرمایید.</div>` : ''}

      <div class="progress-track">${stagesHtml}</div>

      <div class="summary-grid">
        <div class="summary-item"><span>تاریخ ثبت</span><strong>${J.toFaDigits(J.normalizeJalali(d.created_jalali || '—'))}</strong></div>
        <div class="summary-item"><span>نوبت حضوری</span><strong>${d.appointment_jalali ? `${J.toFaDigits(J.normalizeJalali(d.appointment_jalali))} | ${J.toFaDigits((d.appointment_slot || '').replace('-', ' تا '))}` : 'غیرحضوری'}</strong></div>
        <div class="summary-item"><span>تاریخ پیگیری بعدی</span><strong>${J.toFaDigits(J.normalizeJalali(d.next_followup_date || '—'))}</strong></div>
        <div class="summary-item"><span>مهلت استاندارد رسیدگی</span><strong>${J.toFaDigits(J.normalizeJalali(d.sla_deadline_jalali || '—'))}</strong></div>
      </div>

      <div class="alert alert-info">
        <strong>یادداشت کارشناس:</strong> ${escapeHtml(d.staff_note || 'یادداشت جدیدی ثبت نشده است.')}
      </div>

      <div class="card" style="margin-top:16px; background:#f8fafc;">
        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px; margin-bottom:10px;">
          <h4 style="margin:0; color:var(--primary);">گفت‌وگوی مستقیم با کارشناس رسیدگی‌کننده</h4>
          <button type="button" class="btn btn-outline" id="btnRefreshCaseMsgs" style="padding:4px 10px; font-size:0.8rem;">بروزرسانی پیام‌ها</button>
        </div>
        <div id="caseMsgsList" style="display:flex; flex-direction:column; gap:8px; max-height:260px; overflow-y:auto; margin-bottom:12px;">
          <span style="font-size:0.84rem; color:var(--text-muted);">در حال دریافت پیام‌ها...</span>
        </div>
        <form id="caseMsgForm" style="display:flex; gap:8px; flex-wrap:wrap;">
          <input type="text" id="caseMsgInput" maxlength="1000" placeholder="پیام خود را برای کارشناس پرونده بنویسید..." style="flex:1; min-width:220px;" required />
          <button type="submit" class="btn btn-primary" id="btnSendCaseMsg">ارسال پیام</button>
        </form>
        <div style="font-size:0.78rem; color:var(--text-muted); margin-top:6px;">برای حفظ حریم خصوصی، پیام‌ها صرفاً در بستر امن همین پرونده رد و بدل می‌شوند.</div>
      </div>

      ${csatHtml}

      <div style="margin-top:16px; text-align:center;">
        <button type="button" class="btn btn-outline" id="btnCaseCriticism">ثبت انتقاد یا شکایت درباره این پرونده</button>
      </div>
    `;

    // بارگذاری و ارسال پیام دوطرفه پرونده
    async function loadCaseMsgs() {
      const listEl = $('caseMsgsList');
      if (!listEl) return;
      try {
        const res = await API.getCaseMessages(state.currentTracked?.nid, state.currentTracked?.rid || d.request_id);
        const msgs = res.messages || [];
        if (!msgs.length) {
          listEl.innerHTML = '<span style="font-size:0.84rem; color:var(--text-muted);">هنوز پیامی ثبت نشده است.</span>';
          return;
        }
        listEl.innerHTML = msgs
          .map((m) => {
            const isMine = m.sender_role === 'متقاضی';
            return `
              <div style="align-self:${isMine ? 'flex-start' : 'flex-end'}; max-width:85%; background:${isMine ? '#e0f2fe' : '#ffffff'}; border:1px solid var(--border); border-radius:12px; padding:8px 12px;">
                <div style="font-size:0.74rem; color:var(--text-muted); margin-bottom:2px;"><strong>${escapeHtml(m.sender_label)}</strong> · ${J.toFaDigits(escapeHtml(m.created_jalali))}</div>
                <div style="white-space:pre-line; font-size:0.9rem;">${escapeHtml(m.message_text)}</div>
              </div>`;
          })
          .join('');
        listEl.scrollTop = listEl.scrollHeight;
      } catch (err) {
        listEl.innerHTML = '<span style="font-size:0.84rem; color:var(--danger);">خطا در دریافت پیام‌ها.</span>';
      }
    }
    loadCaseMsgs();
    $('btnRefreshCaseMsgs')?.addEventListener('click', loadCaseMsgs);
    $('caseMsgForm')?.addEventListener('submit', async (ev) => {
      ev.preventDefault();
      const input = $('caseMsgInput');
      const txt = input.value.trim();
      if (txt.length < 2) return showToast('لطفاً متن پیام را وارد کنید.', true);
      const btn = $('btnSendCaseMsg');
      btn.disabled = true;
      try {
        await API.sendCaseMessage(state.currentTracked?.nid, state.currentTracked?.rid || d.request_id, txt);
        input.value = '';
        showToast('پیام شما برای کارشناس پرونده ارسال شد.');
        await loadCaseMsgs();
      } catch (err) {
        showToast(err.message || 'خطا در ارسال پیام.', true);
      } finally {
        btn.disabled = false;
      }
    });

    const critBtn = $('btnCaseCriticism');
    if (critBtn) {
      critBtn.addEventListener('click', () => {
        navigateTo('feedback');
        $('tabFbNew').click();
        $('fbType').value = 'انتقاد';
        $('fbRelatedRequest').value = d.request_id || '';
        const matchSrv = state.services.find((s) => s.service_name === d.service_name);
        if (matchSrv) $('fbRelatedService').value = matchSrv.service_id;
        $('fbMessage').focus();
      });
    }

    if (d.can_submit_csat) {
      const stars = box.querySelectorAll('#csatStars .star-btn');
      stars.forEach((btn) => {
        btn.addEventListener('click', () => {
          state.selectedCsatScore = Number(btn.dataset.star);
          stars.forEach((s) => s.classList.toggle('is-active', Number(s.dataset.star) <= state.selectedCsatScore));
          $('btnSubmitCsat').disabled = false;
        });
      });
      $('btnSubmitCsat').addEventListener('click', submitCsatRating);
    }
  }

  async function submitCsatRating() {
    if (!state.currentTracked || !state.selectedCsatScore) return;
    const btn = $('btnSubmitCsat');
    btn.disabled = true;
    try {
      await API.submitCsat(
        state.currentTracked.nid,
        state.currentTracked.rid,
        state.selectedCsatScore,
        $('csatComment').value.trim()
      );
      showToast('امتیاز رضایت شما با موفقیت ثبت شد.');
      const refreshed = await API.trackRequest(state.currentTracked.nid, state.currentTracked.rid);
      renderTrackResult(refreshed);
    } catch (err) {
      showToast(err.message || 'خطا در ثبت نظرسنجی.', true);
      btn.disabled = false;
    }
  }

  /* ---------------- ۵. سامانه بازخورد ---------------- */
  async function handleFeedbackSubmit(e) {
    e.preventDefault();
    const isAnon = $('fbIsAnonymous').checked;
    const message = $('fbMessage').value.trim();
    if (message.length < 10) {
      showToast('لطفاً پیام خود را با حداقل ۱۰ کاراکتر بنویسید.', true);
      return;
    }

    const btn = $('btnFbSubmit');
    btn.disabled = true;
    btn.innerHTML = `<span class="loading-spinner"></span> در حال ثبت...`;

    try {
      const res = await API.submitFeedback({
        type: $('fbType').value,
        is_anonymous: isAnon,
        sender_name: isAnon ? 'ناشناس' : $('fbSenderName').value.trim(),
        sender_contact: isAnon ? '' : $('fbSenderContact').value.trim(),
        related_service: $('fbRelatedService').value,
        related_request_id: $('fbRelatedRequest').value.trim(),
        message,
      });

      const receipt = $('fbReceiptContainer');
      receipt.classList.remove('hidden');
      receipt.innerHTML = `
        <div class="alert alert-success" style="margin-top:20px; text-align:center;">
          <strong>پیام شما (${escapeHtml(res.type)}) با موفقیت ثبت شد.</strong>
          <div style="margin-top:8px;">کد پیگیری بازخورد:</div>
          <div class="tracking-code-pill" style="font-size:1.25rem;">${escapeHtml(res.feedback_id)}</div>
          <div style="font-size:0.84rem;">با استفاده از این کد در تب «پیگیری پاسخ پیام» می‌توانید نتیجه بررسی را مشاهده کنید.</div>
        </div>
      `;
      $('feedbackForm').reset();
      $('fbNameField').classList.remove('hidden');
      $('fbContactField').classList.remove('hidden');
      showToast('پیام شما با موفقیت ثبت شد.');
    } catch (err) {
      showToast(err.message || 'خطا در ثبت پیام.', true);
    } finally {
      btn.disabled = false;
      btn.textContent = 'ارسال پیام و دریافت کد پیگیری';
    }
  }

  async function handleFeedbackTrack(e) {
    e.preventDefault();
    const code = J.toEnDigits($('fbTrackCode').value).trim().toUpperCase();
    const box = $('fbTrackResult');
    if (!code) {
      showToast('لطفاً کد پیگیری بازخورد را وارد کنید.', true);
      return;
    }

    try {
      const d = await API.trackFeedback(code);
      box.classList.remove('hidden');
      box.innerHTML = `
        <div class="card" style="background:var(--surface-alt);">
          <div style="display:flex; justify-content:space-between; gap:10px; flex-wrap:wrap; margin-bottom:10px;">
            <strong dir="ltr">${escapeHtml(d.feedback_id)} (${escapeHtml(d.type)})</strong>
            <span class="badge ${d.status === 'رسیدگی شد' ? 'badge-success' : 'badge-info'}">${escapeHtml(d.status)}</span>
          </div>
          <div style="font-size:0.86rem; color:var(--text-muted); margin-bottom:8px;">تاریخ ثبت: ${J.toFaDigits(J.normalizeJalali(d.created_jalali))}</div>
          <div class="alert alert-info" style="margin:0;">
            <strong>پاسخ مدیریت:</strong> ${escapeHtml(d.manager_response || 'پیام شما ثبت شده و در نوبت بررسی مدیریت قرار دارد.')}
          </div>
        </div>
      `;
    } catch (err) {
      box.classList.remove('hidden');
      box.innerHTML = `<div class="alert alert-danger">${escapeHtml(err.message)}</div>`;
    }
  }

  /* ---------------- اتصال رویدادها ---------------- */
  function bindGlobalEvents() {
    document.querySelectorAll('[data-nav]').forEach((el) => {
      el.addEventListener('click', () => navigateTo(el.dataset.nav));
    });

    $('mobileMenuBtn').addEventListener('click', () => {
      $('mainNav').classList.toggle('is-open');
    });

    $('modalCloseBtn').addEventListener('click', () => $('infoModal').classList.remove('is-open'));
    $('infoModal').addEventListener('click', (e) => {
      if (e.target === $('infoModal')) $('infoModal').classList.remove('is-open');
    });

    // حالت درشت (ویژه سالمندان و افراد کم‌سواد)
    const easyBtn = $('easyReadToggle');
    if (easyBtn) {
      try {
        if (localStorage.getItem('mrud_easy_read') === '1') {
          document.body.classList.add('easy-read');
          easyBtn.classList.add('is-active');
          easyBtn.setAttribute('aria-pressed', 'true');
        }
      } catch (e) {}
      easyBtn.addEventListener('click', () => {
        const on = document.body.classList.toggle('easy-read');
        easyBtn.classList.toggle('is-active', on);
        easyBtn.setAttribute('aria-pressed', String(on));
        try { localStorage.setItem('mrud_easy_read', on ? '1' : '0'); } catch (e) {}
      });
    }

    // درخواست تماس راهنما
    const cbOpen = $('btnOpenCallback');
    const cbModal = $('callbackModal');
    const cbClose = $('callbackCloseBtn');
    const cbForm = $('callbackForm');
    if (cbOpen && cbModal) {
      cbOpen.addEventListener('click', () => {
        $('cbResultBox').classList.add('hidden');
        cbModal.classList.add('is-open');
      });
      cbClose?.addEventListener('click', () => cbModal.classList.remove('is-open'));
      cbModal.addEventListener('click', (e) => { if (e.target === cbModal) cbModal.classList.remove('is-open'); });
      cbForm?.addEventListener('submit', async (e) => {
        e.preventDefault();
        const phone = J.toEnDigits($('cbPhone').value).replace(/\D/g, '');
        if (!J.isValidIranianPhone(phone)) return showToast('شماره تماس معتبر نیست (مثال: 09111234567).', true);
        const btn = $('btnCbSubmit');
        btn.disabled = true;
        try {
          const r = await API.requestCallback({ phone, full_name: $('cbName').value.trim() });
          $('cbResultBox').classList.remove('hidden');
          $('cbResultBox').innerHTML = `<div class="alert alert-success" style="margin:0;">درخواست تماس راهنما با موفقیت ثبت شد (کد: <strong dir="ltr">${escapeHtml(r.callback_id || '—')}</strong>). همکاران دفتر در ساعات کاری با شما تماس می‌گیرند.</div>`;
          cbForm.reset();
        } catch (err) {
          showToast(err.message || 'خطا در ثبت درخواست تماس.', true);
        } finally {
          btn.disabled = false;
        }
      });
    }

    // تیک ثبت برای پدر/مادر/بستگان
    const forOther = $('intakeForOther');
    if (forOther) {
      forOther.addEventListener('change', () => {
        const show = forOther.checked;
        $('repNameField')?.classList.toggle('hidden', !show);
        $('repPhoneField')?.classList.toggle('hidden', !show);
        $('intakeForOtherRow')?.classList.toggle('is-checked', show);
      });
    }

    // مشارکت مردمی در صیانت از اراضی و ساخت‌وساز ایمن (ناشناس، همراه با تصویر و موقعیت مکانی)
    let cvLat = null;
    let cvLng = null;
    const cvTabNew = $('tabCivicNew');
    const cvTabTrack = $('tabCivicTrack');
    if (cvTabNew && cvTabTrack) {
      cvTabNew.addEventListener('click', () => {
        cvTabNew.classList.add('is-active');
        cvTabTrack.classList.remove('is-active');
        $('civicNewPanel').classList.remove('hidden');
        $('civicTrackPanel').classList.add('hidden');
      });
      cvTabTrack.addEventListener('click', () => {
        cvTabTrack.classList.add('is-active');
        cvTabNew.classList.remove('is-active');
        $('civicTrackPanel').classList.remove('hidden');
        $('civicNewPanel').classList.add('hidden');
      });

      $('btnCvGps')?.addEventListener('click', () => {
        const st = $('cvGpsStatus');
        if (!navigator.geolocation) {
          st.textContent = 'مرورگر شما از ثبت خودکار موقعیت پشتیبانی نمی‌کند؛ لطفاً نشانی را بنویسید.';
          return;
        }
        st.textContent = 'در حال دریافت موقعیت...';
        navigator.geolocation.getCurrentPosition(
          (pos) => {
            cvLat = pos.coords.latitude;
            cvLng = pos.coords.longitude;
            st.textContent = `موقعیت ثبت شد (${cvLat.toFixed(5)}, ${cvLng.toFixed(5)})`;
            $('btnCvGpsClear')?.classList.remove('hidden');
          },
          () => {
            st.textContent = 'دسترسی به موقعیت مکانی تایید نشد؛ می‌توانید نشانی تقریبی را وارد کنید.';
          },
          { enableHighAccuracy: true, timeout: 12000 }
        );
      });
      $('btnCvGpsClear')?.addEventListener('click', () => {
        cvLat = null;
        cvLng = null;
        $('cvGpsStatus').textContent = 'هنوز موقعیتی ثبت نشده است.';
        $('btnCvGpsClear').classList.add('hidden');
      });

      $('cvPhotos')?.addEventListener('change', (e) => {
        const files = Array.from(e.target.files || []);
        if (files.length > 3) {
          showToast('حداکثر ۳ تصویر قابل انتخاب است.', true);
          e.target.value = '';
          $('cvPhotoInfo').textContent = '';
          return;
        }
        $('cvPhotoInfo').textContent = files.length ? `${J.toFaDigits(files.length)} تصویر آماده ارسال است.` : '';
      });

      $('civicForm')?.addEventListener('submit', async (e) => {
        e.preventDefault();
        const files = Array.from($('cvPhotos').files || []).slice(0, 3);
        const btn = $('btnCvSubmit');
        btn.disabled = true;
        btn.innerHTML = `<span class="loading-spinner"></span> در حال ثبت ناشناس...`;
        try {
          const encoded = await Promise.all(files.map((f) => API.fileToBase64(f)));
          const r = await API.submitCivicReport({
            category: $('cvCategory').value,
            city: $('cvCity').value,
            address_text: $('cvAddress').value.trim(),
            latitude: cvLat,
            longitude: cvLng,
            description: $('cvDesc').value.trim(),
            files: encoded,
          });
          $('cvReceiptBox').classList.remove('hidden');
          $('cvReceiptBox').innerHTML = `
            <div class="alert alert-success" style="text-align:center;">
              <strong>با سپاس از همراهی مسئولانه شما در صیانت از اراضی و ساخت‌وساز ایمن</strong>
              <div style="margin-top:6px;">مورد به‌صورت کاملاً ناشناس ثبت و برای بررسی کارشناسی ارجاع شد.</div>
              <div class="tracking-code-pill" style="font-size:1.25rem;">${escapeHtml(r.report_id)}</div>
              <div style="font-size:0.84rem;">برای پیگیری نتیجه، این کد را در بخش «پیگیری وضعیت با کد» وارد فرمایید.</div>
            </div>`;
          $('civicForm').reset();
          cvLat = null;
          cvLng = null;
          $('cvGpsStatus').textContent = 'هنوز موقعیتی ثبت نشده است.';
          $('btnCvGpsClear')?.classList.add('hidden');
          $('cvPhotoInfo').textContent = '';
        } catch (err) {
          showToast(err.message || 'خطا در ثبت گزارش.', true);
        } finally {
          btn.disabled = false;
          btn.textContent = 'ثبت ناشناس و دریافت کد پیگیری';
        }
      });

      $('civicTrackForm')?.addEventListener('submit', async (e) => {
        e.preventDefault();
        const code = J.toEnDigits($('cvTrackCode').value).trim().toUpperCase();
        const box = $('cvTrackResult');
        try {
          const d = await API.trackCivicReport(code);
          box.classList.remove('hidden');
          box.innerHTML = `
            <div class="card" style="background:var(--surface-alt);">
              <div style="display:flex; justify-content:space-between; gap:10px; flex-wrap:wrap; margin-bottom:8px;">
                <strong dir="ltr">${escapeHtml(d.report_id)}</strong>
                <span class="badge badge-info">${escapeHtml(d.status)}</span>
              </div>
              <div style="font-size:0.86rem; color:var(--text-muted); margin-bottom:8px;">${escapeHtml(d.category)} | ${escapeHtml(d.city)} | ${J.toFaDigits(J.normalizeJalali(d.created_jalali))}</div>
              <div class="alert alert-success" style="margin:0;"><strong>وضعیت / پاسخ کارشناسی:</strong> ${escapeHtml(d.public_response || 'در نوبت بررسی کارشناسی است.')}</div>
            </div>`;
        } catch (err) {
          box.classList.remove('hidden');
          box.innerHTML = `<div class="alert alert-danger">${escapeHtml(err.message)}</div>`;
        }
      });
    }

    $('rulesSearch').addEventListener('input', () => {
      renderRulesList();
      renderGuidesForms();
    });

    // پذیرش
    $('intakeServiceSelect').addEventListener('change', (e) => onSelectIntakeService(e.target.value));
    $('btnToStep2').addEventListener('click', () => setIntakeStep(2));
    $('btnBackToStep1').addEventListener('click', () => setIntakeStep(1));
    $('btnBackToStep2').addEventListener('click', () => setIntakeStep(2));

    $('intakeNationalId').addEventListener('input', (e) => {
      const val = J.toEnDigits(e.target.value).replace(/\D/g, '');
      e.target.value = val;
      $('nidError').classList.toggle('hidden', val.length === 0 || (val.length === 10 && J.isValidIranianNationalId(val)));
    });
    $('intakePhone').addEventListener('input', (e) => {
      const val = J.toEnDigits(e.target.value).replace(/\D/g, '');
      e.target.value = val;
      $('phoneError').classList.toggle('hidden', val.length === 0 || J.isValidIranianPhone(val));
    });

    $('btnToStep3').addEventListener('click', () => {
      const srv = getSelectedService();
      const name = $('intakeFullName').value.trim();
      const nid = J.toEnDigits($('intakeNationalId').value).replace(/\D/g, '');
      const phone = J.toEnDigits($('intakePhone').value).replace(/\D/g, '');

      if (name.length < 3) return showToast('لطفاً نام و نام خانوادگی معتبر وارد کنید.', true);
      if (!J.isValidIranianNationalId(nid)) {
        $('nidError').classList.remove('hidden');
        return showToast('کد ملی واردشده نامعتبر است.', true);
      }
      if (!J.isValidIranianPhone(phone)) {
        $('phoneError').classList.remove('hidden');
        return showToast('شماره تماس معتبر نیست.', true);
      }
      if ($('intakeForOther')?.checked) {
        const rName = $('intakeRepName').value.trim();
        const rPhone = J.toEnDigits($('intakeRepPhone').value).replace(/\D/g, '');
        if (rName.length < 2) return showToast('لطفاً نام همراه یا نماینده خانوادگی را وارد کنید.', true);
        if (!J.isValidIranianPhone(rPhone)) return showToast('شماره تماس همراه معتبر نیست.', true);
      }
      if (srv?.requires_upload && state.selectedFiles.length === 0) {
        return showToast('بارگذاری حداقل یک فایل مدرک برای این خدمت الزامی است.', true);
      }
      setIntakeStep(3);
    });

    const dz = $('fileDropzone');
    dz.addEventListener('click', () => $('intakeFilesInput').click());
    $('intakeFilesInput').addEventListener('change', (e) => handleSelectedFiles(e.target.files));
    dz.addEventListener('dragover', (e) => { e.preventDefault(); dz.classList.add('is-dragover'); });
    dz.addEventListener('dragleave', () => dz.classList.remove('is-dragover'));
    dz.addEventListener('drop', (e) => {
      e.preventDefault();
      dz.classList.remove('is-dragover');
      handleSelectedFiles(e.dataTransfer.files);
    });

    $('btnSubmitRequest').addEventListener('click', submitIntake);

    // پیگیری
    $('trackForm').addEventListener('submit', handleTrackSubmit);

    // بازخورد
    $('tabFbNew').addEventListener('click', () => {
      $('tabFbNew').classList.add('is-active');
      $('tabFbTrack').classList.remove('is-active');
      $('fbNewPanel').classList.remove('hidden');
      $('fbTrackPanel').classList.add('hidden');
    });
    $('tabFbTrack').addEventListener('click', () => {
      $('tabFbTrack').classList.add('is-active');
      $('tabFbNew').classList.remove('is-active');
      $('fbTrackPanel').classList.remove('hidden');
      $('fbNewPanel').classList.add('hidden');
    });
    $('fbIsAnonymous').addEventListener('change', (e) => {
      const hide = e.target.checked;
      $('fbNameField').classList.toggle('hidden', hide);
      $('fbContactField').classList.toggle('hidden', hide);
    });
    $('feedbackForm').addEventListener('submit', handleFeedbackSubmit);
    $('fbTrackForm').addEventListener('submit', handleFeedbackTrack);

    // دستیار هوشمند راهنمای مراجعه‌کنندگان
    const aiForm = $('aiGuideForm');
    if (aiForm) {
      document.querySelectorAll('[data-aiq]').forEach((chip) => {
        chip.addEventListener('click', () => {
          $('aiQuestionInput').value = chip.dataset.aiq;
          aiForm.requestSubmit();
        });
      });
      aiForm.addEventListener('submit', async (e) => {
        e.preventDefault();
        const q = $('aiQuestionInput').value.trim();
        if (q.length < 3) return showToast('لطفاً سوال خود را واضح‌تر بنویسید.', true);
        const btn = $('btnAiAsk');
        btn.disabled = true;
        btn.textContent = 'در حال بررسی قوانین...';
        try {
          const res = await API.askCitizenGuide(q);
          $('aiAnswerText').textContent = res.answer || 'پاسخی دریافت نشد.';
          $('aiAnswerBox').classList.remove('hidden');
        } catch (err) {
          showToast(err.message || 'خطا در دریافت راهنما.', true);
        } finally {
          btn.disabled = false;
          btn.textContent = 'دریافت پاسخ راهنما';
        }
      });
    }

    // جابه‌جایی بین «ثبت درخواست» و «وقت دفترخانه (غیرحضوری)» داخل منوی نوبت‌دهی
    const tabIntakeMain = $('tabIntakeMain');
    const tabIntakeNotary = $('tabIntakeNotary');
    if (tabIntakeMain && tabIntakeNotary) {
      tabIntakeMain.addEventListener('click', () => {
        tabIntakeMain.classList.add('is-active');
        tabIntakeNotary.classList.remove('is-active');
        $('intakeMainPanel').classList.remove('hidden');
        $('intakeNotaryPanel').classList.add('hidden');
      });
      tabIntakeNotary.addEventListener('click', () => {
        tabIntakeNotary.classList.add('is-active');
        tabIntakeMain.classList.remove('is-active');
        $('intakeNotaryPanel').classList.remove('hidden');
        $('intakeMainPanel').classList.add('hidden');
      });
    }

    // دریافت وقت دفترخانه (غیرحضوری — انتخاب روز و ساعت ترجیحی بر اساس پیشنهادها؛ ثبت نهایی پس از تایید و اعلام در بله)
    const ntForm = $('notaryForm');
    if (ntForm) {
      let ntDays = [];
      let ntSelectedDate = '';
      let ntSelectedSlot = '';

      $('ntCity').addEventListener('change', async () => {
        const city = $('ntCity').value;
        ntSelectedDate = '';
        ntSelectedSlot = '';
        $('ntSlotsList').innerHTML = '<span style="font-size:0.86rem; color:var(--text-muted); grid-column:1/-1;">پس از انتخاب روز، ساعت‌های پیشنهادی نمایش داده می‌شوند.</span>';
        if (!city) {
          $('ntRuleNote').classList.add('hidden');
          $('ntDaysList').innerHTML = '<span style="font-size:0.86rem; color:var(--text-muted);">ابتدا «شهر دفترخانه» (بابلسر یا فریدونکنار) را از بالا انتخاب کنید تا روزهای پیشنهادی نمایش داده شوند.</span>';
          return;
        }
        $('ntRuleNote').classList.remove('hidden');
        $('ntRuleNote').textContent = 'در حال دریافت روزها و ساعت‌های پیشنهادی...';
        try {
          const res = await API.getNotarySlots(city);
          ntDays = res.days || [];
          if (!ntDays.length) {
            $('ntDaysList').innerHTML = '<span style="font-size:0.86rem; color:var(--text-muted);">در حال حاضر زمان پیشنهادی برای ' + escapeHtml(city) + ' ثبت نشده است.</span>';
            $('ntRuleNote').textContent = 'در حال حاضر زمان پیشنهادی برای ' + city + ' ثبت نشده است.';
            return;
          }
          $('ntRuleNote').classList.add('hidden');
          $('ntDaysList').innerHTML = ntDays
            .map((d) => `<button type="button" class="chip" data-ntday="${escapeHtml(d.date_iso)}">${escapeHtml(d.weekday_label)} ${J.toFaDigits(d.date_jalali)}</button>`)
            .join('');
          $('ntDaysList').querySelectorAll('[data-ntday]').forEach((b) => {
            b.addEventListener('click', () => {
              ntSelectedDate = b.dataset.ntday;
              ntSelectedSlot = '';
              $('ntDaysList').querySelectorAll('.chip').forEach((c) => c.classList.toggle('is-active', c === b));
              const dObj = ntDays.find((x) => x.date_iso === ntSelectedDate);
              $('ntSlotsList').innerHTML = (dObj?.slots || [])
                .map((sl) => `<button type="button" class="slot-btn" data-ntslot="${escapeHtml(sl.slot)}">${J.toFaDigits(sl.start)} تا ${J.toFaDigits(sl.end)}<small>زمان ترجیحی</small></button>`)
                .join('');
              $('ntSlotsList').querySelectorAll('[data-ntslot]').forEach((sb) => {
                sb.addEventListener('click', () => {
                  ntSelectedSlot = sb.dataset.ntslot;
                  $('ntSlotsList').querySelectorAll('.slot-btn').forEach((c) => c.classList.toggle('is-selected', c === sb));
                });
              });
            });
          });
          // اگر فقط یک روز پیشنهادی بود، خودکار باز شود تا ساعت‌ها بلافاصله دیده شوند
          if (ntDays.length === 1) {
            $('ntDaysList').querySelector('[data-ntday]')?.click();
          }
        } catch (err) {
          $('ntRuleNote').textContent = err.message || 'خطا در دریافت زمان‌های پیشنهادی.';
        }
      });

      ntForm.addEventListener('submit', async (e) => {
        e.preventDefault();
        const file = $('ntLetterFile').files?.[0];
        const city = $('ntCity').value;
        const nid = J.toEnDigits($('ntNationalId').value).replace(/\D/g, '');
        const phone = J.toEnDigits($('ntPhone').value).replace(/\D/g, '');
        if (!city) return showToast('لطفاً شهر دفترخانه را انتخاب کنید.', true);
        if (!J.isValidIranianNationalId(nid)) return showToast('کد ملی نامعتبر است.', true);
        if (!J.isValidIranianPhone(phone)) return showToast('شماره تماس معتبر نیست.', true);
        if (!file) return showToast('بارگذاری تصویر یا PDF نامه الزامی است.', true);
        if (!$('ntReadyConfirm').checked) return showToast('لطفاً تایید کنید که نامه انتقال/اجاره عرصه به دفترخانه ارائه، استعلامات مربوطه اخذ و سند آماده امضا است.', true);
        if (!ntSelectedDate || !ntSelectedSlot) return showToast('لطفاً روز و ساعت ترجیحی خود را انتخاب کنید.', true);

        const btn = $('btnNtSubmit');
        btn.disabled = true;
        btn.textContent = 'در حال ثبت...';
        try {
          const letter_file = await API.fileToBase64(file);
          const res = await API.submitNotaryRequest({
            city,
            doc_type: $('ntDocType').value,
            notary_office_no: J.toEnDigits($('ntOfficeNo').value).trim(),
            preferred_date_iso: ntSelectedDate,
            preferred_slot: ntSelectedSlot,
            ready_to_sign_confirmed: true,
            note: $('ntNote').value.trim(),
            full_name: $('ntFullName').value.trim(),
            national_id: nid,
            phone,
            letter_file,
          });
          $('ntReceipt').classList.remove('hidden');
          $('ntReceipt').innerHTML = `
            <div class="alert alert-success">
              <strong>درخواست وقت دفترخانه با موفقیت ثبت شد!</strong><br/>
              کد پیگیری: <strong dir="ltr">${escapeHtml(res.notary_id)}</strong><br/>
              شهر: ${escapeHtml(res.city)} | دفترخانه شماره: ${J.toFaDigits(escapeHtml(res.notary_office_no))} | نوع نامه: ${escapeHtml(res.doc_type)}<br/>
              زمان ترجیحی اعلام‌شده: <strong>${J.toFaDigits(escapeHtml(res.preferred_time || ''))}</strong><br/>
              <strong>تاریخ و ساعت نهایی پس از تایید، از طریق پیام‌رسان بله به شما اعلام می‌شود.</strong>
            </div>`;
          ntForm.reset();
          ntSelectedDate = '';
          ntSelectedSlot = '';
          $('ntDaysList').innerHTML = '<span style="font-size:0.86rem; color:var(--text-muted);">ابتدا «شهر دفترخانه» (بابلسر یا فریدونکنار) را از بالا انتخاب کنید تا روزهای پیشنهادی نمایش داده شوند.</span>';
          $('ntSlotsList').innerHTML = '<span style="font-size:0.86rem; color:var(--text-muted); grid-column:1/-1;">پس از انتخاب روز، ساعت‌های پیشنهادی نمایش داده می‌شوند.</span>';
        } catch (err) {
          showToast(err.message || 'خطا در ثبت درخواست.', true);
        } finally {
          btn.disabled = false;
          btn.textContent = 'ثبت درخواست وقت دفترخانه';
        }
      });
    }
  }

  document.addEventListener('DOMContentLoaded', init);
})();
