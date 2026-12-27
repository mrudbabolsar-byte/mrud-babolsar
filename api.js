/**
 * لایه ارتباطی با سرور سامانه
 * - ارسال POST با Content-Type: text/plain;charset=utf-8 جهت جلوگیری از خطای CORS
 * - در صورت خالی بودن API_URL، حالت پیش‌نمایش آزمایشی با localStorage فعال می‌شود
 * - هیچ نام یا نشان تجاری خارجی در رابط کاربری نمایش داده نمی‌شود
 */
(function (global) {
  const cfg = global.OFFICE_CONFIG || {};
  const DEMO_STORAGE_KEY = 'mrud_bf_portal_demo_v1';

  function isLiveMode() {
    return Boolean(cfg.API_URL && cfg.API_URL.trim().startsWith('https://'));
  }

  const BOOT_CACHE_KEY = 'mrud_bf_boot_cache_v1';

  async function requestApi(method, action, payload = {}) {
    const baseUrl = cfg.API_URL.trim();
    const doFetch = async () => {
      if (method === 'GET') {
        const qs = new URLSearchParams({ action, ...payload });
        return fetch(`${baseUrl}?${qs.toString()}`, { method: 'GET' });
      }
      return fetch(baseUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ action, ...payload }),
      });
    };

    let res;
    try {
      res = await doFetch();
    } catch (e1) {
      // یک بار تلاش مجدد در صورت قطع لحظه‌ای شبکه
      try {
        await new Promise((r) => setTimeout(r, 1200));
        res = await doFetch();
      } catch (e2) {
        throw new Error('ارتباط با سرور برقرار نشد؛ لطفاً اتصال اینترنت یا فیلترشکن را بررسی کرده و دوباره تلاش کنید.');
      }
    }
    const json = await res.json();
    if (!json.ok) throw new Error(json.error?.message || 'خطا در ارتباط با سرور.');
    return json.data;
  }

  /* ---------------- داده‌های نمونه برای حالت پیش‌نمایش ---------------- */
  function getDemoStore() {
    try {
      const raw = localStorage.getItem(DEMO_STORAGE_KEY);
      if (raw) return JSON.parse(raw);
    } catch (e) {}

    const todayJ = global.JalaliKit.formatJalaliFromDate(new Date());
    const store = {
      requests: [
        {
          request_id: 'ED-1405-1001',
          full_name: 'مراجع نمونه (تکمیل‌شده)',
          national_id: '0010350829',
          service_id: 'SRV-01',
          service_name: 'استعلام و صدور گواهی مسکن و شهرسازی',
          status: 'تکمیل شده',
          stage_number: 4,
          created_jalali: `${todayJ} 08:30`,
          appointment_jalali: todayJ,
          appointment_slot: '08:30-09:00',
          sla_deadline_jalali: `${todayJ} 13:00`,
          next_followup_date: '',
          staff_note: 'پرونده شما بررسی و گواهی نهایی صادر شد. لطفاً با ثبت امتیاز رضایت، ما را یاری کنید.',
          completed_at: `${todayJ} 11:40`,
          csat_score: null,
          csat_comment: '',
        },
        {
          request_id: 'ED-1405-1002',
          full_name: 'مراجع نمونه (نقص مدارک)',
          national_id: '0010350829',
          service_id: 'SRV-02',
          service_name: 'اراضی تصرفی، خرید عرصه و تعیین تکلیف',
          status: 'نقص مدارک',
          stage_number: 2,
          created_jalali: `${todayJ} 09:00`,
          appointment_jalali: todayJ,
          appointment_slot: '09:15-10:00',
          sla_deadline_jalali: `${todayJ} 13:00`,
          next_followup_date: todayJ,
          staff_note: 'تصویر پشت کارت ملی ناخوانا است؛ لطفاً نسخه واضح را در مراجعه یا پیگیری بعدی ارائه دهید.',
          completed_at: '',
          csat_score: null,
          csat_comment: '',
        },
      ],
      feedbacks: [],
    };
    saveDemoStore(store);
    return store;
  }

  function saveDemoStore(store) {
    try {
      localStorage.setItem(DEMO_STORAGE_KEY, JSON.stringify(store));
    } catch (e) {}
  }

  const DEMO_SERVICES = [
    {
      service_id: 'SRV-01',
      category: 'امورات متقاضی محور',
      service_name: 'نهضت ملی مسکن (ساماندهی متقاضیان)',
      short_description: 'بررسی وضعیت ثبت‌نام، پالایش، آورده و پرونده متقاضیان نهضت ملی مسکن.',
      allow_intake: true,
      rules: [
        'عدم استفاده قبلی از امکانات دولتی (فرم ج سبز) و شرط سابقه سکونت بررسی می‌شود.',
        'ارائه تصویر واضح کارت ملی متقاضی و همسر الزامی است.',
      ],
      required_docs: [
        'تصویر پشت و روی کارت ملی و شناسنامه متقاضی',
        'رسید ثبت‌نام دارای کد رهگیری سامانه مسکن',
      ],
      estimated_duration_min: 30,
      sla_hours: 10,
      requires_in_person: true,
      requires_upload: true,
      display_order: 1,
    },
    {
      service_id: 'SRV-02',
      category: 'امورات متقاضی محور',
      service_name: 'قانون جوانی جمعیت (تخصیص زمین و مسکن)',
      short_description: 'رسیدگی به پرونده متقاضیان ماده ۴ قانون حمایت از خانواده و جوانی جمعیت.',
      allow_intake: true,
      rules: [
        'مشمول خانوارهای دارای فرزند سوم و بیشتر مطابق آیین‌نامه اجرایی ماده ۴ است.',
      ],
      required_docs: [
        'تصویر کارت ملی و شناسنامه والدین و فرزندان',
        'گواهی ولادت فرزند سوم یا بیشتر',
      ],
      estimated_duration_min: 30,
      sla_hours: 10,
      requires_in_person: true,
      requires_upload: true,
      display_order: 2,
    },
    {
      service_id: 'SRV-OTHER',
      category: 'امورات متقاضی محور',
      service_name: 'سایر درخواست‌ها',
      short_description: 'سایر درخواست‌های متقاضی‌محور که در فهرست بالا درج نشده‌اند.',
      allow_intake: true,
      rules: [
        'شرح واضح موضوع درخواست در فرم الزامی است.',
      ],
      required_docs: [
        'تصویر کارت ملی متقاضی',
        'مستندات مرتبط با موضوع درخواست',
      ],
      estimated_duration_min: 30,
      sla_hours: 15,
      requires_in_person: true,
      requires_upload: true,
      display_order: 6,
    },
  ];

  function getDemoNewsAndGuide() {
    const todayJ = global.JalaliKit.formatJalaliFromDate(new Date());
    return {
      guide_steps: [
        {
          item_id: 'GUIDE-01',
          type: 'guide_step',
          title: 'انتخاب خدمت و بررسی مدارک',
          summary: 'پیش از ثبت درخواست، قوانین و چک‌لیست مدارک مورد نیاز را مطالعه و آماده کنید تا پرونده بدون نقص تشکیل شود.',
          step_order: 1,
          icon_or_image_url: 'checklist',
        },
        {
          item_id: 'GUIDE-02',
          type: 'guide_step',
          title: 'تکمیل فرم، بارگذاری مدارک و انتخاب نوبت صبح',
          summary: 'مدارک را بارگذاری کرده و ساعت آزاد خود را در ساعات صبح (۰۸:۰۰ تا ۱۲:۰۰) از تقویم شمسی انتخاب نمایید.',
          step_order: 2,
          icon_or_image_url: 'calendar',
        },
        {
          item_id: 'GUIDE-03',
          type: 'guide_step',
          title: 'دریافت کد رهگیری و مشاهده روند کار',
          summary: 'با کد ملی و کد رهگیری، در هر لحظه مرحله پیشرفت، یادداشت کارشناس و تاریخ پیگیری بعدی را ببینید.',
          step_order: 3,
          icon_or_image_url: 'track',
        },
        {
          item_id: 'GUIDE-04',
          type: 'guide_step',
          title: 'تکمیل پرونده و ثبت امتیاز رضایت',
          summary: 'پس از اتمام کار، با ثبت امتیاز ۱ تا ۵ ستاره ما را در ارتقای کیفیت خدمات یاری دهید.',
          step_order: 4,
          icon_or_image_url: 'star',
        },
      ],
      announcements: [
        {
          item_id: 'ANN-01',
          type: 'announcement',
          title: 'برنامه کاری و نوبت‌دهی حضوری اداره',
          summary: 'ساعات کاری فعلی شنبه تا چهارشنبه ۰۸:۰۰ تا ۱۳:۰۰ است. پذیرش حضوری در بازه ۰۸:۰۰ تا ۱۲:۰۰ و تماس‌های پیگیری در بازه ۱۲:۰۰ تا ۱۳:۰۰ انجام می‌شود.',
          body: 'به‌منظور کاهش زمان انتظار مراجعه‌کنندگان محترم در اداره راه و شهرسازی شهرستان بابلسر و فریدونکنار، پذیرش حضوری با نوبت قبلی در ساعات صبح (۰۸:۰۰ تا ۱۲:۰۰) تنظیم می‌گردد. لطفاً پیش از مراجعه، مدارک مورد نیاز را کامل کرده و فایل‌ها را در سامانه بارگذاری نمایید.',
          publish_date_jalali: todayJ,
          priority: 'important',
        },
      ],
      news: [
        {
          item_id: 'NEWS-01',
          type: 'news',
          title: 'راه‌اندازی پورتال یکپارچه پذیرش و پیگیری آنلاین',
          summary: 'از این پس تمامی مراحل بررسی مدارک، نوبت‌دهی و پیگیری پرونده‌ها به‌صورت شفاف و بدون نیاز به مراجعه مکرر در دسترس است.',
          body: 'با هدف تکریم ارباب‌رجوع، شفافیت در زمان‌بندی رسیدگی به پرونده‌ها و جلوگیری از اتلاف وقت شهروندان، سامانه جدید پذیرش آنلاین، نوبت‌دهی هوشمند و ثبت بازخورد راه‌اندازی شد.',
          publish_date_jalali: todayJ,
          priority: 'normal',
        },
      ],
      faqs: [],
    };
  }

  function generateDemoSlots(durationMin) {
    const dur = Math.max(15, Number(durationMin) || 30);
    const buffer = cfg.BUFFER_MINUTES || 15;
    const slots = [];
    for (let start = 8 * 60; start + dur <= 12 * 60; start += dur + buffer) {
      const end = start + dur;
      const fmt = (m) => `${global.JalaliKit.pad2(Math.floor(m / 60))}:${global.JalaliKit.pad2(m % 60)}`;
      slots.push({
        slot: `${fmt(start)}-${fmt(end)}`,
        start: fmt(start),
        end: fmt(end),
        available: true,
        buffer_minutes: buffer,
        capacity_level: 'open',
      });
    }
    return slots;
  }

  /* ---------------- توابع عمومی مورد استفاده در app.js ---------------- */
  const api = {
    isLiveMode,

    async getBootstrap() {
      if (isLiveMode()) {
        try {
          const live = await requestApi('GET', 'getBootstrap');
          try { localStorage.setItem(BOOT_CACHE_KEY, JSON.stringify(live)); } catch (e) {}
          return live;
        } catch (err) {
          // اگر ارتباط موقتاً قطع شد، آخرین نسخه ذخیره‌شده نمایش داده شود تا سایت خالی نماند
          try {
            const cached = localStorage.getItem(BOOT_CACHE_KEY);
            if (cached) return JSON.parse(cached);
          } catch (e) {}
          throw err;
        }
      }
      const today = new Date();
      return {
        services: DEMO_SERVICES,
        news_and_guide: getDemoNewsAndGuide(),
        booking_rules: {
          working_days_label: cfg.WORKING_DAYS_LABEL,
          working_hours: '08:00-13:00',
          morning_start: '08:00',
          morning_end: '12:00',
          buffer_minutes: cfg.BUFFER_MINUTES || 15,
          afternoon_followup_locked: '12:00-13:00',
          max_days_ahead: cfg.MAX_BOOKING_DAYS_AHEAD || 30,
          closed_weekdays: cfg.CLOSED_WEEKDAYS || [4, 5],
          holidays_jalali: [],
          max_files: cfg.MAX_FILES || 5,
          max_file_mb: cfg.MAX_FILE_MB || 5,
          today_jalali: global.JalaliKit.formatJalaliFromDate(today),
          today_iso: global.JalaliKit.formatIsoFromDate(today),
        },
      };
    },

    async getAvailableSlots(serviceId, dateJalali, dateIso) {
      if (isLiveMode()) {
        return requestApi('GET', 'getAvailableSlots', {
          service_id: serviceId,
          date_jalali: dateJalali,
          date_iso: dateIso,
        });
      }
      const srv = DEMO_SERVICES.find((s) => s.service_id === serviceId);
      const store = getDemoStore();
      const bookedSlots = new Set(
        store.requests
          .filter((r) => r.appointment_jalali === dateJalali && r.status !== 'لغو شده')
          .map((r) => r.appointment_slot)
      );
      const slots = generateDemoSlots(srv?.estimated_duration_min || 30).map((sl) => ({
        ...sl,
        available: !bookedSlots.has(sl.slot),
        capacity_level: bookedSlots.has(sl.slot) ? 'full' : 'open',
      }));
      return {
        service_id: serviceId,
        date_jalali: dateJalali,
        date_iso: dateIso,
        is_working_day: true,
        duration_minutes: srv?.estimated_duration_min || 30,
        buffer_minutes: cfg.BUFFER_MINUTES || 15,
        slots,
      };
    },

    async submitRequest(payload) {
      if (isLiveMode()) return requestApi('POST', 'submitRequest', payload);

      const store = getDemoStore();
      const srv = DEMO_SERVICES.find((s) => s.service_id === payload.service_id);
      const jy = global.JalaliKit.gregorianToJalali(
        new Date().getFullYear(),
        new Date().getMonth() + 1,
        new Date().getDate()
      )[0];
      const code = `ED-${jy}-${Math.floor(1000 + Math.random() * 9000)}`;
      const nowJ = global.JalaliKit.formatJalaliFromDate(new Date());
      const reqObj = {
        request_id: code,
        full_name: payload.full_name,
        national_id: global.JalaliKit.toEnDigits(payload.national_id).replace(/\D/g, ''),
        service_id: payload.service_id,
        service_name: srv?.service_name || '',
        status: 'ثبت شده',
        stage_number: 1,
        created_jalali: `${nowJ} 10:00`,
        appointment_jalali: payload.appointment_date_jalali || '',
        appointment_slot: payload.appointment_slot || '',
        sla_deadline_jalali: payload.appointment_date_jalali || nowJ,
        next_followup_date: payload.appointment_date_jalali || nowJ,
        staff_note: 'درخواست شما در صف بررسی ثبت و به کارشناس مسئول ارجاع شد.',
        completed_at: '',
        csat_score: null,
        csat_comment: '',
      };
      store.requests.push(reqObj);
      saveDemoStore(store);

      return {
        request_id: code,
        service_name: reqObj.service_name,
        status: reqObj.status,
        stage_number: 1,
        created_jalali: reqObj.created_jalali,
        appointment_jalali: reqObj.appointment_jalali || null,
        appointment_slot: reqObj.appointment_slot || null,
        sla_deadline_jalali: reqObj.sla_deadline_jalali,
        next_followup_date: reqObj.next_followup_date,
        uploaded_count: (payload.files || []).length,
      };
    },

    async trackRequest(nationalId, requestId) {
      if (isLiveMode()) {
        return requestApi('POST', 'trackRequest', {
          national_id: nationalId,
          request_id: requestId,
        });
      }
      const nid = global.JalaliKit.toEnDigits(nationalId).replace(/\D/g, '');
      const rid = global.JalaliKit.toEnDigits(requestId).trim().toUpperCase();
      const store = getDemoStore();
      const found = store.requests.find(
        (r) => r.request_id.toUpperCase() === rid && r.national_id === nid
      );
      if (!found) {
        throw new Error('پرونده‌ای با این کد ملی و کد رهگیری یافت نشد.');
      }
      return {
        ...found,
        stages: [
          { step: 1, label: 'ثبت درخواست و نوبت‌دهی' },
          { step: 2, label: 'بررسی مدارک و کارشناسی' },
          { step: 3, label: 'تایید و آماده‌سازی نهایی' },
          { step: 4, label: 'تکمیل پرونده' },
        ],
        is_defect: found.status === 'نقص مدارک',
        is_cancelled: found.status === 'لغو شده',
        can_submit_csat: found.status === 'تکمیل شده' && found.csat_score === null,
      };
    },

    async submitCsat(nationalId, requestId, score, comment) {
      if (isLiveMode()) {
        return requestApi('POST', 'submitCsat', {
          national_id: nationalId,
          request_id: requestId,
          score,
          comment,
        });
      }
      const nid = global.JalaliKit.toEnDigits(nationalId).replace(/\D/g, '');
      const rid = global.JalaliKit.toEnDigits(requestId).trim().toUpperCase();
      const store = getDemoStore();
      const found = store.requests.find(
        (r) => r.request_id.toUpperCase() === rid && r.national_id === nid
      );
      if (!found) throw new Error('پرونده یافت نشد.');
      found.csat_score = Number(score);
      found.csat_comment = comment || '';
      saveDemoStore(store);
      return { request_id: rid, csat_score: Number(score), submitted: true };
    },

    async submitFeedback(payload) {
      if (isLiveMode()) return requestApi('POST', 'submitFeedback', payload);
      const store = getDemoStore();
      const jy = global.JalaliKit.gregorianToJalali(
        new Date().getFullYear(),
        new Date().getMonth() + 1,
        new Date().getDate()
      )[0];
      const code = `FB-${jy}-${Math.floor(1000 + Math.random() * 9000)}`;
      const nowJ = global.JalaliKit.formatJalaliFromDate(new Date());
      store.feedbacks.push({
        feedback_id: code,
        type: payload.type,
        created_jalali: nowJ,
        status: 'جدید',
        manager_response: '',
        resolved_at: '',
      });
      saveDemoStore(store);
      return { feedback_id: code, type: payload.type, created_jalali: nowJ, status: 'جدید' };
    },

    async trackFeedback(feedbackId) {
      if (isLiveMode()) return requestApi('POST', 'trackFeedback', { feedback_id: feedbackId });
      const code = global.JalaliKit.toEnDigits(feedbackId).trim().toUpperCase();
      const store = getDemoStore();
      const found = store.feedbacks.find((f) => f.feedback_id.toUpperCase() === code);
      if (!found) throw new Error('بازخوردی با این کد پیگیری یافت نشد.');
      return found;
    },

    async askCitizenGuide(question) {
      let cid = 'web_anon';
      try {
        cid = localStorage.getItem('mrud_guide_cid') || ('w_' + Math.random().toString(36).slice(2, 10));
        localStorage.setItem('mrud_guide_cid', cid);
      } catch (e) {}
      if (isLiveMode()) return requestApi('POST', 'askCitizenGuide', { question, client_id: cid });
      return {
        answer: 'در حالت پیش‌نمایش آزمایشی، ساعات کاری شنبه تا چهارشنبه ۰۸:۰۰ تا ۱۳:۰۰ و پذیرش حضوری ۰۸:۰۰ تا ۱۲:۰۰ است. پس از اتصال به سرور، پاسخ کامل بر اساس قوانین رسمی نمایش داده می‌شود.',
        smart_mode: false,
      };
    },

    async getNotarySlots(city) {
      if (isLiveMode()) return requestApi('GET', 'getNotarySlots', { city });
      return { city, days: [], rule_note: 'در حالت پیش‌نمایش، پس از اتصال به سرور روزهای آزاد هر شهر نمایش داده می‌شود.' };
    },

    async submitNotaryRequest(payload) {
      if (isLiveMode()) return requestApi('POST', 'submitNotaryRequest', payload);
      throw new Error('ثبت وقت دفترخانه نیاز به اتصال زنده به سرور دارد.');
    },

    async getCaseMessages(nationalId, requestId) {
      if (isLiveMode()) return requestApi('POST', 'getCaseMessages', { national_id: nationalId, request_id: requestId });
      return { request_id: requestId, count: 0, messages: [] };
    },

    async sendCaseMessage(nationalId, requestId, messageText) {
      if (isLiveMode()) return requestApi('POST', 'sendCaseMessage', { national_id: nationalId, request_id: requestId, message_text: messageText });
      throw new Error('ارسال پیام نیاز به اتصال زنده به سرور دارد.');
    },

    async getGuidesAndForms(serviceId) {
      if (isLiveMode()) return requestApi('GET', 'getGuidesAndForms', serviceId ? { service_id: serviceId } : {});
      return [];
    },

    async getGuideFileBase64(docId) {
      if (isLiveMode()) return requestApi('POST', 'getGuideFileBase64', { doc_id: docId });
      throw new Error('دانلود فایل نیاز به اتصال زنده به سرور دارد.');
    },

    async getNewsMediaBase64(itemId) {
      if (isLiveMode()) return requestApi('POST', 'getNewsMediaBase64', { item_id: itemId });
      return { has_media: false };
    },

    async requestCallback(payload) {
      if (isLiveMode()) return requestApi('POST', 'requestCallback', payload);
      return { callback_id: 'DIR-DEMO', status: 'ثبت شد' };
    },

    async submitCivicReport(payload) {
      if (isLiveMode()) return requestApi('POST', 'submitCivicReport', payload);
      return { report_id: 'PR-1405-DEMO', status: 'دریافت شده', category: payload.category, city: payload.city };
    },

    async trackCivicReport(reportId) {
      if (isLiveMode()) return requestApi('POST', 'trackCivicReport', { report_id: reportId });
      throw new Error('پیگیری نیازمند اتصال زنده به سرور است.');
    },

    fileToBase64(file) {
      return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => {
          const result = String(reader.result || '');
          const base64 = result.includes(',') ? result.split(',')[1] : result;
          resolve({
            name: file.name,
            mimeType: file.type || 'application/octet-stream',
            size: file.size,
            base64,
          });
        };
        reader.onerror = () => reject(new Error(`خطا در خواندن فایل ${file.name}`));
        reader.readAsDataURL(file);
      });
    },
  };

  global.OfficeApi = api;
})(window);
