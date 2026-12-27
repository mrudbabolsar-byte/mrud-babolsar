/**
 * ابزارهای دقیق تقویم شمسی (جلالی)، ارقام فارسی و اعتبارسنجی کد ملی
 * بدون نیاز به هیچ کتابخانه خارجی
 */
(function (global) {
  const FA_DIGITS = '۰۱۲۳۴۵۶۷۸۹';
  const AR_DIGITS = '٠١٢٣٤٥٦٧٨٩';

  const MONTH_NAMES = [
    'فروردین', 'اردیبهشت', 'خرداد', 'تیر', 'مرداد', 'شهریور',
    'مهر', 'آبان', 'آذر', 'دی', 'بهمن', 'اسفند',
  ];

  // ترتیب نمایش هفته ایرانی: شنبه تا جمعه
  const WEEKDAYS_SHORT = ['ش', 'ی', 'د', 'س', 'چ', 'پ', 'ج'];
  const WEEKDAYS_FULL = ['یکشنبه', 'دوشنبه', 'سه‌شنبه', 'چهارشنبه', 'پنج‌شنبه', 'جمعه', 'شنبه'];

  function pad2(n) {
    return (n < 10 ? '0' : '') + n;
  }

  function toEnDigits(str) {
    return String(str ?? '')
      .replace(/[۰-۹]/g, (d) => FA_DIGITS.indexOf(d))
      .replace(/[٠-٩]/g, (d) => AR_DIGITS.indexOf(d));
  }

  function toFaDigits(str) {
    return String(str ?? '').replace(/\d/g, (d) => FA_DIGITS[Number(d)]);
  }

  function gregorianToJalali(gy, gm, gd) {
    const g_d_m = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334];
    const gy2 = gm > 2 ? gy + 1 : gy;
    let days =
      355666 +
      365 * gy +
      Math.floor((gy2 + 3) / 4) -
      Math.floor((gy2 + 99) / 100) +
      Math.floor((gy2 + 399) / 400) +
      gd +
      g_d_m[gm - 1];
    let jy = -1595 + 33 * Math.floor(days / 12053);
    days %= 12053;
    jy += 4 * Math.floor(days / 1461);
    days %= 1461;
    if (days > 365) {
      jy += Math.floor((days - 1) / 365);
      days = (days - 1) % 365;
    }
    let jm, jd;
    if (days < 186) {
      jm = 1 + Math.floor(days / 31);
      jd = 1 + (days % 31);
    } else {
      jm = 7 + Math.floor((days - 186) / 30);
      jd = 1 + ((days - 186) % 30);
    }
    return [jy, jm, jd];
  }

  function jalaliToGregorian(jy, jm, jd) {
    jy += 1595;
    let days =
      -355668 +
      365 * jy +
      Math.floor(jy / 33) * 8 +
      Math.floor(((jy % 33) + 3) / 4) +
      jd +
      (jm < 7 ? (jm - 1) * 31 : (jm - 7) * 30 + 186);
    let gy = 400 * Math.floor(days / 146097);
    days %= 146097;
    if (days > 36524) {
      gy += 100 * Math.floor(--days / 36524);
      days %= 36524;
      if (days >= 365) days++;
    }
    gy += 4 * Math.floor(days / 1461);
    days %= 1461;
    if (days > 365) {
      gy += Math.floor((days - 1) / 365);
      days = (days - 1) % 365;
    }
    let gd = days + 1;
    const isLeap = (gy % 4 === 0 && gy % 100 !== 0) || gy % 400 === 0;
    const sal_a = [0, 31, isLeap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
    let gm;
    for (gm = 0; gm < 13 && gd > sal_a[gm]; gm++) gd -= sal_a[gm];
    return [gy, gm, gd];
  }

  function isJalaliLeap(jy) {
    const g1 = jalaliToGregorian(jy, 12, 30);
    const jCheck = gregorianToJalali(g1[0], g1[1], g1[2]);
    return jCheck[0] === jy && jCheck[1] === 12 && jCheck[2] === 30;
  }

  function jalaliMonthLength(jy, jm) {
    if (jm <= 6) return 31;
    if (jm <= 11) return 30;
    return isJalaliLeap(jy) ? 30 : 29;
  }

  function formatJalaliFromDate(dateObj) {
    const [jy, jm, jd] = gregorianToJalali(
      dateObj.getFullYear(),
      dateObj.getMonth() + 1,
      dateObj.getDate()
    );
    return `${jy}/${pad2(jm)}/${pad2(jd)}`;
  }

  function formatIsoFromDate(dateObj) {
    return `${dateObj.getFullYear()}-${pad2(dateObj.getMonth() + 1)}-${pad2(dateObj.getDate())}`;
  }

  function formatJalaliPretty(jalaliStr) {
    const norm = normalizeJalali(jalaliStr);
    const m = /^(\d{4})\/(\d{2})\/(\d{2})$/.exec(norm);
    if (!m) return toFaDigits(jalaliStr || '');
    const jy = Number(m[1]);
    const jm = Number(m[2]);
    const jd = Number(m[3]);
    const [gy, gm, gd] = jalaliToGregorian(jy, jm, jd);
    const d = new Date(gy, gm - 1, gd);
    const wd = WEEKDAYS_FULL[d.getDay()];
    return `${wd} ${toFaDigits(jd)} ${MONTH_NAMES[jm - 1]} ${toFaDigits(jy)}`;
  }

  function normalizeJalali(str) {
    const raw = String(str ?? '').trim();
    // پشتیبانی دفاعی اگر سرور به‌اشتباه Date شمسی سریالی‌شده مثل "Sat Oct 05 1405 00:00:00" برگرداند
    const parsedM = /^[A-Za-z]{3}\s+([A-Za-z]{3})\s+(\d{1,2})\s+(\d{4})(?:\s+(\d{2}):(\d{2}))?/.exec(raw);
    if (parsedM) {
      const mMap = { Jan: '01', Feb: '02', Mar: '03', Apr: '04', May: '05', Jun: '06', Jul: '07', Aug: '08', Sep: '09', Oct: '10', Nov: '11', Dec: '12' };
      const mm = mMap[parsedM[1]] || '01';
      const dd = pad2(Number(parsedM[2]));
      const time = parsedM[4] && parsedM[5] && !(parsedM[4] === '00' && parsedM[5] === '00') ? ` ${parsedM[4]}:${parsedM[5]}` : '';
      return `${parsedM[3]}/${mm}/${dd}${time}`;
    }
    const s = toEnDigits(raw).replace(/-/g, '/');
    const parts = s.split('/');
    if (parts.length !== 3) return s;
    const dayAndTime = parts[2].trim();
    const dayMatch = /^(\d{1,2})(.*)$/.exec(dayAndTime);
    if (!dayMatch) return s;
    return `${parts[0]}/${pad2(Number(parts[1]))}/${pad2(Number(dayMatch[1]))}${dayMatch[2]}`;
  }

  function dateFromJalali(jy, jm, jd) {
    const [gy, gm, gd] = jalaliToGregorian(jy, jm, jd);
    return new Date(gy, gm - 1, gd, 0, 0, 0);
  }

  // تبدیل شماره روز هفته میلادی (0=یکشنبه..6=شنبه) به ایندکس هفته ایرانی (0=شنبه..6=جمعه)
  function toIranWeekdayIndex(jsDay) {
    return (jsDay + 1) % 7;
  }

  function isValidIranianNationalId(raw) {
    const code = toEnDigits(raw).replace(/\D/g, '');
    if (!/^\d{10}$/.test(code)) return false;
    if (/^(\d)\1{9}$/.test(code)) return false;
    const check = Number(code[9]);
    let sum = 0;
    for (let i = 0; i < 9; i++) {
      sum += Number(code[i]) * (10 - i);
    }
    const rem = sum % 11;
    return (rem < 2 && check === rem) || (rem >= 2 && check === 11 - rem);
  }

  function isValidIranianPhone(raw) {
    const code = toEnDigits(raw).replace(/\D/g, '');
    return /^09\d{9}$/.test(code) || /^0\d{10}$/.test(code);
  }

  /**
   * رندر یک تقویم تعاملی شمسی درون کانتینر مشخص
   */
  function renderJalaliCalendar(container, options) {
    const {
      year,
      month,
      selectedJalali,
      closedWeekdays = [4, 5],
      holidaysJalali = [],
      maxDaysAhead = 30,
      onSelect,
      onMonthChange,
    } = options;

    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const maxDate = new Date(today.getTime() + maxDaysAhead * 86400000);
    const holidaySet = new Set(holidaysJalali.map(normalizeJalali));

    const firstDayDate = dateFromJalali(year, month, 1);
    const startOffset = toIranWeekdayIndex(firstDayDate.getDay());
    const daysInMonth = jalaliMonthLength(year, month);

    const prevMonth = month === 1 ? { y: year - 1, m: 12 } : { y: year, m: month - 1 };
    const nextMonth = month === 12 ? { y: year + 1, m: 1 } : { y: year, m: month + 1 };

    let html = `
      <div class="jcal">
        <div class="jcal-header">
          <button type="button" class="jcal-nav" data-dir="prev" aria-label="ماه قبل">‹</button>
          <div class="jcal-title">${MONTH_NAMES[month - 1]} ${toFaDigits(year)}</div>
          <button type="button" class="jcal-nav" data-dir="next" aria-label="ماه بعد">›</button>
        </div>
        <div class="jcal-weekdays">
          ${WEEKDAYS_SHORT.map((w, i) => `<span class="${i >= 5 ? 'is-weekend-label' : ''}">${w}</span>`).join('')}
        </div>
        <div class="jcal-grid">
    `;

    for (let i = 0; i < startOffset; i++) {
      html += `<span class="jcal-empty"></span>`;
    }

    for (let d = 1; d <= daysInMonth; d++) {
      const dateObj = dateFromJalali(year, month, d);
      const jStr = `${year}/${pad2(month)}/${pad2(d)}`;
      const isoStr = formatIsoFromDate(dateObj);
      const jsDay = dateObj.getDay();
      const isPast = dateObj < today;
      const isTooFar = dateObj > maxDate;
      const isClosedWeekday = closedWeekdays.includes(jsDay);
      const isHoliday = holidaySet.has(jStr);
      const isToday = dateObj.getTime() === today.getTime();
      const isSelected = selectedJalali && normalizeJalali(selectedJalali) === jStr;

      const disabled = isPast || isTooFar || isClosedWeekday || isHoliday;
      const classes = ['jcal-day'];
      if (isToday) classes.push('is-today');
      if (isSelected) classes.push('is-selected');
      if (isClosedWeekday || isHoliday) classes.push('is-closed');
      if (disabled) classes.push('is-disabled');

      const title = isHoliday
        ? 'تعطیل رسمی'
        : isClosedWeekday
          ? 'تعطیل پایان هفته'
          : isPast
            ? 'تاریخ گذشته'
            : isTooFar
              ? 'خارج از بازه نوبت‌دهی'
              : formatJalaliPretty(jStr);

      html += `<button type="button" class="${classes.join(' ')}" data-jalali="${jStr}" data-iso="${isoStr}" title="${title}" ${disabled ? 'disabled' : ''}>${toFaDigits(d)}</button>`;
    }

    html += `
        </div>
        <div class="jcal-legend">
          <span><i class="dot open"></i>روز کاری (شنبه تا چهارشنبه)</span>
          <span><i class="dot closed"></i>تعطیل (پنج‌شنبه، جمعه و رسمی)</span>
        </div>
      </div>
    `;

    container.innerHTML = html;

    container.querySelector('[data-dir="prev"]').addEventListener('click', () => {
      onMonthChange(prevMonth.y, prevMonth.m);
    });
    container.querySelector('[data-dir="next"]').addEventListener('click', () => {
      onMonthChange(nextMonth.y, nextMonth.m);
    });
    container.querySelectorAll('.jcal-day:not([disabled])').forEach((btn) => {
      btn.addEventListener('click', () => {
        onSelect(btn.dataset.jalali, btn.dataset.iso);
      });
    });
  }

  global.JalaliKit = {
    MONTH_NAMES,
    WEEKDAYS_SHORT,
    pad2,
    toEnDigits,
    toFaDigits,
    gregorianToJalali,
    jalaliToGregorian,
    jalaliMonthLength,
    formatJalaliFromDate,
    formatIsoFromDate,
    formatJalaliPretty,
    normalizeJalali,
    dateFromJalali,
    isValidIranianNationalId,
    isValidIranianPhone,
    renderJalaliCalendar,
  };
})(window);
