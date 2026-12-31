/**
 * پیکربندی سامانه مراجعه‌کنندگان
 * پس از Deploy کردن Code.gs به‌عنوان Web App، نشانی exec را در API_URL قرار دهید.
 * تا زمانی که API_URL خالی باشد، سایت به‌صورت خودکار در حالت پیش‌نمایش آزمایشی کار می‌کند.
 */
window.OFFICE_CONFIG = {
  // نشانی وب‌اپلیکیشن (پایان‌یافته به /exec) — برای مراجعین کاملاً نامرئی است
  API_URL: 'https://script.google.com/macros/s/AKfycbzdR1DGYm585gU0oQENZYH7N9CmDvUJ62HSXSe4ojgq7Ek6klz_3hvcYxaDMDHVkBMw9A/exec',

  OFFICE_NAME: 'اداره راه و شهرسازی شهرستان بابلسر و فریدونکنار',
  OFFICE_SHORT_NAME: 'راه و شهرسازی بابلسر و فریدونکنار',
  OFFICE_SUBTITLE: 'سامانه یکپارچه ثبت درخواست و پیگیری روند پرونده‌ها',
  OFFICE_ADDRESS: 'مازندران، شهرستان بابلسر و فریدونکنار',
  OFFICE_PHONE: 'شماره تماس دبیرخانه را اینجا وارد کنید',

  // ساعات کاری فعلی (با داده API همگام‌سازی می‌شود)
  WORKING_DAYS_LABEL: 'شنبه تا چهارشنبه',
  WORKING_HOURS_LABEL: '۰۸:۰۰ تا ۱۳:۰۰',
  BALE_CHANNEL_HANDLE: '@mrud_babolsar',
  BALE_CHANNEL_URL: 'https://ble.ir/mrud_babolsar',
  BALE_BOT_HANDLE: '@mrud_babolsar_bot',
  BALE_BOT_URL: 'https://ble.ir/mrud_babolsar_bot',
  PORTAL_URL: 'https://mrudbabolsar-byte.github.io/mrud-babolsar/',
  IN_PERSON_BLOCK_LABEL: '۰۸:۰۰ تا ۱۲:۰۰',
  FOLLOWUP_BLOCK_LABEL: '۱۲:۰۰ تا ۱۳:۰۰',
  BUFFER_MINUTES: 15,
  CLOSED_WEEKDAYS: [4, 5], // پنج‌شنبه و جمعه
  MAX_BOOKING_DAYS_AHEAD: 30,

  MAX_FILES: 5,
  MAX_FILE_MB: 5,
  ALLOWED_EXTENSIONS: ['.pdf', '.jpg', '.jpeg', '.png', '.webp', '.heic', '.doc', '.docx'],
};
