// TranslationService.ts - Comprehensive Translation Service for Prayer Times and Weather

export interface ITranslationKeys {
  // Prayer Times
  fajr: string;
  dhuhr: string;
  asr: string;
  maghrib: string;
  isha: string;
  
  // Weather Conditions
  clearSky: string;
  mainlyClear: string;
  partlyCloudy: string;
  overcast: string;
  fog: string;
  depositingRimeFog: string;
  lightDrizzle: string;
  moderateDrizzle: string;
  denseDrizzle: string;
  slightRain: string;
  moderateRain: string;
  heavyRain: string;
  slightRainShowers: string;
  moderateRainShowers: string;
  violentRainShowers: string;
  thunderstorm: string;
  sunny: string;
  clear: string;
  partly: string;
  cloud: string;
  rain: string;
  storm: string;
  snow: string;
  mist: string;
  widespreadDust: string;
  
  // UI Messages
  weatherUnavailable: string;
  prayerTimesUnavailable: string;
  tomorrow: string;
  welcome: string;
  temperature: string;
  humidity: string;
  windSpeed: string;
  feelsLike: string;
  high: string;
  low: string;
  currentWeather: string;
  location: string;
  min: string;
  hour: string;
  hours: string;
  minutes: string;
  
  // Time and Units
  am: string;
  pm: string;
  celsius: string;
  kilometersPerHour: string;
  
  // Error Messages
  failedToLoadPrayerTimes: string;
  failedToLoadWeather: string;
  pleaseTryAgainLater: string;
  unableToLoadPrayerTimes: string;
  weatherDataUnavailable: string;
}

export interface ITranslations {
  en: ITranslationKeys;
  ar: ITranslationKeys;
}

export class TranslationService {
  private static instance: TranslationService;
  private currentLanguage: 'en' | 'ar' = 'en';
  
  private translations: ITranslations = {
    en: {
      // Prayer Times
      fajr: 'Fajr',
      dhuhr: 'Dhuhr',
      asr: 'Asr',
      maghrib: 'Maghrib',
      isha: 'Isha',
      
      // Weather Conditions
      clearSky: 'Clear Sky',
      mainlyClear: 'Mainly Clear',
      partlyCloudy: 'Partly Cloudy',
      overcast: 'Overcast',
      fog: 'Fog',
      depositingRimeFog: 'Depositing rime fog',
      lightDrizzle: 'Light drizzle',
      moderateDrizzle: 'Moderate drizzle',
      denseDrizzle: 'Dense drizzle',
      slightRain: 'Slight rain',
      moderateRain: 'Moderate rain',
      heavyRain: 'Heavy rain',
      slightRainShowers: 'Slight rain showers',
      moderateRainShowers: 'Moderate rain showers',
      violentRainShowers: 'Violent rain showers',
      thunderstorm: 'Thunderstorm',
      sunny: 'Sunny',
      clear: 'Clear',
      partly: 'Partly',
      cloud: 'Cloudy',
      rain: 'Rainy',
      storm: 'Stormy',
      snow: 'Snowy',
      mist: 'Misty',
      widespreadDust: 'Widespread Dust',
      
      // UI Messages
      weatherUnavailable: 'Weather unavailable',
      prayerTimesUnavailable: 'Prayer times unavailable',
      tomorrow: 'Tomorrow',
      welcome: 'Welcome',
      temperature: 'Temperature',
      humidity: 'Humidity',
      windSpeed: 'Wind Speed',
      feelsLike: 'Feels like',
      high: 'High',
      low: 'Low',
      currentWeather: 'Current Weather',
      location: 'Location',
      min: 'min',
      hour: 'h',
      hours: 'h',
      minutes: 'm',
      
      // Time and Units
      am: 'AM',
      pm: 'PM',
      celsius: '°C',
      kilometersPerHour: 'km/h',
      
      // Error Messages
      failedToLoadPrayerTimes: 'Failed to load prayer times',
      failedToLoadWeather: 'Failed to load weather',
      pleaseTryAgainLater: 'Please try again later',
      unableToLoadPrayerTimes: 'Unable to load prayer times. Please try again later.',
      weatherDataUnavailable: 'Weather data unavailable'
    },
    ar: {
      // Prayer Times
      fajr: 'الفجر',
      dhuhr: 'الظهر',
      asr: 'العصر',
      maghrib: 'المغرب',
      isha: 'العشاء',
      
      // Weather Conditions
      clearSky: 'سماء صافية',
      mainlyClear: 'صافٍ بشكل رئيسي',
      partlyCloudy: 'غائم جزئياً',
      overcast: 'غائم',
      fog: 'ضباب',
      depositingRimeFog: 'ضباب متجمد',
      lightDrizzle: 'رذاذ خفيف',
      moderateDrizzle: 'رذاذ متوسط',
      denseDrizzle: 'رذاذ كثيف',
      slightRain: 'مطر خفيف',
      moderateRain: 'مطر متوسط',
      heavyRain: 'مطر غزير',
      slightRainShowers: 'زخات مطر خفيفة',
      moderateRainShowers: 'زخات مطر متوسطة',
      violentRainShowers: 'زخات مطر عنيفة',
      thunderstorm: 'عاصفة رعدية',
      sunny: 'مشمس',
      clear: 'صافٍ',
      partly: 'جزئياً',
      cloud: 'غائم',
      rain: 'ممطر',
      storm: 'عاصف',
      snow: 'ثلجي',
      mist: 'ضبابي',
      widespreadDust: 'غبار منتشر',
      
      // UI Messages
      weatherUnavailable: 'الطقس غير متوفر',
      prayerTimesUnavailable: 'أوقات الصلاة غير متوفرة',
      tomorrow: 'غداً',
      welcome: 'مرحباً',
      temperature: 'درجة الحرارة',
      humidity: 'الرطوبة',
      windSpeed: 'سرعة الرياح',
      feelsLike: 'تشعر كأنها',
      high: 'عالي',
      low: 'منخفض',
      currentWeather: 'الطقس الحالي',
      location: 'الموقع',
      min: 'دقيقة',
      hour: 'ساعة',
      hours: 'ساعات',
      minutes: 'دقائق',
      
      // Time and Units
      am: 'ص',
      pm: 'م',
      celsius: '°م',
      kilometersPerHour: 'كم/س',
      
      // Error Messages
      failedToLoadPrayerTimes: 'فشل في تحميل أوقات الصلاة',
      failedToLoadWeather: 'فشل في تحميل الطقس',
      pleaseTryAgainLater: 'يرجى المحاولة مرة أخرى لاحقاً',
      unableToLoadPrayerTimes: 'غير قادر على تحميل أوقات الصلاة. يرجى المحاولة مرة أخرى لاحقاً.',
      weatherDataUnavailable: 'بيانات الطقس غير متوفرة'
    }
  };

  private constructor() {
    this.detectLanguage();
  }

  public static getInstance(): TranslationService {
    if (!TranslationService.instance) {
      TranslationService.instance = new TranslationService();
    }
    return TranslationService.instance;
  }

  /**
   * Detect current language based on URL or other indicators
   */
  private detectLanguage(): void {
    try {
      const currentUrl = window.location.href.toLowerCase();
      if (currentUrl.includes('/arabic')) {
        this.currentLanguage = 'ar';
      } else {
        this.currentLanguage = 'en';
      }
    } catch (error) {
      // console.warn('Failed to detect language, defaulting to English:', error);
      this.currentLanguage = 'en';
    }
  }

  /**
   * Get translation for a specific key
   */
  public t(key: keyof ITranslationKeys): string {
    const translation = this.translations[this.currentLanguage][key];
    if (!translation) {
      // console.warn(`Translation not found for key: ${key} in language: ${this.currentLanguage}`);
      return this.translations.en[key] || key;
    }
    return translation;
  }

  /**
   * Get current language
   */
  public getCurrentLanguage(): 'en' | 'ar' {
    return this.currentLanguage;
  }

  /**
   * Check if current language is Arabic
   */
  public isArabic(): boolean {
    return this.currentLanguage === 'ar';
  }

  /**
   * Check if current language is English
   */
  public isEnglish(): boolean {
    return this.currentLanguage === 'en';
  }

  /**
   * Translate prayer name
   */
  public translatePrayerName(prayerName: string): string {
    const prayerMap: { [key: string]: keyof ITranslationKeys } = {
      'Fajr': 'fajr',
      'Dhuhr': 'dhuhr',
      'Asr': 'asr',
      'Maghrib': 'maghrib',
      'Isha': 'isha'
    };

    const key = prayerMap[prayerName];
    return key ? this.t(key) : prayerName;
  }

  /**
   * Translate weather condition
   */
  public translateWeatherCondition(condition: string): string {
    const conditionLower = condition.toLowerCase();
    
    // Direct mappings for common conditions
    const conditionMap: { [key: string]: keyof ITranslationKeys } = {
      'clear sky': 'clearSky',
      'mainly clear': 'mainlyClear',
      'partly cloudy': 'partlyCloudy',
      'overcast': 'overcast',
      'fog': 'fog',
      'depositing rime fog': 'depositingRimeFog',
      'light drizzle': 'lightDrizzle',
      'moderate drizzle': 'moderateDrizzle',
      'dense drizzle': 'denseDrizzle',
      'slight rain': 'slightRain',
      'moderate rain': 'moderateRain',
      'heavy rain': 'heavyRain',
      'slight rain showers': 'slightRainShowers',
      'moderate rain showers': 'moderateRainShowers',
      'violent rain showers': 'violentRainShowers',
      'thunderstorm': 'thunderstorm',
      'sunny': 'sunny',
      'clear': 'clear',
      'partly': 'partly',
      'cloud': 'cloud',
      'rain': 'rain',
      'storm': 'storm',
      'snow': 'snow',
      'mist': 'mist',
      'widespread dust': 'widespreadDust',
      'blowing widespread dust': 'widespreadDust'
    };

    // Try exact match first
    if (conditionMap[conditionLower]) {
      return this.t(conditionMap[conditionLower]);
    }

    // Try partial matches
    for (const [key, translationKey] of Object.entries(conditionMap)) {
      if (conditionLower.includes(key)) {
        return this.t(translationKey);
      }
    }

    // If no translation found, return original condition
    return condition;
  }

  /**
   * Format time with proper language direction and AM/PM translation
   */
  public formatTime(time: string): string {
    if (this.isArabic()) {
      // For Arabic, we might want to use Eastern Arabic numerals and translate AM/PM
      let formattedTime = this.toEasternArabicDigits(time);
      
      // Translate AM/PM if present
      if (time.includes('AM')) {
        formattedTime = formattedTime.replace('AM', this.t('am'));
      }
      if (time.includes('PM')) {
        formattedTime = formattedTime.replace('PM', this.t('pm'));
      }
      
      return formattedTime;
    }
    return time;
  }

  /**
   * Convert Western Arabic numerals to Eastern Arabic numerals
   */
  public toEasternArabicDigits(western: string): string {
    // const map: Record<string, string> = {
    //   '0': '٠', '1': '١', '2': '٢', '3': '٣', '4': '٤',
    //   '5': '٥', '6': '٦', '7': '٧', '8': '٨', '9': '٩'
    // };
     const map: Record<string, string> = {
      '0': '0', '1': '1', '2': '2', '3': '3', '4': '4',
      '5': '5', '6': '6', '7': '7', '8': '8', '9': '9'
    };
    return western.replace(/\d/g, d => map[d] || d);
  }

  /**
   * Get direction attribute for current language
   */
  public getDirection(): 'ltr' | 'rtl' {
    return this.isArabic() ? 'rtl' : 'ltr';
  }

  /**
   * Get text alignment for current language
   */
  public getTextAlign(): 'left' | 'right' {
    return this.isArabic() ? 'right' : 'left';
  }

  /**
   * Format temperature with proper units and language
   */
  public formatTemperature(temp: number): string {
    const celsiusUnit = this.t('celsius');
    const formatted = `${temp}${celsiusUnit}`;
    return this.isArabic() ? this.toEasternArabicDigits(formatted) : formatted;
  }

  /**
   * Format wind speed with proper units and language
   */
  public formatWindSpeed(speed: number): string {
    const speedUnit = this.t('kilometersPerHour');
    const formatted = `${speed} ${speedUnit}`;
    return this.isArabic() ? this.toEasternArabicDigits(formatted) : formatted;
  }

  /**
   * Format humidity with proper units and language
   */
  public formatHumidity(humidity: number): string {
    const formatted = `${humidity}%`;
    return this.isArabic() ? this.toEasternArabicDigits(formatted) : formatted;
  }

  /**
   * Get all translations for current language
   */
  public getAllTranslations(): ITranslationKeys {
    return this.translations[this.currentLanguage];
  }

  /**
   * Force language change (useful for testing)
   */
  public setLanguage(language: 'en' | 'ar'): void {
    this.currentLanguage = language;
  }

  /**
   * Refresh language detection (useful when URL changes)
   */
  public refreshLanguage(): void {
    this.detectLanguage();
  }
}
