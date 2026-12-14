// PrayerTimesService.ts - Enhanced Prayer Times and Weather Service

import axios from 'axios';
import { TranslationService } from './TranslationService';
import { LoggerService } from './logService';

export interface IPrayerTimes {
  Fajr: string;
  Dhuhr: string;
  Asr: string;
  Maghrib: string;
  Isha: string;
  Sunrise?: string;
  Sunset?: string;
}

export interface IPrayerInfo {
  name: string;
  time: string;
  emoji: string;
  tomorrow?: boolean;
  translatedName?: string; // Add translated name
}

export interface IWeatherData {
  temperature: number;
  condition: string;
  humidity?: number;
  feelsLike?: number;
  windSpeed?: number;
  high: number;
  low: number;
  translatedCondition?: string; // Add translated condition
}


export interface IPrayerTimesConfig {
  city?: string;
  country?: string;
  method?: number; // Islamic calculation method (1-12)
  latitude?: number;
  longitude?: number;
}

export class PrayerTimesService {
  private defaultConfig: IPrayerTimesConfig = {
    city: 'Dubai',
    country: 'UAE',
    method: 4,        // Method 4 is specifically the Umm Al-Qura University, Makkah
    latitude: 25.2048,
    longitude: 55.2708
  };

  private config: IPrayerTimesConfig;
  private translationService: TranslationService;

  constructor(config?: IPrayerTimesConfig) {
    this.config = { ...this.defaultConfig, ...config };
    this.translationService = TranslationService.getInstance();
  }

  /**
   * Fetch prayer times for today
   * @returns Promise<IPrayerTimes | null>
   */



  /** THESE TO TEST WEATHER AND TIME THROUGH CONSOLE
   *
  fetch('https://api.aladhan.com/v1/timingsByCity/31-07-2025?city=Dubai&country=UAE&method=2').then(r=>r.json()).then(console.log);
  
  fetch('https://wttr.in/Dubai?format=j1').then(r=>r.json()).then(console.log);
  
   */





  public async fetchPrayerTimes(): Promise<IPrayerTimes | null> {
    try {
      // Get current date
      const today = new Date();
      const day = today.getDate().toString().padStart(2, '0');
      const month = (today.getMonth() + 1).toString().padStart(2, '0');
      const year = today.getFullYear();

      let response: any;

      // Try city-based API first
      if (this.config.city && this.config.country) {
        response = await axios.get(`https://api.aladhan.com/v1/timingsByCity/${day}-${month}-${year}`, {
          params: {
            city: this.config.city,
            country: this.config.country,
            method: this.config.method
          }
        });
      }
      // Fallback to coordinates-based API
      else if (this.config.latitude && this.config.longitude) {
        response = await axios.get(`https://api.aladhan.com/v1/timings/${day}-${month}-${year}`, {
          params: {
            latitude: this.config.latitude,
            longitude: this.config.longitude,
            method: this.config.method
          }
        });
      } else {
        throw new Error('Either city/country or latitude/longitude must be provided');
      }

      if (response.data && response.data.data && response.data.data.timings) {
        return response.data.data.timings as IPrayerTimes;
      }

      return null;
    } catch (error) {
      await LoggerService.logError(error, "PrayerTimes");

      // console.error("Error fetching prayer times:", error);
      return null;
    }
  }

  /**
   * Fetch current weather data
   * @returns Promise<IWeatherData | null>
   */
  public async fetchWeather(): Promise<IWeatherData | null> {
    const API_KEY = "6ecfcad688b640d5a83123020262301";
    // const city = this.config.city || "Dubai";

    // Create a timeout controller to fix the "delay" (cancels request after 4 seconds)
    const controller = new AbortController();
    const timeoutId = setTimeout(() => controller.abort(), 4000);

    // "lat": 25.2048,"lon": 55.2708
    try {
      const response = await fetch(
        `https://api.weatherapi.com/v1/forecast.json?key=${API_KEY}&q=Dubai&days=1&aqi=no`,
        { signal: controller.signal }
      );
      clearTimeout(timeoutId);

      if (!response.ok) {
        throw new Error(`WeatherAPI error: ${response.statusText}`);
      }

      const data = await response.json();

      // FIXED: WeatherAPI uses 'maxtemp_c' and 'mintemp_c' (lowercase with underscores)
      const forecastDay = data.forecast?.forecastday[0]?.day;
      const condition = data.current?.condition?.text?.toLowerCase() || "unknown";

      return {
        temperature: Math.round(data.current.temp_c),
        condition: condition,
        translatedCondition: this.translationService.translateWeatherCondition(condition),
        humidity: data.current.humidity,
        feelsLike: Math.round(data.current.feelslike_c),
        // Fix NaN by using correct property names: maxtemp_c and mintemp_c
        high: forecastDay ? Math.round(forecastDay.maxtemp_c) : Math.round(data.current.temp_c),
        low: forecastDay ? Math.round(forecastDay.mintemp_c) : Math.round(data.current.temp_c),
        windSpeed: data.current.wind_kph
      };

    } catch (err: any) {
      clearTimeout(timeoutId);
      if (err.name === 'AbortError') {
        // console.warn("WeatherAPI request timed out, switching to fallback.");
      } else {
        // console.error("Error fetching from WeatherAPI:", err);
      }

      // --- FALLBACK LOGIC ---
      try {
        const fallbackResponse = await axios.get('https://api.open-meteo.com/v1/forecast', {
          params: {
            latitude: this.config.latitude || 25.2048,
            longitude: this.config.longitude || 55.2708,
            current_weather: true,
            temperature_unit: 'celsius'
          }
        });

        if (fallbackResponse.data && fallbackResponse.data.current_weather) {
          const current = fallbackResponse.data.current_weather;
          const condition = this.getWeatherDescription(current.weathercode);

          return {
            temperature: Math.round(current.temperature),
            condition: condition,
            translatedCondition: this.translationService.translateWeatherCondition(condition),
            windSpeed: current.windspeed,
            humidity: undefined,
            feelsLike: undefined,
            high: Math.round(current.temperature),
            low: Math.round(current.temperature)
          };
        }
      } catch (fallbackErr) {
        // console.error("Fallback weather API also failed:", fallbackErr);
      }
    }

    return null;
  }

  /**
   * Helper function to convert weather codes to descriptions
   * @param code - Weather code from open-meteo API
   * @returns string - Weather description
   */
  private getWeatherDescription(code: number): string {
    const weatherCodes: { [key: number]: string } = {
      0: 'Clear Sky',
      1: 'Mainly Clear',
      2: 'Partly Cloudy',
      3: 'Overcast',
      45: 'Fog',
      48: 'Depositing rime fog',
      51: 'Light drizzle',
      53: 'Moderate drizzle',
      55: 'Dense drizzle',
      61: 'Slight rain',
      63: 'Moderate rain',
      65: 'Heavy rain',
      80: 'Slight rain showers',
      81: 'Moderate rain showers',
      82: 'Violent rain showers',
      95: 'Thunderstorm'
    };
    return weatherCodes[code] || 'unknown';
  }

  /**
   * Get the next upcoming prayer time
   * @param prayerTimes - Prayer times object
   * @returns IPrayerInfo | null
   */
  public getNextPrayerTime(prayerTimes: IPrayerTimes): IPrayerInfo | null {
    if (!prayerTimes) return null;

    const now = new Date();
    const currentTime = now.getHours() * 60 + now.getMinutes();

    const prayers: IPrayerInfo[] = [
      {
        name: 'Fajr',
        time: prayerTimes.Fajr,
        emoji: '🌅',
        translatedName: this.translationService.translatePrayerName('Fajr')
      },
      {
        name: 'Dhuhr',
        time: prayerTimes.Dhuhr,
        emoji: '☀️',
        translatedName: this.translationService.translatePrayerName('Dhuhr')
      },
      {
        name: 'Asr',
        time: prayerTimes.Asr,
        emoji: '🌤️',
        translatedName: this.translationService.translatePrayerName('Asr')
      },
      {
        name: 'Maghrib',
        time: prayerTimes.Maghrib,
        emoji: '🌅',
        translatedName: this.translationService.translatePrayerName('Maghrib')
      },
      {
        name: 'Isha',
        time: prayerTimes.Isha,
        emoji: '🌙',
        translatedName: this.translationService.translatePrayerName('Isha')
      }
    ];

    for (const prayer of prayers) {
      const [hours, minutes] = prayer.time.split(':').map(Number);
      const prayerTime = hours * 60 + minutes;

      if (prayerTime > currentTime) {
        return prayer;
      }
    }

    // If no prayer is left today, return tomorrow's Fajr
    return {
      name: 'Fajr',
      time: prayerTimes.Fajr,
      emoji: '🌅',
      tomorrow: true,
      translatedName: this.translationService.translatePrayerName('Fajr')
    };
  }

  /**
   * Get all prayer times for today with emojis
   * @param prayerTimes - Prayer times object
   * @returns IPrayerInfo[]
   */
  public getAllPrayerTimes(prayerTimes: IPrayerTimes): IPrayerInfo[] {
    if (!prayerTimes) return [];

    return [
      {
        name: 'Fajr',
        time: prayerTimes.Fajr,
        emoji: '🌅',
        translatedName: this.translationService.translatePrayerName('Fajr')
      },
      {
        name: 'Dhuhr',
        time: prayerTimes.Dhuhr,
        emoji: '☀️',
        translatedName: this.translationService.translatePrayerName('Dhuhr')
      },
      {
        name: 'Asr',
        time: prayerTimes.Asr,
        emoji: '🌤️',
        translatedName: this.translationService.translatePrayerName('Asr')
      },
      {
        name: 'Maghrib',
        time: prayerTimes.Maghrib,
        emoji: '🌅',
        translatedName: this.translationService.translatePrayerName('Maghrib')
      },
      {
        name: 'Isha',
        time: prayerTimes.Isha,
        emoji: '🌙',
        translatedName: this.translationService.translatePrayerName('Isha')
      }
    ];
  }

  /**
   * Check if current time is within a prayer time window
   * @param prayerTimes - Prayer times object
   * @param windowMinutes - Minutes before/after prayer time to consider "active"
   * @returns IPrayerInfo | null
   */
  public getCurrentPrayerWindow(prayerTimes: IPrayerTimes, windowMinutes: number = 30): IPrayerInfo | null {
    if (!prayerTimes) return null;

    const now = new Date();
    const currentTime = now.getHours() * 60 + now.getMinutes();

    const prayers: IPrayerInfo[] = [
      {
        name: 'Fajr',
        time: prayerTimes.Fajr,
        emoji: '🌅',
        translatedName: this.translationService.translatePrayerName('Fajr')
      },
      {
        name: 'Dhuhr',
        time: prayerTimes.Dhuhr,
        emoji: '☀️',
        translatedName: this.translationService.translatePrayerName('Dhuhr')
      },
      {
        name: 'Asr',
        time: prayerTimes.Asr,
        emoji: '🌤️',
        translatedName: this.translationService.translatePrayerName('Asr')
      },
      {
        name: 'Maghrib',
        time: prayerTimes.Maghrib,
        emoji: '🌅',
        translatedName: this.translationService.translatePrayerName('Maghrib')
      },
      {
        name: 'Isha',
        time: prayerTimes.Isha,
        emoji: '🌙',
        translatedName: this.translationService.translatePrayerName('Isha')
      }
    ];

    for (const prayer of prayers) {
      const [hours, minutes] = prayer.time.split(':').map(Number);
      const prayerTime = hours * 60 + minutes;

      if (currentTime >= (prayerTime - windowMinutes) && currentTime <= (prayerTime + windowMinutes)) {
        return prayer;
      }
    }

    return null;
  }

  /**
   * Format prayer time to 12-hour format
   * @param time24 - Time in 24-hour format (HH:MM)
   * @returns string - Time in 12-hour format
   */
  public formatTo12Hour(time24: string): string {
    const [hours, minutes] = time24.split(':').map(Number);
    const period = hours >= 12 ? 'PM' : 'AM';
    const hours12 = hours % 12 || 12;
    const timeString = `${hours12}:${minutes.toString().padStart(2, '0')} ${period}`;

    // Apply translation formatting
    return this.translationService.formatTime(timeString);
  }

  /**
   * Get time remaining until next prayer
   * @param nextPrayer - Next prayer info
   * @returns string - Formatted time remaining
   */
  public getTimeUntilNextPrayer(nextPrayer: IPrayerInfo): string {
    if (!nextPrayer) return '';

    const now = new Date();
    const [hours, minutes] = nextPrayer.time.split(':').map(Number);

    let prayerDate = new Date();
    prayerDate.setHours(hours, minutes, 0, 0);

    // If prayer is tomorrow
    if (nextPrayer.tomorrow) {
      prayerDate.setDate(prayerDate.getDate() + 1);
    }

    const diffMs = prayerDate.getTime() - now.getTime();
    const diffMinutes = Math.floor(diffMs / (1000 * 60));

    if (diffMinutes < 60) {
      const minText = this.translationService.t('min');
      const formattedMinutes = this.translationService.isArabic() ?
        this.translationService.toEasternArabicDigits(diffMinutes.toString()) :
        diffMinutes.toString();
      return `${formattedMinutes} ${minText}`;
    } else {
      const h = Math.floor(diffMinutes / 60);
      const m = diffMinutes % 60;
      const hourText = this.translationService.t('hour');
      const minText = this.translationService.t('min');

      const formattedHours = this.translationService.isArabic() ?
        this.translationService.toEasternArabicDigits(h.toString()) :
        h.toString();
      const formattedMinutes = this.translationService.isArabic() ?
        this.translationService.toEasternArabicDigits(m.toString()) :
        m.toString();

      return `${formattedHours}${hourText} ${formattedMinutes}${minText}`;
    }
  }

  /**
   * Fetch both prayer times and weather data
   * @returns Promise<{prayerTimes: IPrayerTimes | null, weather: IWeatherData | null}>
   */
  public async fetchAll(): Promise<{
    prayerTimes: IPrayerTimes | null
    , weather: IWeatherData | null

  }> {
    const [prayerTimes,
      weather

    ] = await Promise.all([
      this.fetchPrayerTimes(),
      this.fetchWeather()
    ]);

    return {
      prayerTimes,
      weather
    };
  }
}
