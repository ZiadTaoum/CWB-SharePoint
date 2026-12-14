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
    method: 2,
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

      console.error("Error fetching prayer times:", error);
      return null;
    }
  }

  /**
   * Fetch current weather data
   * @returns Promise<IWeatherData | null>
   */
  public async fetchWeather(): Promise<IWeatherData | null> {
    try {
      // Try wttr.in first - free weather API that doesn't require an API key
      const city = this.config.city || 'Dubai';
      const weatherResponse = await axios.get(`https://wttr.in/${city}?format=j1`);

      if (weatherResponse.data && weatherResponse.data.current_condition) {
        const current = weatherResponse.data.current_condition[0];
        const condition = current.weatherDesc[0].value.toLowerCase();
        const translatedCondition = this.translationService.translateWeatherCondition(condition);

        return {
          temperature: Math.round(parseFloat(current.temp_C)),
          condition: condition,
          translatedCondition: translatedCondition,
          humidity: parseInt(current.humidity),
          feelsLike: Math.round(parseFloat(current.FeelsLikeC)),
          high: Math.round(parseFloat(current.temp_C)), // adjust if needed
          low: Math.round(parseFloat(current.temp_C)),  // adjust if needed
          windSpeed: parseFloat(current.windspeedKmph)
        };

      }
    } catch (err) {
      console.error("Error fetching weather from wttr.in:", err);

      // Fallback: try open-meteo API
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
          const translatedCondition = this.translationService.translateWeatherCondition(condition);

          return {
            temperature: Math.round(current.temperature),
            condition: condition,
            translatedCondition: translatedCondition,
            windSpeed: current.windspeed,
            humidity: undefined,           // if unavailable
            feelsLike: undefined,          // if unavailable
            high: Math.round(current.temperature),  // use actual high if available
            low: Math.round(current.temperature)    // use actual low if available
          };

        }
      } catch (fallbackErr) {
        console.error("Fallback weather API also failed:", fallbackErr);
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
  public async fetchAll(): Promise<{ prayerTimes: IPrayerTimes | null, weather: IWeatherData | null }> {
    const [prayerTimes, weather] = await Promise.all([
      this.fetchPrayerTimes(),
      this.fetchWeather()
    ]);

    return { prayerTimes, weather };
  }
}