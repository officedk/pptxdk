import type { DateTimeFormat } from "#/kernel/date-time-format.ts";

export {
  dateTimeFormatSchema,
  type DateTimeFormat,
} from "#/kernel/date-time-format.ts";

type CalendarWords = {
  readonly months: readonly string[];
  readonly shortMonths: readonly string[];
  readonly weekdays: readonly string[];
  readonly meridiem?: readonly [string, string];
};

const english: CalendarWords = {
  months:
    "January February March April May June July August September October November December".split(
      " ",
    ),
  shortMonths: "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(" "),
  weekdays: "Sunday Monday Tuesday Wednesday Thursday Friday Saturday".split(
    " ",
  ),
};

const words: Readonly<Record<string, CalendarWords>> = {
  en: english,
  fr: {
    months:
      "janvier février mars avril mai juin juillet août septembre octobre novembre décembre".split(
        " ",
      ),
    shortMonths:
      "janv. févr. mars avr. mai juin juil. août sept. oct. nov. déc.".split(
        " ",
      ),
    weekdays: "dimanche lundi mardi mercredi jeudi vendredi samedi".split(" "),
  },
  de: {
    months:
      "Januar Februar März April Mai Juni Juli August September Oktober November Dezember".split(
        " ",
      ),
    shortMonths:
      "Jan. Feb. März Apr. Mai Juni Juli Aug. Sept. Okt. Nov. Dez.".split(" "),
    weekdays:
      "Sonntag Montag Dienstag Mittwoch Donnerstag Freitag Samstag".split(" "),
  },
  es: {
    months:
      "enero febrero marzo abril mayo junio julio agosto septiembre octubre noviembre diciembre".split(
        " ",
      ),
    shortMonths: "ene feb mar abr may jun jul ago sept oct nov dic".split(" "),
    weekdays: "domingo lunes martes miércoles jueves viernes sábado".split(" "),
  },
  it: {
    months:
      "gennaio febbraio marzo aprile maggio giugno luglio agosto settembre ottobre novembre dicembre".split(
        " ",
      ),
    shortMonths: "gen feb mar apr mag giu lug ago set ott nov dic".split(" "),
    weekdays: "domenica lunedì martedì mercoledì giovedì venerdì sabato".split(
      " ",
    ),
  },
  pt: {
    months:
      "janeiro fevereiro março abril maio junho julho agosto setembro outubro novembro dezembro".split(
        " ",
      ),
    shortMonths: "jan fev mar abr mai jun jul ago set out nov dez".split(" "),
    weekdays:
      "domingo segunda-feira terça-feira quarta-feira quinta-feira sexta-feira sábado".split(
        " ",
      ),
  },
  zh: {
    months:
      "一月 二月 三月 四月 五月 六月 七月 八月 九月 十月 十一月 十二月".split(
        " ",
      ),
    shortMonths: [],
    weekdays: "星期日 星期一 星期二 星期三 星期四 星期五 星期六".split(" "),
    meridiem: ["上午", "下午"],
  },
  ja: {
    months: [],
    shortMonths: [],
    weekdays: "日曜日 月曜日 火曜日 水曜日 木曜日 金曜日 土曜日".split(" "),
    meridiem: ["午前", "午後"],
  },
  ko: {
    months: [],
    shortMonths: [],
    weekdays: "일요일 월요일 화요일 수요일 목요일 금요일 토요일".split(" "),
    meridiem: ["오전", "오후"],
  },
};

function padDayOrTime(value: number): string {
  return String(value).padStart(2, "0");
}

/** Formats cached field text in UTC using fixed calendar words and ASCII spacing. */
export function formatDateTime(
  format: DateTimeFormat,
  timestamp: number,
  lang = "en-US",
): string {
  const date = new Date(timestamp);
  const language = lang.split("-")[0]?.toLowerCase() ?? "en";
  const calendar = Object.hasOwn(words, language)
    ? (words[language] ?? english)
    : english;
  const eastAsian = language === "zh" || language === "ja" || language === "ko";
  const month = date.getUTCMonth() + 1;
  const day = date.getUTCDate();
  const year = date.getUTCFullYear();
  const shortYear = padDayOrTime(((year % 100) + 100) % 100);
  const namedMonth =
    calendar.months[month - 1] ?? `${month}${language === "ko" ? "월" : "月"}`;
  const monthAbbrev =
    calendar.shortMonths[month - 1] ??
    `${month}${language === "ko" ? "월" : "月"}`;
  const weekday = calendar.weekdays[date.getUTCDay()];
  const dateNumeric = eastAsian
    ? `${year}/${month}/${day}`
    : calendar === english
      ? `${padDayOrTime(month)}/${padDayOrTime(day)}/${year}`
      : language === "de"
        ? `${padDayOrTime(day)}.${padDayOrTime(month)}.${year}`
        : `${padDayOrTime(day)}/${padDayOrTime(month)}/${year}`;
  const dateLong = eastAsian
    ? language === "ko"
      ? `${year}년 ${month}월 ${day}일`
      : `${year}年${month}月${day}日`
    : language === "de"
      ? `${day}. ${namedMonth} ${year}`
      : language === "es" || language === "pt"
        ? `${day} de ${namedMonth} de ${year}`
        : `${day} ${namedMonth} ${year}`;
  const hours = date.getUTCHours();
  const minutes = padDayOrTime(date.getUTCMinutes());
  const seconds = padDayOrTime(date.getUTCSeconds());
  const time24 = `${padDayOrTime(hours)}:${minutes}`;
  const time12 = `${hours % 12 || 12}:${minutes}`;
  const meridiem = (calendar.meridiem ?? ["AM", "PM"])[hours < 12 ? 0 : 1];
  const shortTime = eastAsian
    ? `${meridiem} ${time12}`
    : `${time12} ${meridiem}`;
  const longTime = eastAsian
    ? `${meridiem} ${time12}:${seconds}`
    : `${time12}:${seconds} ${meridiem}`;

  // Slot order follows the Microsoft Office DrawingML text field implementation notes.
  switch (format) {
    case "datetimeFigureOut":
    case "datetime1":
      return dateNumeric;
    case "datetime2":
      return calendar === english
        ? `${weekday}, ${namedMonth} ${day}, ${year}`
        : `${weekday}${language === "de" ? "," : ""} ${dateLong}`;
    case "datetime3":
      return dateLong;
    case "datetime4":
      return calendar === english ? `${namedMonth} ${day}, ${year}` : dateLong;
    case "datetime5":
      return `${day}-${monthAbbrev}-${shortYear}`;
    case "datetime6":
      return `${namedMonth} ${shortYear}`;
    case "datetime7":
      return `${monthAbbrev}-${shortYear}`;
    case "datetime8":
      return `${dateNumeric} ${shortTime}`;
    case "datetime9":
      return `${dateNumeric} ${longTime}`;
    case "datetime10":
      return time24;
    case "datetime11":
      return `${time24}:${seconds}`;
    case "datetime12":
      return shortTime;
    case "datetime13":
      return longTime;
    default: {
      const exhaustive: never = format;
      return exhaustive;
    }
  }
}
