function synchronizujGrafikZKalendarzem() {
  const ID_ARKUSZA_Z_GRAFIKIEM = "...";
  const NAZWA_PRACOWNIKA = "...";
  const ID_KALENDARZA = "...";
  
  const ROK = 2026; // Zmień na 2027, gdy wejdzie nowy rok
  const CZAS_ZMIANY_W_GODZINACH = 8;
  const DOMYSLNY_TYTUL = "HD";

  const arkusz = SpreadsheetApp.openById(ID_ARKUSZA_Z_GRAFIKIEM);
  const karty = arkusz.getSheets();
  const kalendarz = CalendarApp.getCalendarById(ID_KALENDARZA);

  const miesiace = [
    "styczeń", "luty", "marzec", "kwiecień", "maj", "czerwiec",
    "lipiec", "sierpień", "wrzesień", "październik", "listopad", "grudzień"
  ];

  const kodyCalodniowe = {
    "D": "Nocka / Delegacja"
  };

  const tytulyDodatkowe = {
    "A":  "Alerty",
    "O1": "O1",
    "O2": "O2"
  };

  karty.forEach(karta => {
    const nazwaKarty = karta.getName().trim().toLowerCase();
    if (!miesiace.includes(nazwaKarty)) return;

    const zakres = karta.getDataRange();
    const dane = zakres.getValues();
    const tla = zakres.getBackgrounds(); // Pobieramy macierz kolorów tła w formacie HEX (np. "#ff0000")

    if (dane.length < 2) return;

    let indeksPracownika = -1;
    for (let r = 1; r < dane.length; r++) {
      if (String(dane[r][1]).trim().toLowerCase() === NAZWA_PRACOWNIKA.toLowerCase()) {
        indeksPracownika = r;
        break;
      }
    }

    if (indeksPracownika === -1) return;

    const wierszDat = dane[0];
    const wierszZmian = dane[indeksPracownika];
    const wierszKolorow = tla[indeksPracownika]; // Kolory tła w Twoim wierszu

    for (let c = 4; c < wierszDat.length; c++) {
      const surowaData = wierszDat[c];
      const kodZmiany = String(wierszZmian[c]).trim();
      const kolorTlaHex = wierszKolorow[c];

      if (!surowaData || !kodZmiany) continue;

      const dataDnia = parsujDate(surowaData, ROK);
      if (!dataDnia) continue;

      // Dopasowujemy kolor z arkusza do palety Kalendarza Google (null jeśli tło jest białe)
      const kolorKalendarza = dopasujKolorKalendarza(kolorTlaHex);

      const poczatekDnia = new Date(dataDnia.getFullYear(), dataDnia.getMonth(), dataDnia.getDate(), 0, 0, 0);
      const koniecDnia = new Date(dataDnia.getFullYear(), dataDnia.getMonth(), dataDnia.getDate(), 23, 59, 59);
      const istniejace = kalendarz.getEvents(poczatekDnia, koniecDnia);

      // 1. KODY CAŁODNIOWE (np. "D")
      if (kodyCalodniowe[kodZmiany]) {
        const tytulWydarzenia = kodyCalodniowe[kodZmiany];
        let juzIstnieje = false;

        istniejace.forEach(ev => {
          if (ev.getDescription() === "AUTO_GRAFIK") {
            if (!ev.isAllDayEvent()) {
              ev.deleteEvent();
            } else {
              if (ev.getTitle() !== tytulWydarzenia) {
                ev.setTitle(tytulWydarzenia);
              }
              ustawKolorWydarzenia(ev, kolorKalendarza);
              juzIstnieje = true;
            }
          }
        });

        if (!juzIstnieje) {
          const noweEv = kalendarz.createAllDayEvent(tytulWydarzenia, poczatekDnia, {
            description: "AUTO_GRAFIK"
          });
          ustawKolorWydarzenia(noweEv, kolorKalendarza);
        }
        continue;
      }

      // 2. ZMIANY GODZINOWE
      const dopasowanie = kodZmiany.match(/^(\d{1,2})(?::(\d{2}))?(.*)$/);
      if (!dopasowanie) continue;

      const godzinaStart = parseInt(dopasowanie[1], 10);
      const minutaStart = dopasowanie[2] ? parseInt(dopasowanie[2], 10) : 0;
      const dopisek = dopasowanie[3].trim();

      if (godzinaStart > 23 || minutaStart > 59) continue;

      const tytulWydarzenia = dopisek
        ? (tytulyDodatkowe[dopisek] || dopisek)
        : DOMYSLNY_TYTUL;

      const start = new Date(dataDnia.getFullYear(), dataDnia.getMonth(), dataDnia.getDate(), godzinaStart, minutaStart);
      const koniec = new Date(start.getTime() + CZAS_ZMIANY_W_GODZINACH * 60 * 60 * 1000);

      let juzIstnieje = false;

      istniejace.forEach(ev => {
        if (ev.getDescription() === "AUTO_GRAFIK") {
          if (ev.isAllDayEvent()) {
            ev.deleteEvent();
          } else {
            if (
              ev.getStartTime().getTime() !== start.getTime() ||
              ev.getEndTime().getTime() !== koniec.getTime() ||
              ev.getTitle() !== tytulWydarzenia
            ) {
              ev.setTime(start, koniec);
              ev.setTitle(tytulWydarzenia);
            }
            ustawKolorWydarzenia(ev, kolorKalendarza);
            juzIstnieje = true;
          }
        }
      });

      if (!juzIstnieje) {
        const noweEv = kalendarz.createEvent(tytulWydarzenia, start, koniec, {
          description: "AUTO_GRAFIK"
        });
        ustawKolorWydarzenia(noweEv, kolorKalendarza);
      }
    }
  });
}

// Ustawia kolor tylko wtedy, gdy różni się od obecnego (oszczędza limity zapytań API Google)
function ustawKolorWydarzenia(ev, docelowyKolor) {
  const docelowyStr = docelowyKolor ? String(docelowyKolor) : "";
  if (ev.getColor() !== docelowyStr) {
    ev.setColor(docelowyStr);
  }
}

// Znajduje najbliższy z 11 dostępnych kolorów Kalendarza Google na podstawie HEX z komórki
function dopasujKolorKalendarza(hex) {
  if (!hex) return null;
  const czystyHex = hex.toLowerCase().trim();

  // Ignorujemy białe i niemal białe tło (zostaje domyślny kolor kalendarza)
  if (czystyHex === "#ffffff" || czystyHex === "#fff") return null;

  const rgb = hexNaRgb(czystyHex);
  if (!rgb) return null;

  // Jeśli tło jest bardzo jasne (np. lekki szary/białawy odcień), również traktujemy jako brak koloru
  if (rgb.r > 245 && rgb.g > 245 && rgb.b > 245) return null;

  // Oficjalna paleta 11 kolorów wydarzeń w Kalendarzu Google
  const paletaKalendarza = [
    { kolor: CalendarApp.EventColor.PALE_BLUE,   rgb: { r: 164, g: 189, b: 252 } }, // Lawendowy
    { kolor: CalendarApp.EventColor.PALE_GREEN,  rgb: { r: 122, g: 231, b: 191 } }, // Szałwiowy
    { kolor: CalendarApp.EventColor.MAUVE,       rgb: { r: 219, g: 173, b: 255 } }, // Winogronowy
    { kolor: CalendarApp.EventColor.PALE_RED,    rgb: { r: 255, g: 136, b: 124 } }, // Flamingowy
    { kolor: CalendarApp.EventColor.YELLOW,      rgb: { r: 251, g: 215, b: 91 } },  // Bananowy
    { kolor: CalendarApp.EventColor.ORANGE,      rgb: { r: 255, g: 184, b: 120 } }, // Mandarynkowy
    { kolor: CalendarApp.EventColor.CYAN,        rgb: { r: 70,  g: 214, b: 219 } }, // Pawi
    { kolor: CalendarApp.EventColor.GRAY,        rgb: { r: 225, g: 225, b: 225 } }, // Grafitowy
    { kolor: CalendarApp.EventColor.BLUE,        rgb: { r: 84,  g: 132, b: 237 } }, // Jagodowy
    { kolor: CalendarApp.EventColor.GREEN,       rgb: { r: 81,  g: 183, b: 73 } },  // Bazyliowy
    { kolor: CalendarApp.EventColor.RED,         rgb: { r: 220, g: 33,  b: 39 } }   // Pomidorowy
  ];

  let najlepszyKolor = null;
  let najmniejszyDystans = Infinity;

  paletaKalendarza.forEach(pozycja => {
    const dystans = Math.sqrt(
      Math.pow(rgb.r - pozycja.rgb.r, 2) +
      Math.pow(rgb.g - pozycja.rgb.g, 2) +
      Math.pow(rgb.b - pozycja.rgb.b, 2)
    );
    if (dystans < najmniejszyDystans) {
      najmniejszyDystans = dystans;
      najlepszyKolor = pozycja.kolor;
    }
  });

  return najlepszyKolor;
}

function hexNaRgb(hex) {
  const wynik = /^#?([a-f\d]{2})([a-f\d]{2})([a-f\d]{2})$/i.exec(hex);
  return wynik ? {
    r: parseInt(wynik[1], 16),
    g: parseInt(wynik[2], 16),
    b: parseInt(wynik[3], 16)
  } : null;
}

function parsujDate(wartosc, domyslnyRok) {
  if (wartosc instanceof Date && !isNaN(wartosc)) {
    return wartosc;
  }
  const tekst = String(wartosc).trim();
  const dopasowanie = tekst.match(/^(\d{1,2})[-./](\d{1,2})$/);
  if (dopasowanie) {
    const dzien = parseInt(dopasowanie[1], 10);
    const miesiac = parseInt(dopasowanie[2], 10) - 1;
    return new Date(domyslnyRok, miesiac, dzien);
  }
  return null;
}
