function synchronizujGrafikZKalendarzem() {
  const ID_ARKUSZA_Z_GRAFIKIEM = "...";
  const NAZWA_PRACOWNIKA = "...";
  const ID_KALENDARZA = "...";
  
  const ROK = 2026; // Zmień na 2027, gdy wejdzie nowy rok
  const CZAS_ZMIANY_W_GODZINACH = 8; // Długość standardowej zmiany (możesz wpisać np. 7.5 lub 12)
  const DOMYSLNY_TYTUL = "HD";

  const arkusz = SpreadsheetApp.openById(ID_ARKUSZA_Z_GRAFIKIEM);
  const karty = arkusz.getSheets();
  const kalendarz = CalendarApp.getCalendarById(ID_KALENDARZA);

  const miesiace = [
    "styczeń", "luty", "marzec", "kwiecień", "maj", "czerwiec",
    "lipiec", "sierpień", "wrzesień", "październik", "listopad", "grudzień"
  ];

  // Wyjątki całodniowe (bez podanej godziny startu)
  const kodyCalodniowe = {
    "D": "Nocka / Delegacja"
  };

  // Mapowanie dopisków po godzinie na tytuł wydarzenia (jeśli brak dopisku -> DOMYSLNY_TYTUL)
  const tytulyDodatkowe = {
    "A":  "Alerty",
    "O1": "O1",
    "O2": "O2"
  };

  karty.forEach(karta => {
    const nazwaKarty = karta.getName().trim().toLowerCase();
    if (!miesiace.includes(nazwaKarty)) return;

    const dane = karta.getDataRange().getValues();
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

    for (let c = 4; c < wierszDat.length; c++) {
      const surowaData = wierszDat[c];
      const kodZmiany = String(wierszZmian[c]).trim();

      if (!surowaData || !kodZmiany) continue;

      const dataDnia = parsujDate(surowaData, ROK);
      if (!dataDnia) continue;

      const poczatekDnia = new Date(dataDnia.getFullYear(), dataDnia.getMonth(), dataDnia.getDate(), 0, 0, 0);
      const koniecDnia = new Date(dataDnia.getFullYear(), dataDnia.getMonth(), dataDnia.getDate(), 23, 59, 59);
      const istniejace = kalendarz.getEvents(poczatekDnia, koniecDnia);

      // 1. SPRAWDZAMY KODY CAŁODNIOWE (np. "D")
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
              juzIstnieje = true;
            }
          }
        });

        if (!juzIstnieje) {
          kalendarz.createAllDayEvent(tytulWydarzenia, poczatekDnia, {
            description: "AUTO_GRAFIK"
          });
        }
        continue;
      }

      // 2. SPRAWDZAMY ZMIANY GODZINOWE (dowolna liczba na początku, np. "6", "14:30", "8A", "10O1")
      const dopasowanie = kodZmiany.match(/^(\d{1,2})(?::(\d{2}))?(.*)$/);
      if (!dopasowanie) continue; // Pomijamy wolne (np. "W", "U", "L4")

      const godzinaStart = parseInt(dopasowanie[1], 10);
      const minutaStart = dopasowanie[2] ? parseInt(dopasowanie[2], 10) : 0;
      const dopisek = dopasowanie[3].trim();

      // Walidacja, żeby nie złapać np. błędnej liczby "35" jako godziny
      if (godzinaStart > 23 || minutaStart > 59) continue;

      const tytulWydarzenia = dopisek
        ? (tytulyDodatkowe[dopisek] || dopisek)
        : DOMYSLNY_TYTUL;

      const start = new Date(dataDnia.getFullYear(), dataDnia.getMonth(), dataDnia.getDate(), godzinaStart, minutaStart);
      // Dodajemy czas zmiany w milisekundach (obsługuje też niepełne godziny, np. 7.5h)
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
            juzIstnieje = true;
          }
        }
      });

      if (!juzIstnieje) {
        kalendarz.createEvent(tytulWydarzenia, start, koniec, {
          description: "AUTO_GRAFIK"
        });
      }
    }
  });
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
