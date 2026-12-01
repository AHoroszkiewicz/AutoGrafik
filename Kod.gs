function synchronizujGrafikZKalendarzem() {
  const ID_ARKUSZA_Z_GRAFIKIEM = "...";
  const NAZWA_PRACOWNIKA = "...";
  const ID_KALENDARZA = "...";
  const ROK = 2026; // Zmień na 2027, gdy wejdzie nowy rok

  const arkusz = SpreadsheetApp.openById(ID_ARKUSZA_Z_GRAFIKIEM);
  const karty = arkusz.getSheets();
  const kalendarz = CalendarApp.getCalendarById(ID_KALENDARZA);

  const miesiace = [
    "styczeń", "luty", "marzec", "kwiecień", "maj", "czerwiec",
    "lipiec", "sierpień", "wrzesień", "październik", "listopad", "grudzień"
  ];

  // Mapa zmian: dodanie 'calodniowe: true' tworzy pasek na górze dnia zamiast konkretnych godzin
  const godzinyZmian = {
    "6":     { start: [6, 0],   koniec: [14, 0] },
    "6A":    { start: [6, 0],   koniec: [14, 0], tytul: "Alerty" },
    "7":     { start: [7, 0],   koniec: [15, 0] },
    "7O1":   { start: [7, 0],   koniec: [15, 0], tytul: "O1" },
    "7O2":   { start: [7, 0],   koniec: [15, 0], tytul: "O2" },
    "9":     { start: [9, 0],   koniec: [17, 0] },
    "12A":   { start: [12, 0],  koniec: [20, 0], tytul: "Alerty" },
    "14":    { start: [14, 0],  koniec: [22, 0] },
    "14O1":  { start: [14, 0],  koniec: [22, 0], tytul: "O1" },
    "14O2":  { start: [14, 0],  koniec: [22, 0], tytul: "O2" },
    "14A":   { start: [14, 0],  koniec: [22, 0], tytul: "Alerty" },
    "14:30": { start: [14, 30], koniec: [22, 30] },
    "D":     { calodniowe: true, tytul: "Nocka / Delegacja" }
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

      if (!surowaData || !godzinyZmian[kodZmiany]) continue;

      const dataDnia = parsujDate(surowaData, ROK);
      if (!dataDnia) continue;

      const plan = godzinyZmian[kodZmiany];
      const czyCalodniowe = Boolean(plan.calodniowe);
      const tytulWydarzenia = plan.tytul || "HD";

      const poczatekDnia = new Date(dataDnia.getFullYear(), dataDnia.getMonth(), dataDnia.getDate(), 0, 0, 0);
      const koniecDnia = new Date(dataDnia.getFullYear(), dataDnia.getMonth(), dataDnia.getDate(), 23, 59, 59);
      const istniejace = kalendarz.getEvents(poczatekDnia, koniecDnia);

      let juzIstnieje = false;

      if (czyCalodniowe) {
        // --- OBSŁUGA WYDARZENIA CAŁODNIOWEGO ---
        istniejace.forEach(ev => {
          if (ev.getDescription() === "AUTO_GRAFIK") {
            if (!ev.isAllDayEvent()) {
              // Jeśli wcześniej była zwykła zmiana godzinowa, usuwamy ją, by zastąpić całodniową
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

      } else {
        // --- OBSŁUGA STANDARDOWEJ ZMIANY GODZINOWEJ ---
        const start = new Date(dataDnia.getFullYear(), dataDnia.getMonth(), dataDnia.getDate(), plan.start[0], plan.start[1]);
        const koniec = new Date(dataDnia.getFullYear(), dataDnia.getMonth(), dataDnia.getDate(), plan.koniec[0], plan.koniec[1]);

        istniejace.forEach(ev => {
          if (ev.getDescription() === "AUTO_GRAFIK") {
            if (ev.isAllDayEvent()) {
              // Jeśli wcześniej było całodniowe "D", usuwamy je, by wstawić zwykłą zmianę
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
