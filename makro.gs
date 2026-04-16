// Zaciągamy surowe dane z bazy (arkusz "lista"). Bez tego ani rusz.
function getData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lista = ss.getSheetByName("lista").getDataRange().getValues();
  return { lista };
}

/** PARSE SKILLS **/
// Przemielenie "x" i "xx" na cyferki (1 i 2). Skrypt musi wiedzieć, kto w czym jest dobry.
function parseSkills(lista) {
  const skills = {};
  const headers = lista[3];

  for (let col = 2; col < headers.length; col++) {
    if (headers[col]) skills[headers[col]] = {};
  }

  for (let row = 4; row < lista.length; row++) {
    const skill = lista[row][1];
    if (!skill) continue;

    const nameSkill = skill.toString().trim().toLowerCase();

    for (let col = 2; col < headers.length; col++) {
      const name = headers[col];
      if (!name) continue;

      const v = (lista[row][col] || "").toString().toLowerCase();
      skills[name][nameSkill] = v === "xx" ? 2 : v === "x" ? 1 : 0;
    }
  }

  return skills;
}

/** WYMAGANIA **/
// ---> TUTAJ MOŻESZ ZMIENIAĆ <---
function getRequirements(total) {
  // Ilu ludzi to u was pełen skład na zmianie?
  const IDEALNA_OBSADA = 13;

  // Zamiast pisać "komplet" czy "minus1", używamy po prostu liczby brakujących osób.
  // 0 = komplet, 1 = brakuje jednej osoby, 5 = brakuje 5 osób, itd.
  const t = {
    0: { naprawy: 2, stolik: 4, równanie: 2, paskowane: 2, wózek: 1, prowadzący: 2 },
    1: { naprawy: 2, stolik: 4, równanie: 2, paskowane: 2, wózek: 1, prowadzący: 1 },
    2: { naprawy: 1, stolik: 4, równanie: 2, paskowane: 2, wózek: 1, prowadzący: 1 },
    3: { naprawy: 1, stolik: 4, równanie: 2, paskowane: 2, wózek: 1, prowadzący: 0 },
    4: { naprawy: 1, stolik: 4, równanie: 2, paskowane: 1, wózek: 1, prowadzący: 0 },
    // 5: { naprawy: 1, stolik: 3, równanie: 2, paskowane: 1, wózek: 1, prowadzący: 0 }, <-- tak dopisujesz kolejne braki
    // 6: { ... }
  };

  //jakbyś kiedyś potrzebował dodać nowe stanowisko, nie wiem np. magazyn do tej tabeli
  //to wpisujesz je też tu u góry tak jak bedziesz potrzebował i na dole w function clearDayAssignments()

  const missing = IDEALNA_OBSADA - total;

  // Jak jest więcej ludzi niż 13, to i tak bierzemy wariant "0" (komplet)
  if (missing <= 0) return t[0];

  // Skrypt sam szuka, jaki jest największy zdefiniowany przez ciebie minus (teraz to 4)
  const maxMinus = Math.max(...Object.keys(t).map(Number));

  // Bezpiecznik: jeśli brakuje np. 7 osób, a ty opisałeś scenariusze tylko do 4,
  // skrypt nie wywali błędu, tylko załaduje najcięższe przewidziane cięcia (czyli wariant 4).
  if (missing >= maxMinus) return t[maxMinus];

  // W każdym innym wypadku po prostu ładuje odpowiedni wariant (np. dla missing = 2, weźmie t[2])
  return t[missing];
}

/** DOSTĘPNI **/
// Wyłapywanie tych, co ich dzisiaj nie ma.
function getAvailableEmployees(sheet, col, all) {
  const vals = sheet.getRange(5, col, 50, 1).getValues().flat();
  const emps = sheet.getRange(5, 2, 50, 1).getValues().flat(); 
  const bad = new Set();

  for (let i = 0; i < vals.length; i++) {
    const v = (vals[i] || "").toString().toUpperCase();

    // ---> TUTAJ MOŻESZ ZMIENIAĆ <---
    // Jeśli kiedyś dodasz sobie nowy kod nieobecności (np. "OPIEKA" albo "BUNT"), dopisz go do tej listy,
    // żeby algorytm nie próbował wsadzić tego kogoś do grafiku.
    if (["KREW","UW","BADANIA","CH","TATUSIOWE"].includes(v)) {
      if (emps[i]) bad.add(emps[i].toString().trim());
    }
  }

  return all.filter(n => !bad.has(n));
}

/** PRZYDZIAŁ DNIA **/
// Rdzeń całego systemu (algorytm z nawrotami). Szuka optymalnego ułożenia, a jak zabrnie w ślepą uliczkę, to cofa i próbuje inaczej.
function assignDay(skills, sheet, col, history, randomness) {
  const all = Object.keys(skills);
  const available = getAvailableEmployees(sheet, col, all);
  const req = getRequirements(available.length);

  // LOKOWANIE SZTYWNYCH ZMIAN (komórki z wykrzyknikiem, np. "!WÓZEK")
  const vals = sheet.getRange(5, col, 50, 1).getValues().flat();
  const emps = sheet.getRange(5, 2, 50, 1).getValues().flat();
  const preAssignedEmps = new Set();
  const preAssignedResult = {};

  for (let i = 0; i < vals.length; i++) {
    const v = (vals[i] || "").toString().trim().toUpperCase();
    if (v.startsWith("!")) {
      const pos = v.substring(1).toLowerCase();
      const emp = emps[i] ? emps[i].toString().trim() : "";
      
      if (emp && req[pos] !== undefined) {
        if (req[pos] > 0) req[pos]--; 
        preAssignedEmps.add(emp);
        if (!preAssignedResult[pos]) preAssignedResult[pos] = [];
        preAssignedResult[pos].push(emp);
      }
    }
  }

  const slots = [];
  for (const pos in req) {
    for (let i = 0; i < req[pos]; i++) slots.push(pos);
  }

  // Sortujemy dziury do załatania. Najpierw obstawiamy te stanowiska, na które mamy najmniej chętnych.
  slots.sort((a, b) => {
    const cA = available.filter(emp => (skills[emp][a] || 0) > 0 && !preAssignedEmps.has(emp)).length;
    const cB = available.filter(emp => (skills[emp][b] || 0) > 0 && !preAssignedEmps.has(emp)).length;
    return cA - cB;
  });

  let bestAssignment = {};
  let maxAssigned = -1;
  const usedEmps = new Set(preAssignedEmps);
  const currentAssignment = {};

  function backtrack(slotIndex) {
    // Zapamiętujemy najlepszy wynik, żeby nie wyjść z pustymi rękami, jak brakuje ludzi do kompletu
    if (usedEmps.size > maxAssigned) {
      maxAssigned = usedEmps.size;
      bestAssignment = { ...currentAssignment };
    }

    if (slotIndex === slots.length) return true; 

    const pos = slots[slotIndex];
    const candidates = available.filter(emp => !usedEmps.has(emp) && (skills[emp][pos] || 0) > 0);

    candidates.sort((a, b) => {
      const flexA = Object.values(skills[a]).filter(v => v > 0).length;
      const flexB = Object.values(skills[b]).filter(v => v > 0).length;

      // ---> KLUCZOWA ZASADA <---
      // Jednoskillowcy jak np. Kamil mają wjazd bez kolejki na swoje jedyne stanowisko. 
      // Mają w dupie tasowanie i historię – robią to, co umieją, byle w ogóle pracować.
      if (flexA === 1 && flexB !== 1) return -1;
      if (flexB === 1 && flexA !== 1) return 1;

      const skillA = skills[a][pos] || 0;
      const skillB = skills[b][pos] || 0;
      const histA = history[a]?.[pos] || 0;
      const histB = history[b]?.[pos] || 0;

      // Filtry decyzyjne zależne od ustawionego poziomu rotacji. Odpalają się po kolei.
      if (randomness >= 2 && histA !== histB) return histA - histB;
      if (randomness <= 3 && flexA !== flexB) return flexA - flexB;
      if (randomness <= 4 && skillA !== skillB) return skillB - skillA;

      return Math.random() - 0.5;
    });

    // Puste miejsce? Trudno, lecimy dalej, ratujemy resztę dniówki.
    if (candidates.length === 0) {
      if (backtrack(slotIndex + 1)) return true;
    }

    // Sprawdzanie kolejnych kandydatów z listy
    for (const emp of candidates) {
      currentAssignment[slotIndex] = emp;
      usedEmps.add(emp);

      if (backtrack(slotIndex + 1)) return true; // Siadło!

      // Ślepa uliczka - wywalamy chłopa i próbujemy z następnym
      usedEmps.delete(emp);
      delete currentAssignment[slotIndex];
    }

    return false;
  }

  backtrack(0);

  // Pakujemy wynik do eleganckiego obiektu, z którym reszta kodu sobie poradzi
  const result = {};
  for (const pos in req) result[pos] = preAssignedResult[pos] ? [...preAssignedResult[pos]] : [];

  const assignedEmps = new Set(preAssignedEmps);
  for (const slotIdx in bestAssignment) {
    const emp = bestAssignment[slotIdx];
    const pos = slots[slotIdx];
    result[pos].push(emp);
    assignedEmps.add(emp);
  }

  return result;
}

/** GENEROWANIE **/
// Przelatuje przez wybrane dni, dzień po dniu, i prowadzi "zeszyt z historią",
// żeby wiedzieć, kto wczoraj jebał na naprawach, a kto przy paskowaniu.
function generateWeek(skills, days, sheet, startCol, randomness) {
  const week = [];
  const history = {};

  for (let d = 0; d < days; d++) {
    const dayResult = assignDay(skills, sheet, startCol + d, history, randomness);
    week.push(dayResult);

    for (const pos in dayResult) {
      for (const emp of dayResult[pos]) {
        if (!history[emp]) history[emp] = {};
        if (!history[emp][pos]) history[emp][pos] = 0;
        history[emp][pos]++;
      }
    }
  }

  return week;
}

/** START **/
// Zczytuje z arkusza, który dokładnie fragment kolumn zaznaczyłeś myszką.
function getSelectedRangeInfo(sheet) {
  const r = sheet.getActiveRange();
  return {
    startCol: r.getColumn(),
    days: r.getNumColumns()
  };
}

/** ZAPIS **/
// Wrzuca ostateczny werdykt do excela. Pilnuje, żeby nadpisać tylko puste komórki 
// (nie tyka tych, gdzie wcześniej wpisałeś wolne albo sztywne przypisania z !).
function writeWeekToSheetFrom(sheet, week, startCol) {
  const emp = sheet.getRange(5, 2, 50, 1).getValues().flat();

  for (let d = 0; d < week.length; d++) {
    const day = week[d];

    for (const pos in day) {
      for (const name of day[pos]) {
        const row = emp.indexOf(name);
        if (row === -1) continue;

        const cell = sheet.getRange(5 + row, startCol + d);

        if (!cell.getValue()) {
          cell.setValue(pos.toUpperCase());
        }
      }
    }
  }
}

/** CZYSZCZENIE DNIA (Zostawia UW, CH itp. w spokoju) **/
// Robi porządek przed nałożeniem nowego grafiku. Kasuje same robocze przydziały.
function clearDayAssignments(sheet, col) {
  const range = sheet.getRange(5, col, 50, 1);
  const vals = range.getValues();
  
  // ---> TUTAJ MOŻESZ ZMIENIAĆ <---
  // Lista tagów, które program ma prawo wykasować. Jeśli w getRequirements() dodasz 
  // np. "MAGAZYN", to musisz to słowo dopisać tutaj (wielkimi literami).
  const assignments = ["NAPRAWY", "STOLIK", "RÓWNANIE", "PASKOWANE", "WÓZEK", "PROWADZĄCY", "BRAK"];

  for (let i = 0; i < vals.length; i++) {
    const v = (vals[i][0] || "").toString().toUpperCase();
    if (assignments.includes(v)) {
      vals[i][0] = ""; // Wywalamy tylko stanowiska robocze, nieobecności i zablokowane z "!" zostają
    }
  }
  
  range.setValues(vals);
}

/** NANOSZENIE / NAPRAWA **/
// Główny wyzwalacz akcji. Podpinasz to pod guzik albo odpalasz z menu.
function naniesGrafik() {
  
  // ---> TUTAJ MOŻESZ ZMIENIAĆ <---
  // Ustawienie balansu tasowania ludzi w grafiku. 
  // 1 = beton (ci sami na tych samych stanowiskach o ile to możliwe)
  // 5 = max rotacja (codziennie inna robota o ile skille pozwalają)
  const ROTACJA_LVL = 5; 

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("obsada stanowisk 2026");

  const { lista } = getData();
  const skills = parseSkills(lista);
  const sel = getSelectedRangeInfo(sheet);

  const history = {}; 
  const week = [];

  for (let d = 0; d < sel.days; d++) {
    const col = sel.startCol + d;
    
    // 1. Oczyszczamy przedpole (tylko robocze stanowiska lecą w kosz)
    clearDayAssignments(sheet, col); 
    
    // 2. Silnik przelicza wszystko od nowa uwzględniając obecny stan (L4, urlopy)
    const dayResult = assignDay(skills, sheet, col, history, ROTACJA_LVL); 
    week.push(dayResult);
  }

  // 3. Wrzutka gotowego planu na czysty obszar
  writeWeekToSheetFrom(sheet, week, sel.startCol);
}