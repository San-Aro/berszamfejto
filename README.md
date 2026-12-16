# Pedagógus Bérszámfejtő Konzolos Alkalmazás

Egyszerű C# konzolos alkalmazás, amely egy Excel-táblázatban rögzített tanórák adatai alapján pedagógusonként külön-külön, hivatalos formátumú PDF elszámolólapot generál.

**Készítette:** Sándor Áron és Knézi Alex

---

## Hogyan működik a program?

Az alkalmazás 6 jól elkülöníthető lépésben dolgozza fel az adatokat és készíti el a kész elszámolólapokat:

### 1. Beállítások betöltése és tárolása
Indításkor a program ellenőrzi, hogy a saját mappájában létezik-e már a `berszamfejto_beallitasok.txt` fájl.
* **Első használatkor:** Bekéri a felhasználótól az egységes órabért (Ft/óra) és az igazgató nevét, majd elmenti ezeket ebbe a két soros szöveges fájlba.
* **Későbbi indításkor:** Automatikusan betölti a korábban elmentett adatokat, megjeleníti őket a képernyőn, és rákérdez (`i / n`), hogy a felhasználó szeretné-e módosítani őket. Így nem kell minden egyes elszámolásnál újra megadni a fix adatokat.

### 2. Bemeneti fájl bekérése az Asztalról
A program bekéri a feldolgozandó Excel-táblázat nevét, és automatikusan a felhasználó Asztalán (Desktop) keresi azt. Ha a felhasználó lehagyja a `.xlsx` kiterjesztést, a program magától pótolja. Amennyiben a fájl nem található, hibaüzenetet ad és újra bekéri a nevet, így elkerülhető a program váratlan leállása. Emellett kiolvassa az intézmény hivatalos fejlécét az `Elszámolólap_MINTA.xlsx` sablonból.

### 3. Óraadatok szűrése és helyettesítések kezelése
A program sorról sorra végigmegy a táblázat rekordjain, és minden egyes tanórát megvizsgál:
* **Elmaradt órák kiszűrése:** Ha az óra státusza *"Elmaradt"*, a program figyelmen kívül hagyja a sort, így az nem kerül be a bérszámfejtésbe.
* **Helyettesítések elszámolása:** Ha egy megtartott óránál ki van töltve a *Helyettesítő pedagógus* oszlop, a program nem az eredeti tanárnak, hanem automatikusan a **helyettesítő pedagógusnak** írja jóvá az órát.
* **Adattárolás:** Minden érvényes, megtartott órát egy `Tanora` objektumba ment el (dátum, elszámolt pedagógus neve, osztály/csoport, tantárgy).

### 4. Az elszámolási időszak automatikus felismerése
A program megvizsgálja a beolvasott órák dátumait, és többségi elv alapján (a leggyakrabban előforduló év és hónap párosból) meghatározza, melyik hónap elszámolásáról van szó. Ennek megfelelően állítja be a dokumentum főcímét (pl. *„A 2026. december hónap során...”*), a táblázat oszlopfejlécét (pl. `DEC.`), valamint a generált fájlok nevét.

### 5. Pedagógusok szétválogatása és órák csoportosítása
A rendszer kigyűjti az összes érintett pedagógust ABC-sorrendben, majd minden tanárra külön elvégzi az összesítést:
* Az órákat **osztály/csoport és tantárgy** szerint csoportosítja.
* Csoporton belül összeszámolja a megtartott órák darabszámát, valamint dátum szerint napi bontásba rendezi őket (pl. `2026.12.05 2 óra`).
* Kiszámolja a tanár összes havi óraszámát, és megszorozza a beállított órabérrel a bruttó kifizetendő összeg meghatározásához.

### 6. PDF elszámolólapok generálása
Végül a program minden pedagógus számára külön PDF dokumentumot hoz létre az Asztalon `Elszamololap_<Pedagogus_Neve>_<ÉV>_<HÓNAP>.pdf` elnevezéssel. A dokumentum aljára automatikusan bekerül az exportálás pillanatában érvényes rendszerdátum keltezésként, valamint az aláírási rész az igazgató nevével.

---

## Használat röviden

1. Helyezd el az órákat tartalmazó `.xlsx` táblázatot (és a fejlécet biztosító `Elszámolólap_MINTA.xlsx` fájlt) az **Asztalra**.
2. Indítsd el a programot.
3. Ellenőrizd vagy add meg az órabért és az igazgató nevét.
4. Írd be az Asztalon lévő Excel-fájl nevét.
5. A kész, nyomtatható PDF elszámolólapok néhány másodpercen belül megjelennek az **Asztalon**.

---

## Fájlstruktúra

* `Program.cs` – A teljes alkalmazás forráskódja (`Tanora` és `Beallitasok` adatmodellek, Excel feldolgozás, PDF generálás).
* `berszamfejto_beallitasok.txt` – A program mappájában automatikusan létrejövő beállításfájl (1. sor: órabér, 2. sor: igazgató neve).
* `Elszamololap_<Pedagogus_Neve>_<ÉV>_<HÓNAP>.pdf` – Az Asztalra exportált egyéni elszámolólapok.