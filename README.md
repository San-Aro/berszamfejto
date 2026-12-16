# Pedagógus Bérszámfejtő Konzolos Alkalmazás

Egyszerű C# konzolos alkalmazás, amely egy Excel-táblázatban rögzített tanórák adatai alapján pedagógusonként külön-külön, hivatalos formátumú PDF elszámolólapot generál.

## Főbb funkciók

* **Excel adatok feldolgozása (`ClosedXML`):** Beolvassa az Asztalon található óraexportot, és osztály/csoport, valamint tantárgy szerint rendezi a megtartott órákat.
* **Elmaradt és helyettesített órák kezelése:**
  * Az *"Elmaradt"* státuszú órákat automatikusan figyelmen kívül hagyja.
  * Helyettesítés esetén az órát a **helyettesítő pedagógus** nevére számolja el.
* **Automatikus időszak-felismerés:** A táblázatban szereplő dátumok alapján automatikusan meghatározza az elszámolási évet és hónapot (pl. `2026. november` / `NOV.`).
* **Tartós beállítások mentése:** Első indításkor bekéri az egységes órabért és az igazgató nevét, majd elmenti a program mappájába (`berszamfejto_beallitasok.txt`), így a következő futtatáskor nem kell újra begépelni, de bármikor módosítható.
* **PDF generálás (`QuestPDF`):** Minden pedagógus számára külön PDF fájlt hoz létre az Asztalon (pl. `Elszamololap_Alma_Anna_2026_11.pdf`), napi órabontással, összesítéssel, bruttó bérrel és az exportálás napjának keltezésével.

---

## Követelmények és telepítés

A projekt futtatásához szükséges környezet és NuGet csomagok:

* **.NET 8.0** (vagy újabb) SDK / Visual Studio
* **ClosedXML** (Excel fájlok kezeléséhez)
* **QuestPDF** (PDF dokumentumok generálásához)

### NuGet csomagok telepítése
Visual Studio-ban a **Package Manager Console** megnyitása után futtasd az alábbi parancsokat:

```powershell
Install-Package ClosedXML
Install-Package QuestPDF