using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;

using QColors = QuestPDF.Helpers.Colors;
using QIContainer = QuestPDF.Infrastructure.IContainer;

namespace BerszamfejtoApp
{
    class Tanora
    {
        public DateTime Datum { get; set; }
        public string Pedagogus { get; set; } = "";
        public string Osztaly { get; set; } = "";
        public string Tantargy { get; set; } = "";
    }

    class Beallitasok
    {
        public int Oraber { get; set; }
        public string IgazgatoNeve { get; set; } = "";
    }

    class Program
    {
        static void Main(string[] args)
        {
            QuestPDF.Settings.License = LicenseType.Community;

        
            string asztalUtvonal = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
            string appMappa = AppContext.BaseDirectory; 

            string sablonExcel = Path.Combine(asztalUtvonal, "Elszámolólap_MINTA.xlsx");
            string beallitasFajl = Path.Combine(appMappa, "berszamfejto_beallitasok.txt");

            Console.WriteLine("=== PEDAGÓGUS BÉRSZÁMFEJTŐ PROGRAM ===\n"); 

            Beallitasok beallitas = BeallitasokKezelese(beallitasFajl);
            string bemenetiExcel = FajlNevBekerese(asztalUtvonal);
            string iskolaFejlec = SablonFejlecBeolvasasa(sablonExcel);

            List<Tanora> megtartottOrak = ExcelBeolvasasa(bemenetiExcel);

            if (megtartottOrak.Count == 0)
            {
                Console.WriteLine("Nem található egyetlen elszámolható (megtartott) óra sem a táblázatban!");
                Console.ReadKey();
                return;
            }

            var leggyakoribbIdoszak = megtartottOrak
                .GroupBy(o => new { o.Datum.Year, o.Datum.Month })
                .OrderByDescending(g => g.Count())
                .First().Key;

            int ev = leggyakoribbIdoszak.Year;
            int honap = leggyakoribbIdoszak.Month;

            string[] honapNevek = { "", "január", "február", "március", "április", "május", "június",
                                        "július", "augusztus", "szeptember", "október", "november", "december" };
            string[] honapRovid = { "", "JAN.", "FEBR.", "MÁRC.", "ÁPR.", "MÁJ.", "JÚN.",
                                        "JÚL.", "AUG.", "SZEPT.", "OKT.", "NOV.", "DEC." };

            string honapNev = honapNevek[honap];
            string honapRovidites = honapRovid[honap];

            List<string> pedagogusok = megtartottOrak
                .Select(o => o.Pedagogus)
                .Distinct()
                .OrderBy(nev => nev)
                .ToList();

            Console.WriteLine($"\nElszámolási időszak: {ev}. {honapNev}");
            Console.WriteLine($"Talált pedagógusok száma: {pedagogusok.Count} fő\n");

            foreach (string tanar in pedagogusok)
            {
                List<Tanora> tanarOrai = megtartottOrak
                    .Where(o => o.Pedagogus == tanar)
                    .ToList();

                string tisztaNev = tanar.Replace(" ", "_");
                string pdfFajlNev = $"Elszamololap_{tisztaNev}_{ev}_{honap:00}.pdf";
                string pdfTeljesUtvonal = Path.Combine(asztalUtvonal, pdfFajlNev);

                PdfGeneralasa(
                    pdfTeljesUtvonal,
                    iskolaFejlec,
                    tanar,
                    tanarOrai,
                    ev,
                    honapNev,
                    honapRovidites,
                    honapNevek,
                    beallitas.Oraber,
                    beallitas.IgazgatoNeve
                );

                Console.WriteLine($"[KÉSZ] {tanar} -> {pdfFajlNev}");
            }

            Console.WriteLine("\nMinden elszámolólap elkészült és az Asztalra mentve!");
            Console.WriteLine("Kilépéshez nyomj meg egy billentyűt...");
            Console.ReadKey();
        }


        static string FajlNevBekerese(string asztalUtvonal)
        {
            while (true)
            {
                Console.Write("\nAdd meg az Asztalon lévő Excel táblázat nevét (pl. Megtartott_órák_export_MINTA.xlsx): ");
                string fajlNev = Console.ReadLine()?.Trim() ?? "";

                if (string.IsNullOrEmpty(fajlNev))
                {
                    Console.WriteLine("A fájlnév nem lehet üres!");
                    continue;
                }

                if (!fajlNev.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                {
                    fajlNev += ".xlsx";
                }

                string teljesUtvonal = Path.Combine(asztalUtvonal, fajlNev);

                if (File.Exists(teljesUtvonal))
                {
                    return teljesUtvonal;
                }

                Console.WriteLine($"Nem található ilyen fájl az Asztalon: {fajlNev}. Próbáld újra!");
            }
        }

        static Beallitasok BeallitasokKezelese(string fajlUtvonal)
        {
            Beallitasok b = new Beallitasok();

            if (File.Exists(fajlUtvonal))
            {
                string[] sorok = File.ReadAllLines(fajlUtvonal);
                if (sorok.Length >= 2 && int.TryParse(sorok[0], out int mentettOraber))
                {
                    b.Oraber = mentettOraber;
                    b.IgazgatoNeve = sorok[1];

                    Console.WriteLine("Mentett beállítások betöltve:");
                    Console.WriteLine($" - Órabér: {b.Oraber:N0} Ft/óra");
                    Console.WriteLine($" - Igazgató neve: {b.IgazgatoNeve}");
                    Console.Write("\nSzeretnéd módosítani ezeket az adatokat? (i / n): ");

                    string valasz = Console.ReadLine()?.Trim().ToLower() ?? "n";
                    if (valasz != "i" && valasz != "igen")
                    {
                        return b;
                    }
                }
            }

            Console.Write("Add meg az egységes órabért (Ft/óra, pl. 5000): ");
            int oraber;
            while (!int.TryParse(Console.ReadLine(), out oraber) || oraber <= 0)
            {
                Console.Write("Hibás szám! Kérlek egész számot adj meg (pl. 5000): ");
            }
            b.Oraber = oraber;

            Console.Write("Add meg az igazgató nevét: ");
            string igazgato = Console.ReadLine()?.Trim() ?? "";
            while (string.IsNullOrEmpty(igazgato))
            {
                Console.Write("A név nem lehet üres! Add meg az igazgató nevét: ");
                igazgato = Console.ReadLine()?.Trim() ?? "";
            }
            b.IgazgatoNeve = igazgato;

            File.WriteAllLines(fajlUtvonal, new string[] { b.Oraber.ToString(), b.IgazgatoNeve });
            Console.WriteLine("Beállítások elmentve a program mappájába!");

            return b;
        }

        static string SablonFejlecBeolvasasa(string sablonUtvonal)
        {
            if (File.Exists(sablonUtvonal))
            {
                using (var wb = new XLWorkbook(sablonUtvonal))
                {
                    var ws = wb.Worksheet(1);
                    string szoveg = ws.Cell("B1").GetString();
                    if (!string.IsNullOrWhiteSpace(szoveg))
                    {
                        return szoveg;
                    }
                }
            }
            return "Szegedi SZC Vasvári Pál Gazdasági és Informatikai Technikum\n6722 Szeged, Gutenberg u. 11. | e-mail: info@vasvari.org\nTel.: 62/425-322 | OM azonosító: 203052/010";
        }

        static List<Tanora> ExcelBeolvasasa(string excelUtvonal)
        {
            List<Tanora> lista = new List<Tanora>();

            using (var workbook = new XLWorkbook(excelUtvonal))
            {
                var worksheet = workbook.Worksheet(1);
                var sorok = worksheet.RowsUsed().Skip(1);

                foreach (var sor in sorok)
                {
                    string statusz = sor.Cell(11).GetString().Trim();
                    if (statusz.ToLower().Contains("elmaradt"))
                    {
                        continue;
                    }

                    DateTime datum;
                    if (!sor.Cell(1).TryGetValue(out datum))
                    {
                        if (!DateTime.TryParse(sor.Cell(1).GetString(), out datum))
                        {
                            continue; 
                        }
                    }

                    string eredetiTanar = sor.Cell(5).GetString().Trim();
                    string helyettesitoTanar = sor.Cell(6).GetString().Trim();

                    string elszamoltTanar = !string.IsNullOrEmpty(helyettesitoTanar)
                        ? helyettesitoTanar
                        : eredetiTanar;

                    string osztaly = sor.Cell(8).GetString().Trim();
                    string tantargy = sor.Cell(9).GetString().Trim();

                    lista.Add(new Tanora
                    {
                        Datum = datum,
                        Pedagogus = elszamoltTanar,
                        Osztaly = osztaly,
                        Tantargy = tantargy
                    });
                }
            }

            return lista;
        }

        static void PdfGeneralasa(
            string kimenetiUtvonal,
            string iskolaFejlec,
            string tanarNeve,
            List<Tanora> tanarOrai,
            int ev,
            string honapNev,
            string honapRovidites,
            string[] honapNevek,
            int oraber,
            string igazgatoNeve)
        {
            var csoportositottOrak = tanarOrai
                .GroupBy(o => new { o.Osztaly, o.Tantargy })
                .OrderBy(g => g.Key.Osztaly)
                .ThenBy(g => g.Key.Tantargy)
                .ToList();

            int osszesOra = tanarOrai.Count;
            int fizetendoOsszeg = osszesOra * oraber;

            Document.Create(container =>
            {
                container.Page(page =>
                {
                    page.Size(PageSizes.A4);
                    page.Margin(1.5f, Unit.Centimetre);
                    page.DefaultTextStyle(x => x.FontFamily("Arial").FontSize(10));

                    page.Content().Column(col =>
                    {
                        col.Item().PaddingBottom(10).Text(iskolaFejlec).Bold().FontSize(10);
                        col.Item().PaddingVertical(10).AlignCenter().Text(
                            $"A {ev}. {honapNev} hónap során\na felnőttek oktatásában\nmegtartott tanítási órák kimutatása")
                            .Bold().FontSize(15);        
                        col.Item().PaddingTop(10).PaddingBottom(12).Row(row =>
                        {
                            row.AutoItem().PaddingRight(6).Text("Név:").FontSize(12);
                            row.AutoItem().Text(tanarNeve.ToUpper()).Bold().FontSize(12);
                        });

                        col.Item().Table(table =>
                        {
                            table.ColumnsDefinition(columns =>
                            {
                                columns.RelativeColumn(2.2f);
                                columns.RelativeColumn(1.6f);
                                columns.RelativeColumn(2.5f);
                                columns.RelativeColumn(1.5f);
                                columns.RelativeColumn(2.5f);
                            });

                            table.Header(header =>
                            {
                                header.Cell().RowSpan(2).Element(CellaStilus).AlignCenter().AlignMiddle().Text("Oktató neve").Bold();
                                header.Cell().RowSpan(2).Element(CellaStilus).AlignCenter().AlignMiddle().Text("Osztály\nés csoport").Bold();
                                header.Cell().RowSpan(2).Element(CellaStilus).AlignCenter().AlignMiddle().Text("Tantárgy (téma)").Bold();
                                header.Cell().Element(CellaStilus).AlignCenter().AlignMiddle().Text(honapRovidites).Bold();
                                header.Cell().RowSpan(2).Element(CellaStilus).AlignCenter().AlignMiddle().Text("Időpontja").Bold();

                                header.Cell().Element(CellaStilus).AlignCenter().AlignMiddle().Text("ellátott órák száma").Bold().FontSize(9);
                            });

                            bool elsoSor = true;
                            foreach (var csoport in csoportositottOrak)
                            {
                                if (elsoSor)
                                {
                                    table.Cell().RowSpan((uint)csoportositottOrak.Count)
                                        .Element(CellaStilus).AlignCenter().AlignMiddle()
                                        .Text(tanarNeve).Bold();
                                    elsoSor = false;
                                }

                                table.Cell().Element(CellaStilus).AlignMiddle().Text(csoport.Key.Osztaly);
                                table.Cell().Element(CellaStilus).AlignMiddle().Text(csoport.Key.Tantargy);
                                table.Cell().Element(CellaStilus).AlignCenter().AlignMiddle().Text(csoport.Count().ToString());

                                var napiBontas = csoport
                                    .GroupBy(o => o.Datum.Date)
                                    .OrderBy(g => g.Key)
                                    .Select(g => $"{g.Key:yyyy.MM.dd} {g.Count()} óra");

                                string idopontokSzoveg = string.Join("\n", napiBontas);
                                table.Cell().Element(CellaStilus).AlignCenter().AlignMiddle().Text(idopontokSzoveg).FontSize(9);
                            }

                            table.Cell().ColumnSpan(3).Element(CellaStilus).AlignCenter().AlignMiddle().Text("Összesen").Bold();
                            table.Cell().Element(CellaStilus).AlignCenter().AlignMiddle().Text(osszesOra.ToString()).Bold();
                            table.Cell().Element(CellaStilus).Text("");
                            table.Cell().ColumnSpan(3).Element(CellaStilus).AlignCenter().AlignMiddle()
                                .Text($"Kifizetendő bruttó összeg (összes óra * {oraber} Ft/óra)").Bold();
                            table.Cell().Element(CellaStilus).AlignCenter().AlignMiddle()
                                .Text($"{fizetendoOsszeg:N0} Ft").Bold();
                            table.Cell().Element(CellaStilus).Text("");
                        });

                        DateTime most = DateTime.Now;
                        col.Item().PaddingTop(25)
                            .Text($"Szeged, {most.Year}. {honapNevek[most.Month]} {most.Day}.")
                            .FontSize(10);
                        col.Item().PaddingTop(45).Row(row =>
                        {
                            row.RelativeItem();
                            row.ConstantItem(200).Column(sigCol =>
                            {
                                sigCol.Item().BorderBottom(1).BorderColor(QColors.Black).Height(15);
                                sigCol.Item().PaddingTop(4).AlignCenter().Text(igazgatoNeve).FontSize(10);
                                sigCol.Item().PaddingTop(2).AlignCenter().Text("igazgató").FontSize(10);
                            });
                        });
                    });
                });
            }).GeneratePdf(kimenetiUtvonal);
        }

        static QIContainer CellaStilus(QIContainer container)
        {
            return container
                .Border(1)
                .BorderColor(QColors.Black)
                .PaddingVertical(4)
                .PaddingHorizontal(5);
        }
    }
}