using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using Bytescout.Spreadsheet;
using Bytescout.Spreadsheet.Constants;
using System.Runtime.InteropServices;
using System.Globalization;
using System.Security.Cryptography.X509Certificates;
using System.Drawing;
using System.Net.NetworkInformation;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.StartPanel;


namespace Automated_stock_managment
{
    internal static class Program
    {

        public static int den_zastoj = 0;
        public static bool zastoj = false;
        public static int mesec = 0;
        public static int denovi_godina;
        
        // Broj na nedela vo godinata
        public static int WeekNum(DateTime time)
        {
            DayOfWeek day = CultureInfo.InvariantCulture.Calendar.GetDayOfWeek(time);

            if (day >= DayOfWeek.Monday && day <= DayOfWeek.Wednesday)
            {
                time = time.AddDays(3);
            }

            return CultureInfo.InvariantCulture.Calendar.GetWeekOfYear(time, CalendarWeekRule.FirstFourDayWeek, DayOfWeek.Monday);
        }

        /*Posledniot den od mesecot. Go sporeduvam mesecot, so for-ot zapochnuvam da prebaruvam od poslednata redica pa nagore i shtom ja najde prvata
         * vrednost shto go sodrzhi toj mesec prekinuva*/
        public static int PoslDenMesec(int mesec, int broj_denovi)
        {
            string userName = Environment.UserName;
            string fileIzlez = $@"C:\Users\{userName}\OneDrive - GFG Alliance\Desktop\Automated Stock Management\Release\Stock_management.xlsx";

            Spreadsheet izlez = new Spreadsheet();

            izlez.LoadFromFile(fileIzlez);

            Worksheet sheetIzlez = izlez.Workbook.Worksheets[0];

            int den_excel, mesec_excel;

            for (int i = 2; i < denovi_godina + 2; i++)
            {
                DateTime data = sheetIzlez.Cell(i, 2).ValueAsDateTime;

                //DateTime data;

                //DateTime.TryParse(datum, out data);

                mesec_excel = data.Month;
                den_excel = data.Day;

                if (mesec_excel == mesec && den_excel == broj_denovi)
                {
                    return i; // redot koj go sodrzhi posledniot den od mesecot
                }

            }
            return -1;
        }

        /*Prv den od mesec. Mnogu slichno so polsedniot den, no sega baram od gore nadolu*/
        public static int PrvDenMesec(int mesec)
        {
            string userName = Environment.UserName;
            string fileIzlez = $@"C:\Users\{userName}\OneDrive - GFG Alliance\Desktop\Automated Stock Management\Release\Stock_management.xlsx";
            Spreadsheet izlez = new Spreadsheet();

            izlez.LoadFromFile(fileIzlez);

            Worksheet sheetIzlez = izlez.Workbook.Worksheets[0];

            for (int i = 2; i <= denovi_godina + 1; i++)
            {
                string datum = sheetIzlez.Cell(i, 2).ValueAsString;
                DateTime data;
                DateTime.TryParse(datum, out data);
                int Mesec = data.Month;

                if (Mesec == mesec)
                {
                    return i; // brojot na red kade shto pochnuva dadeniot mesec
                }
            }
            return -1;


        }

        //Raspredelba na FH po meseci
        public static void VlezenFH(int kolichina, int prvDen, int poslDen, Worksheet sheetIzlez)
        {

            int i = prvDen;

            for (int j = prvDen; j <= poslDen; j++)
            {
                sheetIzlez.Cell(j, 3).Value = 0;
                sheetIzlez.Cell(j, 3).BottomBorderStyle = LineStyle.Thin;
                sheetIzlez.Cell(j, 3).TopBorderStyle = LineStyle.Thin;
                sheetIzlez.Cell(j, 3).LeftBorderStyle = LineStyle.Thin;
                sheetIzlez.Cell(j, 3).RightBorderStyle = LineStyle.Thin;
                
            }

            while (i <= poslDen && kolichina >= 1000) // stavam po 1000 vo sekoja vtora redica, se dodeka ne stignam do kolichinata da e < 1000
            {
                sheetIzlez.Cell(i, 3).Value = 1000;
                kolichina = kolichina - 1000;
                i = i + 2;
            }

            if (kolichina > 0)
                sheetIzlez.Cell(i, 3).Value = kolichina; // ostanata kolichina, pomala od 1000, ja dodavam vo sledniot red 


        }

        
        

        // Raspredelba na stokovi i smeni spored vleznite podatoci od formata POCINKALNA
        public static void Raspredelba_stokovi_pocinkalna(double PPG_proc, double HDG_proc, int prv_den_mesec, int posl_den_mesec, Worksheet sheetIzlez, double baza_PPG, double baza_HDG, int mesec_proverka, int pochetok_den)
        {
            int tekovenMesec = DateTime.Now.Month;

            int i = prv_den_mesec;
        sleden_mesec:
            for (; i <= posl_den_mesec; i++)
            {
            sleden_den_zastoj:
                sheetIzlez.Cell(i, 7).Value = 0; // Smeni za HDG na pochetokot se 0
                sheetIzlez.Cell(i, 8).Value = 0; // Smeni za PPG na pochetokot se 0


                int smena_HDG = 0;
                int smena_PPG = 0;

                double decimalPrecentagePPG = PPG_proc / 100; // procent od FH za toj den. Kolkava kolichina odi na PPg, kolkava na HDG
                double decimalPrecentageHDG = HDG_proc / 100;

                double dopolnitelen_PPG_stok = Convert.ToDouble(sheetIzlez.Cell(i, 3).Value) * decimalPrecentagePPG; // Spored procentot ja presemtuvam kolichinata
                double dopolnitelen_HDG_stok = Convert.ToDouble(sheetIzlez.Cell(i, 3).Value) * decimalPrecentageHDG; 

                double vred_PPG;
                double vred_HDG;

                



                double.TryParse(sheetIzlez.Cell(i - 1, 6).ValueAsString, out vred_PPG); // Kolichina od prethoden den
                double.TryParse(sheetIzlez.Cell(i - 1, 5).ValueAsString, out vred_HDG);

                double stock_PPG = vred_PPG + dopolnitelen_PPG_stok; // Gi sobiram dopolnitelnata od FH, dokolku ima za toj den, i kolichnata od prethodniot den za da ja dobijam realnata kolichina so koja se raboti toj den
                double stock_HDG = vred_HDG + dopolnitelen_HDG_stok;

                //sheetIzlez.Cell(i, 5).Value = stock_HDG; // Na pochetokot ja prepishuvam vrednosta od prethodnata redica
                //sheetIzlez.Cell(i, 6).Value = stock_PPG; // Ja prepishuvam vrednosta od prethodnata redica

                if (i == posl_den_mesec && mesec_proverka < tekovenMesec) // dokolku e posleden den od mesecot zemam podatoci od bazata (WIP Stock)
                {

                        stock_PPG = baza_PPG;
                    
                        stock_HDG = baza_HDG;

                }

                string datum = sheetIzlez.Cell(i, 2).ValueAsString;
                DateTime dateTime;
                DateTime.TryParse(datum, out dateTime);

                int red_mesec = dateTime.Month; // mesecot do koj shto e stignata programata so rabota


                if (dateTime.DayOfWeek == DayOfWeek.Saturday || dateTime.DayOfWeek == DayOfWeek.Sunday)
                {
                    if (dateTime.DayOfWeek == DayOfWeek.Saturday)
                    {
                        sheetIzlez.Cell(i, 2).FillPatternForeColor = Color.DarkOrange;
                        sheetIzlez.Cell(i, 2).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 7).FillPatternForeColor = Color.DarkOrange;
                        sheetIzlez.Cell(i, 7).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 8).FillPatternForeColor = Color.DarkOrange;
                        sheetIzlez.Cell(i, 8).FillPattern = PatternStyle.Solid;
                    }
                    else
                    {
                        sheetIzlez.Cell(i, 2).FillPatternForeColor = Color.Gray;
                        sheetIzlez.Cell(i, 2).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 7).FillPatternForeColor = Color.Gray;
                        sheetIzlez.Cell(i, 7).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 8).FillPatternForeColor = Color.Gray;
                        sheetIzlez.Cell(i, 8).FillPattern = PatternStyle.Solid;

                    }
                }


                if (i == posl_den_mesec)
                {

                    for (int x = 1; x <= 8; x++)
                    {
                        sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                        sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                    }

                }


                int tekoven_den_datum = dateTime.Day;

                if (tekoven_den_datum < pochetok_den)
                {
                    sheetIzlez.Cell(i, 5).Value = stock_HDG;
                    sheetIzlez.Cell(i, 6).Value = stock_PPG;

                    sheetIzlez.Cell(i, 7).Value = 0;
                    sheetIzlez.Cell(i, 8).Value = 0;
                }
                else
                {

                    //Prvo kje proveram dali se raboti za istiot mesec 

                    if (zastoj == false && mesec == red_mesec)
                    {
                        goto prodolzhi;
                    }
                    else if (zastoj == true && den_zastoj <= 3)
                    {
                        sheetIzlez.Cell(i, 5).Value = stock_HDG;
                        sheetIzlez.Cell(i, 6).Value = stock_PPG;

                        sheetIzlez.Cell(i, 7).Value = 0;
                        sheetIzlez.Cell(i, 8).Value = 0;

                        sheetIzlez.Cell(i, 7).FillPatternForeColor = Color.Red;
                        sheetIzlez.Cell(i, 7).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 8).FillPatternForeColor = Color.Red;
                        sheetIzlez.Cell(i, 8).FillPattern = PatternStyle.Solid;
                        den_zastoj--;

                        if (i == posl_den_mesec)
                        {
                            zastoj = false;
                            mesec = red_mesec;
                            for (int x = 1; x <= 6; x++)
                            {
                                sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                            }
                            i++;
                            continue; // ova continue e del od forot. Kje podolzhi so slednoto i. No bidejkji e kraj na mesec nema da vleze pak vo forot bidejkji i-to e pogolemo od posledniot den.
                        }

                        if (den_zastoj == 0) // sme zavrshile so tri dena zastoj
                        {
                            zastoj = false;
                            mesec = red_mesec;  // mesec = mesecot na posledniot zastoj
                        }

                        continue; // kje se vrati kaj forot i kje prodolzhi so slednoto i.
                    }

                    else if (zastoj == false && mesec != red_mesec)
                    {

                        double preth_den_proverka = stock_PPG;
                        double stock_PPG_proverka = (double)(preth_den_proverka - (3 * 160 * 1.002)); // 3 pati go namaluvam stock_PPG, no go smestuvam vo pomoshna promenliva za da ne go zagubam

                        if (stock_PPG_proverka < 500.00)
                        {
                            zastoj = true;
                            den_zastoj = 3;

                            sheetIzlez.Cell(i, 5).Value = stock_HDG;
                            sheetIzlez.Cell(i, 6).Value = stock_PPG;

                            sheetIzlez.Cell(i, 7).Value = 0;
                            sheetIzlez.Cell(i, 8).Value = 0;

                            sheetIzlez.Cell(i, 7).FillPatternForeColor = Color.Red;
                            sheetIzlez.Cell(i, 7).FillPattern = PatternStyle.Solid;

                            sheetIzlez.Cell(i, 8).FillPatternForeColor = Color.Red;
                            sheetIzlez.Cell(i, 8).FillPattern = PatternStyle.Solid;

                            den_zastoj--;

                            if (i == posl_den_mesec) // Dokolku zastojot zapochne na posledniot den od mesecot -> zastojot kje go resetiram na 0
                            {                        // bidejkji za sledniot mesec sekako treba da ima tri dena zastoj. Go zgolemuvam i i ja 
                                den_zastoj = 3;      // vrakjam programata da prodolzhi pred glavniot for. Kje vidi deka i e nadvor od opsegot i 
                                for (int x = 1; x <= 6; x++)
                                {
                                    sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                    sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                                }
                                i++;                 // kje se vrati kaj glavnata programa i kje prodolzhi so sledniot mesec.
                                zastoj = false;
                                mesec = red_mesec;
                                goto sleden_mesec;
                            }
                            i++;
                            goto sleden_den_zastoj;

                        }
                        else
                        {
                            goto prodolzhi;
                        }


                    }


                prodolzhi:
                    while ((smena_HDG != 3 || smena_PPG != 0) && (smena_HDG != 0 || smena_PPG != 3) &&
                           (smena_HDG != 2 || smena_PPG != 1) && (smena_HDG != 1 || smena_PPG != 2)) // se dodeka ne se stigne do dve smeni vo PDG ili HDG se presmetuva i namaluva stockot
                    {


                        if (stock_PPG >= stock_HDG)
                        {

                            double preth_den_PPG = stock_PPG;

                            if ((double)(preth_den_PPG - (160 * 1.002)) < 0)
                            {
                                stock_PPG = preth_den_PPG;
                                sheetIzlez.Cell(i, 8).Value = smena_PPG;
                                sheetIzlez.Cell(i, 6).Value = stock_PPG;
                                sheetIzlez.Cell(i, 5).Value = stock_HDG;
                                break;
                            }
                            else
                            {
                                stock_PPG = (double)(preth_den_PPG - (160 * 1.002));
                                smena_PPG++;
                                sheetIzlez.Cell(i, 8).Value = smena_PPG;
                                sheetIzlez.Cell(i, 6).Value = stock_PPG;
                                sheetIzlez.Cell(i, 5).Value = stock_HDG;
                            }
                        }

                        else if (stock_HDG > stock_PPG)
                        {

                            double preth_den_HDG = stock_HDG;

                            if ((double)(preth_den_HDG - (160 * 1.002)) < 0)
                            {
                                stock_HDG = preth_den_HDG;
                                sheetIzlez.Cell(i, 7).Value = smena_HDG;
                                sheetIzlez.Cell(i, 5).Value = stock_HDG;
                                sheetIzlez.Cell(i, 6).Value = stock_PPG;
                                break;
                            }

                            else
                            {
                                stock_HDG = (double)(preth_den_HDG - (160 * 1.002));
                                smena_HDG++;
                                sheetIzlez.Cell(i, 7).Value = smena_HDG;
                                sheetIzlez.Cell(i, 5).Value = stock_HDG;
                                sheetIzlez.Cell(i, 6).Value = stock_PPG;
                            }
                        }


                    }
                }

                


            }
        }

        public static void stok_smeni_dresiren(int prv_den, int posl_den, Worksheet sheetIzlez, double baza_PPG, double baza_HDG, int mesec_proverka)
        {
            int tekovenMesec = DateTime.Now.Month;
            int i = prv_den;

        sleden_mesec_dresiren:
            for (; i <= posl_den; i++)
            {
            sleden_den_dresiren:
                double stok_HDG_dresiren = Convert.ToDouble(sheetIzlez.Cell(i - 1, 10).Value);
                double stok_PPG_dresiren = Convert.ToDouble(sheetIzlez.Cell(i - 1, 11).Value);
                double preth_den_HDG_dresiren = stok_HDG_dresiren;
                double preth_den_PPG_dresiren = stok_PPG_dresiren;
                sheetIzlez.Cell(i, 12).Value = 0;
                sheetIzlez.Cell(i, 13).Value = 0;
                int smeni_HDG = Convert.ToInt32(sheetIzlez.Cell(i, 7).Value);
                int smeni_PPG = Convert.ToInt32(sheetIzlez.Cell(i, 8).Value);

                stok_HDG_dresiren = (double)(preth_den_HDG_dresiren + (smeni_HDG * 160 * 1.002 * 0.1));
                stok_PPG_dresiren = (double)(preth_den_PPG_dresiren + (smeni_PPG * 160 * 1.002));

                

                if (i == posl_den && mesec_proverka < tekovenMesec)
                {
                    
                        stok_PPG_dresiren = baza_PPG;
                    
                        stok_HDG_dresiren = baza_HDG;
                    
                }

                int vkupno_smeni_dresiren = 1;
                int smeni_HDG_dresiren = 0;
                int smeni_PPG_dresiren = 0;
                sheetIzlez.Cell(i, 10).Value = stok_HDG_dresiren;
                sheetIzlez.Cell(i, 11).Value = stok_PPG_dresiren;



                //DateTime datum = sheetIzlez.Cell(i, 2).ValueAsDateTime;

                DateTime datum_proverka;
                DateTime datum;
                string vrednost = sheetIzlez.Cell(i, 2).ValueAsString;
                if (DateTime.TryParse(vrednost, out datum_proverka))
                {
                    datum = datum_proverka;
                }
                else
                    break;
                

                if (datum.DayOfWeek == DayOfWeek.Saturday || datum.DayOfWeek == DayOfWeek.Sunday)
                {
                    if (datum.DayOfWeek == DayOfWeek.Saturday)
                    {
                        sheetIzlez.Cell(i, 2).FillPatternForeColor = Color.DarkOrange;
                        sheetIzlez.Cell(i, 2).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 12).FillPatternForeColor = Color.DarkOrange;
                        sheetIzlez.Cell(i, 12).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 13).FillPatternForeColor = Color.DarkOrange;
                        sheetIzlez.Cell(i, 13).FillPattern = PatternStyle.Solid;
                    }
                    else
                    {
                        sheetIzlez.Cell(i, 2).FillPatternForeColor = Color.Gray;
                        sheetIzlez.Cell(i, 2).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 12).FillPatternForeColor = Color.Gray;
                        sheetIzlez.Cell(i, 12).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 13).FillPatternForeColor = Color.Gray;
                        sheetIzlez.Cell(i, 13).FillPattern = PatternStyle.Solid;

                    }

                    if (i == posl_den)
                    {
                        for (int x = 10; x <= 14; x++)
                        {
                            sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                            sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                        }
                        i++;
                        goto sleden_mesec_dresiren;
                    }
                    else
                    {
                        i++;
                        goto sleden_den_dresiren;
                    }
                }


                sheetIzlez.Cell(i, 12).FillPatternForeColor = Color.LightSalmon;
                sheetIzlez.Cell(i, 12).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(i, 13).FillPatternForeColor = Color.LightSalmon;
                sheetIzlez.Cell(i, 13).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(i, 12).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(i, 12).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(i, 13).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(i, 13).AlignmentHorizontal = AlignmentHorizontal.Centered;

                

            sledna_smena:
                while (vkupno_smeni_dresiren < 3)
                {
                    double preth_den_HDG_proverka;
                    double preth_den_PPG_proverka;
                    double stok_HDG_dresiren_proverka;
                    double stok_PPG_dresiren_proverka;

                    if (stok_HDG_dresiren > stok_PPG_dresiren)
                    {
                        preth_den_HDG_proverka = stok_HDG_dresiren;
                        stok_HDG_dresiren_proverka = (double)(preth_den_HDG_proverka - (180 * 0.959));

                        if (stok_HDG_dresiren_proverka > 0)
                        {
                            smeni_HDG_dresiren++;
                            vkupno_smeni_dresiren++;
                            sheetIzlez.Cell(i, 12).Value = smeni_HDG_dresiren;
                            preth_den_HDG_dresiren = stok_HDG_dresiren;
                            stok_HDG_dresiren = (double)(preth_den_HDG_dresiren - (180 * 0.959));
                            sheetIzlez.Cell(i, 10).Value = stok_HDG_dresiren;
                            sheetIzlez.Cell(i, 11).Value = stok_PPG_dresiren;
                            if (i == posl_den)
                            {
                                for (int x = 10; x <= 14; x++)
                                {
                                    sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                    sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                                }
                            }
                            goto sledna_smena;


                        }
                        else if (stok_HDG_dresiren_proverka <= 0)
                        {
                            sheetIzlez.Cell(i, 10).Value = stok_HDG_dresiren;
                            sheetIzlez.Cell(i, 11).Value = stok_PPG_dresiren;
                            if (i != posl_den)
                            {
                                i++;
                                goto sleden_den_dresiren;
                            }
                            else if (i == posl_den)
                            {
                                for (int x = 10; x <= 14; x++)
                                {
                                    sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                    sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                                }
                                i++;
                                goto sleden_mesec_dresiren;
                            }
                        }

                    }




                    else if (stok_PPG_dresiren >= stok_HDG_dresiren)
                    {
                        preth_den_PPG_proverka = stok_PPG_dresiren;
                        stok_PPG_dresiren_proverka = (double)(preth_den_PPG_proverka - 250);

                        if (stok_PPG_dresiren_proverka > 0)
                        {
                            smeni_PPG_dresiren++;
                            vkupno_smeni_dresiren++;
                            sheetIzlez.Cell(i, 13).Value = smeni_PPG_dresiren;
                            preth_den_PPG_dresiren = stok_PPG_dresiren;
                            stok_PPG_dresiren = (double)(preth_den_PPG_dresiren - 250);
                            sheetIzlez.Cell(i, 11).Value = stok_PPG_dresiren;
                            sheetIzlez.Cell(i, 10).Value = stok_HDG_dresiren;
                            if (i == posl_den)
                            {
                                for (int x = 10; x <= 14; x++)
                                {
                                    sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                    sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                                }
                            }

                        }

                        else if (stok_PPG_dresiren_proverka <= 0)
                        {
                            sheetIzlez.Cell(i, 10).Value = stok_HDG_dresiren;
                            sheetIzlez.Cell(i, 11).Value = stok_PPG_dresiren;

                            if (i != posl_den)
                            {
                                i++;
                                goto sleden_den_dresiren;
                            }
                            else if (i == posl_den)
                            {
                                for (int x = 10; x <= 14; x++)
                                {
                                    sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                    sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                                }
                                i++;
                                goto sleden_mesec_dresiren;
                            }



                        }
                    }



                }



            }
        }

        public static void stok_smeni_ramnalka(int prv_den, int posl_den, Worksheet sheetIzlez, double baza_HDG, double baza_PPG, int mesec_proverka)
        {
            int tekovenMesec = DateTime.Now.Month;

            int i = prv_den;

        sleden_mesec_ramnalka:
            for (; i <= posl_den; i++)
            {
            sleden_den_ramnalka:
                double stok_HDG_ramnalka = Convert.ToDouble(sheetIzlez.Cell(i - 1, 15).Value);
                double stok_PPG_ramnalka = Convert.ToDouble(sheetIzlez.Cell(i - 1, 16).Value);
                double preth_den_HDG_ramnalka = stok_HDG_ramnalka;
                double preth_den_PPG_ramnalka = stok_PPG_ramnalka;
                sheetIzlez.Cell(i, 17).Value = 0;
                sheetIzlez.Cell(i, 18).Value = 0;
                int smeni_HDG_pocinkalna = Convert.ToInt32(sheetIzlez.Cell(i, 7).Value);
                int smeni_PPG_dresiren = Convert.ToInt32(sheetIzlez.Cell(i, 13).Value);

                stok_HDG_ramnalka = (double)(preth_den_HDG_ramnalka + (smeni_HDG_pocinkalna * 160 * 1.002 * 0.3));
                stok_PPG_ramnalka = (double)(preth_den_PPG_ramnalka + (smeni_PPG_dresiren * 250));

                

                if (i == posl_den && mesec_proverka < tekovenMesec)
                {
                    
                    stok_HDG_ramnalka = baza_HDG;
                    stok_PPG_ramnalka = baza_PPG;
                    
                }

                int vkupno_smeni_ramnalka = 1;
                int smeni_HDG_ramnalka = 0;
                int smeni_PPG_ramnalka = 0;
                sheetIzlez.Cell(i, 15).Value = stok_HDG_ramnalka;
                sheetIzlez.Cell(i, 16).Value = stok_PPG_ramnalka;

                sheetIzlez.Cell(i, 17).FillPatternForeColor = Color.LightSalmon;
                sheetIzlez.Cell(i, 17).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(i, 18).FillPatternForeColor = Color.LightSalmon;
                sheetIzlez.Cell(i, 18).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(i, 17).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(i, 17).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(i, 18).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(i, 18).AlignmentHorizontal = AlignmentHorizontal.Centered;

                DateTime datum_proverka;
                DateTime datum;
                string vrednost = sheetIzlez.Cell(i, 2).ValueAsString;
                if (DateTime.TryParse(vrednost, out datum_proverka))
                {
                    datum = datum_proverka;
                }
                else
                    break;

                if (datum.DayOfWeek == DayOfWeek.Saturday || datum.DayOfWeek == DayOfWeek.Sunday)
                {
                    if (datum.DayOfWeek == DayOfWeek.Saturday)
                    {
                        sheetIzlez.Cell(i, 2).FillPatternForeColor = Color.DarkOrange;
                        sheetIzlez.Cell(i, 2).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 17).FillPatternForeColor = Color.DarkOrange;
                        sheetIzlez.Cell(i, 17).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 18).FillPatternForeColor = Color.DarkOrange;
                        sheetIzlez.Cell(i, 18).FillPattern = PatternStyle.Solid;
                    }
                    else
                    {
                        sheetIzlez.Cell(i, 2).FillPatternForeColor = Color.Gray;
                        sheetIzlez.Cell(i, 2).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 17).FillPatternForeColor = Color.Gray;
                        sheetIzlez.Cell(i, 17).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 18).FillPatternForeColor = Color.Gray;
                        sheetIzlez.Cell(i, 18).FillPattern = PatternStyle.Solid;

                    }

                    if (i == posl_den)
                    {
                        for (int x = 15; x <= 19; x++)
                        {
                            sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                            sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                        }
                        i++;
                        goto sleden_mesec_ramnalka;
                    }
                    else
                    {
                        i++;
                        goto sleden_den_ramnalka;
                    }
                }

                




            sledna_smena:
                while (vkupno_smeni_ramnalka < 4)
                {
                    double preth_den_HDG_proverka;
                    double preth_den_PPG_proverka;
                    double stok_HDG_ramnalka_proverka;
                    double stok_PPG_ramnalka_proverka;

                    if (stok_HDG_ramnalka > stok_PPG_ramnalka)
                    {
                        preth_den_HDG_proverka = stok_HDG_ramnalka;
                        stok_HDG_ramnalka_proverka = (double)(preth_den_HDG_proverka - (155 * 0.98));

                        if (stok_HDG_ramnalka_proverka > 0)
                        {
                            smeni_HDG_ramnalka++;
                            vkupno_smeni_ramnalka++;
                            sheetIzlez.Cell(i, 17).Value = smeni_HDG_ramnalka;
                            preth_den_HDG_ramnalka = stok_HDG_ramnalka;
                            stok_HDG_ramnalka = (double)(preth_den_HDG_ramnalka - (155 * 0.98));
                            sheetIzlez.Cell(i, 15).Value = stok_HDG_ramnalka;
                            sheetIzlez.Cell(i, 16).Value = stok_PPG_ramnalka;
                            if (i == posl_den)
                            {
                                for (int x = 15; x <= 19; x++)
                                {
                                    sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                    sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                                }
                            }
                            goto sledna_smena;


                        }
                        else if (stok_HDG_ramnalka_proverka <= 0)
                        {
                            sheetIzlez.Cell(i, 15).Value = stok_HDG_ramnalka;
                            sheetIzlez.Cell(i, 16).Value = stok_PPG_ramnalka;
                            if (i != posl_den)
                            {
                                i++;
                                goto sleden_den_ramnalka;
                            }
                            else if (i == posl_den)
                            {
                                for (int x = 15; x <= 19; x++)
                                {
                                    sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                    sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                                }
                                i++;
                                goto sleden_mesec_ramnalka;
                            }
                        }

                    }



                    else if (stok_PPG_ramnalka >= stok_HDG_ramnalka)
                    {
                        preth_den_PPG_proverka = stok_PPG_ramnalka;
                        stok_PPG_ramnalka_proverka = (double)(preth_den_PPG_proverka - (155 * 0.985));

                        if (stok_PPG_ramnalka_proverka > 0)
                        {
                            smeni_PPG_ramnalka++;
                            vkupno_smeni_ramnalka++;
                            sheetIzlez.Cell(i, 18).Value = smeni_PPG_ramnalka;
                            preth_den_PPG_ramnalka = stok_PPG_ramnalka;
                            stok_PPG_ramnalka = (double)(preth_den_PPG_ramnalka - (155 * 0.985));
                            sheetIzlez.Cell(i, 16).Value = stok_PPG_ramnalka;
                            sheetIzlez.Cell(i, 15).Value = stok_HDG_ramnalka;
                            if (i == posl_den)
                            {
                                for (int x = 15; x <= 19; x++)
                                {
                                    sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                    sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                                }
                            }
                            goto sledna_smena;


                        }

                        else if (stok_PPG_ramnalka_proverka <= 0)
                        {
                            sheetIzlez.Cell(i, 15).Value = stok_HDG_ramnalka;
                            sheetIzlez.Cell(i, 16).Value = stok_PPG_ramnalka;

                            if (i != posl_den)
                            {
                                i++;
                                goto sleden_den_ramnalka;
                            }
                            else if (i == posl_den)
                            {
                                for (int x = 15; x <= 19; x++)
                                {
                                    sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                    sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                                }
                                i++;
                                goto sleden_mesec_ramnalka;
                            }



                        }
                    }



                }



            }
        }

        public static void stok_smeni_plastika(int prv_den, int posl_den, Worksheet sheetIzlez, double baza_PPG, int mesec_proverka)
        {
            int tekovenMesec = DateTime.Now.Month;

            int i = prv_den;

            for (; i <= denovi_godina + 1; i++)
            {
            sleden_den_plastika:
                double stok_plastika_preth_den = sheetIzlez.Cell(i - 1, 20).ValueAsDouble;
                double stok_plastika = (double)(stok_plastika_preth_den + (sheetIzlez.Cell(i, 18).ValueAsInteger * 155 * 0.985));

                if (i == posl_den && mesec_proverka < tekovenMesec)
                {
                   
                   stok_plastika = baza_PPG;
                    
                }

                sheetIzlez.Cell(i, 20).Value = stok_plastika;
                int smeni_plastika = 0;
                int vk_smeni_plastika = 1;
                double stok_plast_pred_plastika;
                double preth_vred_plastika;

                sheetIzlez.Cell(i, 22).Value = smeni_plastika;


                sheetIzlez.Cell(i, 22).FillPatternForeColor = Color.LightSalmon;
                sheetIzlez.Cell(i, 22).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(i, 22).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(i, 22).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(i, 22).Font = new Font("Calibri", 12, FontStyle.Bold);

                



                DateTime datum_proverka;
                DateTime datum_plastika;
                string vrednost = sheetIzlez.Cell(i, 2).ValueAsString;
                if (DateTime.TryParse(vrednost, out datum_proverka))
                {
                    datum_plastika = datum_proverka;
                }
                else
                    break;

                if (datum_plastika.Day == 15)
                {
                    stok_plast_pred_plastika = (double)(stok_plastika + sheetIzlez.Cell(i, 11).ValueAsDouble + sheetIzlez.Cell(i, 16).ValueAsDouble);
                    sheetIzlez.Cell(i, 21).Value = stok_plast_pred_plastika;
                    
                    sheetIzlez.Cell(i, 22).FillPatternForeColor = Color.Red;
                    sheetIzlez.Cell(i, 22).FillPattern = PatternStyle.Solid;
                    sheetIzlez.Cell(i, 22).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    sheetIzlez.Cell(i, 22).AlignmentVertical = AlignmentVertical.Centered;
                    sheetIzlez.Cell(i, 22).Font = new Font("Calibri", 12);

                    i++;
                    goto sleden_den_plastika;
                }

                if (datum_plastika.DayOfWeek == DayOfWeek.Saturday || datum_plastika.DayOfWeek == DayOfWeek.Sunday)
                {
                    if (datum_plastika.DayOfWeek == DayOfWeek.Saturday)
                    {

                        sheetIzlez.Cell(i, 22).FillPatternForeColor = Color.DarkOrange;
                        sheetIzlez.Cell(i, 22).FillPattern = PatternStyle.Solid;

                    }
                    else
                    {
                        sheetIzlez.Cell(i, 22).FillPatternForeColor = Color.Gray;
                        sheetIzlez.Cell(i, 22).FillPattern = PatternStyle.Solid;

                    }

                }

                if (i == posl_den)
                {
                    for (int x = 20; x <= 23; x++)
                    {
                        sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                        sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                    }


                }



                while (vk_smeni_plastika < 4)
                {
                    if (stok_plastika - (71 * 0.99) < 250)
                    {
                        goto stok_plast_pred_plastika;
                    }
                    else
                    {
                        preth_vred_plastika = stok_plastika;
                        stok_plastika = (double)(preth_vred_plastika - (71 * 0.99));
                        smeni_plastika++;
                        vk_smeni_plastika++;
                    }
                    
                }

                stok_plast_pred_plastika:

                sheetIzlez.Cell(i, 22).Value = smeni_plastika;
                sheetIzlez.Cell(i, 20).Value = stok_plastika;

                stok_plast_pred_plastika = (double)(stok_plastika + sheetIzlez.Cell(i, 11).ValueAsDouble + sheetIzlez.Cell(i, 16).ValueAsDouble);
                sheetIzlez.Cell(i, 21).Value = stok_plast_pred_plastika;


            }
        }

        public static void stok_smeni_nozica(int prv_den, int posl_den, Worksheet sheetIzlez, double baza_HDG, double baza_PPG, int mesec_proverka)
        {
            int tekovenMesec = DateTime.Now.Month;

            int i = prv_den;

        sleden_mesec_nozica:
            for (; i <= posl_den; i++)
            {
            sleden_den_nozica:
                double stok_HDG_nozica = Convert.ToDouble(sheetIzlez.Cell(i - 1, 24).Value);
                double stok_PPG_nozica = Convert.ToDouble(sheetIzlez.Cell(i - 1, 25).Value);
                double preth_den_HDG_nozica = stok_HDG_nozica;
                double preth_den_PPG_nozica = stok_PPG_nozica;
                sheetIzlez.Cell(i, 26).Value = 0;
                sheetIzlez.Cell(i, 27).Value = 0;


                stok_HDG_nozica = (double)(preth_den_HDG_nozica + sheetIzlez.Cell(i, 7).ValueAsInteger * 160 * 1.002 * 0.6 + sheetIzlez.Cell(i, 12).ValueAsInteger * 180 * 0.959 + sheetIzlez.Cell(i, 17).ValueAsInteger * 155 * 0.98);

                stok_PPG_nozica = (double)(preth_den_PPG_nozica + sheetIzlez.Cell(i, 23).ValueAsDouble);

                

                if (i == posl_den && mesec_proverka < tekovenMesec)
                {
                    
                    stok_HDG_nozica = baza_HDG;
                    stok_PPG_nozica = baza_PPG;
                    
                }

                int vkupno_smeni_nozica = 1;
                int smeni_HDG_nozica = 0;
                int smeni_PPG_nozica = 0;
                sheetIzlez.Cell(i, 24).Value = stok_HDG_nozica;
                sheetIzlez.Cell(i, 25).Value = stok_PPG_nozica;

                sheetIzlez.Cell(i, 26).FillPatternForeColor = Color.LightSalmon;
                sheetIzlez.Cell(i, 26).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(i, 27).FillPatternForeColor = Color.LightSalmon;
                sheetIzlez.Cell(i, 27).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(i, 26).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(i, 26).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(i, 27).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(i, 27).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(i, 27).Font = new Font("Calibri", 12);
                sheetIzlez.Cell(i, 26).Font = new Font("Calibri", 12);
                sheetIzlez.Cell(i, 28).Font = new Font("Calibri", 12);
                sheetIzlez.Cell(i, 25).Font = new Font("Calibri", 12);
                sheetIzlez.Cell(i, 24).Font = new Font("Calibri", 12);


                DateTime datum_proverka;
                DateTime datum;
                string vrednost = sheetIzlez.Cell(i, 2).ValueAsString;
                if (DateTime.TryParse(vrednost, out datum_proverka))
                {
                    datum = datum_proverka;
                }
                else
                    break;

                if (datum.DayOfWeek == DayOfWeek.Saturday || datum.DayOfWeek == DayOfWeek.Sunday)
                {
                    if (datum.DayOfWeek == DayOfWeek.Saturday)
                    {
                        sheetIzlez.Cell(i, 2).FillPatternForeColor = Color.DarkOrange;
                        sheetIzlez.Cell(i, 2).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 26).FillPatternForeColor = Color.DarkOrange;
                        sheetIzlez.Cell(i, 26).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 27).FillPatternForeColor = Color.DarkOrange;
                        sheetIzlez.Cell(i, 27).FillPattern = PatternStyle.Solid;
                    }
                    else
                    {
                        sheetIzlez.Cell(i, 2).FillPatternForeColor = Color.Gray;
                        sheetIzlez.Cell(i, 2).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 26).FillPatternForeColor = Color.Gray;
                        sheetIzlez.Cell(i, 26).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 27).FillPatternForeColor = Color.Gray;
                        sheetIzlez.Cell(i, 27).FillPattern = PatternStyle.Solid;

                    }

                    if (i == posl_den)
                    {
                        
                        for (int x = 24; x <= 28; x++)
                        {
                            sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                            sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                        }
                        i++;
                        goto sleden_mesec_nozica;
                    }
                    else
                    {
                        i++;
                        goto sleden_den_nozica;
                    }
                }

                


            sledna_smena:
                while (vkupno_smeni_nozica < 4)
                {
                    double preth_den_HDG_proverka;
                    double preth_den_PPG_proverka;
                    double stok_HDG_nozica_proverka;
                    double stok_PPG_nozica_proverka;

                    if (stok_HDG_nozica > stok_PPG_nozica)
                    {
                        preth_den_HDG_proverka = stok_HDG_nozica;
                        stok_HDG_nozica_proverka = (double)(preth_den_HDG_proverka - 310);

                        if (stok_HDG_nozica_proverka > 0)
                        {
                            smeni_HDG_nozica++;
                            vkupno_smeni_nozica++;
                            sheetIzlez.Cell(i, 26).Value = smeni_HDG_nozica;
                            preth_den_HDG_nozica = stok_HDG_nozica;
                            stok_HDG_nozica = (double)(preth_den_HDG_nozica - 310);
                            sheetIzlez.Cell(i, 24).Value = stok_HDG_nozica;
                            sheetIzlez.Cell(i, 25).Value = stok_PPG_nozica;
                            if ( i == posl_den)
                            {
                                for (int x = 24; x <= 28; x++)
                                {
                                    sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                    sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                                }
                            }
                            goto sledna_smena;


                        }
                        else if (stok_HDG_nozica_proverka <= 0)
                        {
                            sheetIzlez.Cell(i, 24).Value = stok_HDG_nozica;
                            sheetIzlez.Cell(i, 25).Value = stok_PPG_nozica;
                            if (i != posl_den)
                            {
                                i++;
                                goto sleden_den_nozica;
                            }
                            else if (i == posl_den)
                            {
                                for (int x = 24; x <= 28; x++)
                                {
                                    sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                    sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                                }
                                i++;
                                goto sleden_mesec_nozica;
                            }
                        }

                    }



                    else if (stok_PPG_nozica >= stok_HDG_nozica)
                    {
                        preth_den_PPG_proverka = stok_PPG_nozica;
                        stok_PPG_nozica_proverka = (double)(preth_den_PPG_proverka - 310);

                        if (stok_PPG_nozica_proverka > 0)
                        {
                            smeni_PPG_nozica++;
                            vkupno_smeni_nozica++;
                            sheetIzlez.Cell(i, 27).Value = smeni_PPG_nozica;
                            preth_den_PPG_nozica = stok_PPG_nozica;
                            stok_PPG_nozica = (double)(preth_den_PPG_nozica - 310);
                            sheetIzlez.Cell(i, 24).Value = stok_HDG_nozica;
                            sheetIzlez.Cell(i, 25).Value = stok_PPG_nozica;

                            if (i == posl_den)
                            {
                                for (int x = 24; x <= 28; x++)
                                {
                                    sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                    sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                                }
                            }
                        }

                        else if (stok_PPG_nozica_proverka <= 0)
                        {
                            sheetIzlez.Cell(i, 24).Value = stok_HDG_nozica;
                            sheetIzlez.Cell(i, 25).Value = stok_PPG_nozica;

                            if (i != posl_den)
                            {
                                i++;
                                goto sleden_den_nozica;
                            }
                            else if (i == posl_den)
                            {
                                for (int x = 24; x <= 28; x++)
                                {
                                    sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                    sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                                }
                                i++;
                                goto sleden_mesec_nozica;
                            }



                        }
                    }



                }



            }
        }

        public static void stok_smeni_otprema(int prv_den, int posl_den, Worksheet sheetIzlez)
        {
            int i = prv_den;

        sleden_mesec_otprema:
            for (; i <= posl_den; i++)
            {
            sleden_den_otprema:
                double stok_HDG_otprema = Convert.ToDouble(sheetIzlez.Cell(i - 1, 29).Value);
                double stok_PPG_otprema = Convert.ToDouble(sheetIzlez.Cell(i - 1, 30).Value);
                double preth_den_HDG_otprema = stok_HDG_otprema;
                double preth_den_PPG_otprema = stok_PPG_otprema;
                sheetIzlez.Cell(i, 31).Value = 0;
                sheetIzlez.Cell(i, 32).Value = 0;


                stok_HDG_otprema = (double)(preth_den_HDG_otprema + sheetIzlez.Cell(i, 26).ValueAsInteger * 310);

                stok_PPG_otprema = (double)(preth_den_PPG_otprema + sheetIzlez.Cell(i, 27).ValueAsInteger * 310);

                

                int vkupno_smeni_otprema = 1;
                int smeni_HDG_otprema = 0;
                int smeni_PPG_otprema = 0;
                sheetIzlez.Cell(i, 29).Value = stok_HDG_otprema;
                sheetIzlez.Cell(i, 30).Value = stok_PPG_otprema;

                sheetIzlez.Cell(i, 31).FillPatternForeColor = Color.LightSalmon;
                sheetIzlez.Cell(i, 31).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(i, 32).FillPatternForeColor = Color.LightSalmon;
                sheetIzlez.Cell(i, 32).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(i, 31).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(i, 31).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(i, 32).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(i, 32).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(i, 31).Font = new Font("Calibri", 12);
                sheetIzlez.Cell(i, 32).Font = new Font("Calibri", 12);
                sheetIzlez.Cell(i, 30).Font = new Font("Calibri", 12);
                sheetIzlez.Cell(i, 29).Font = new Font("Calibri", 12);



                DateTime datum_proverka;
                DateTime datum;
                string vrednost = sheetIzlez.Cell(i, 2).ValueAsString;
                if (DateTime.TryParse(vrednost, out datum_proverka))
                {
                    datum = datum_proverka;
                }
                else
                    break;

                if (datum.DayOfWeek == DayOfWeek.Saturday || datum.DayOfWeek == DayOfWeek.Sunday)
                {
                    if (datum.DayOfWeek == DayOfWeek.Saturday)
                    {
                        sheetIzlez.Cell(i, 2).FillPatternForeColor = Color.DarkOrange;
                        sheetIzlez.Cell(i, 2).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 31).FillPatternForeColor = Color.DarkOrange;
                        sheetIzlez.Cell(i, 31).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 32).FillPatternForeColor = Color.DarkOrange;
                        sheetIzlez.Cell(i, 32).FillPattern = PatternStyle.Solid;
                    }
                    else
                    {
                        sheetIzlez.Cell(i, 2).FillPatternForeColor = Color.Gray;
                        sheetIzlez.Cell(i, 2).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 31).FillPatternForeColor = Color.Gray;
                        sheetIzlez.Cell(i, 31).FillPattern = PatternStyle.Solid;

                        sheetIzlez.Cell(i, 32).FillPatternForeColor = Color.Gray;
                        sheetIzlez.Cell(i, 32).FillPattern = PatternStyle.Solid;

                    }

                    if (i == posl_den)
                    {
                        
                        for (int x = 29; x <= 33; x++)
                        {
                            sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                            sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                        }

                        sheetIzlez.Cell(0, 29).LeftBorderStyle = LineStyle.Thin;
                        sheetIzlez.Cell(0, 33).LeftBorderStyle = LineStyle.Thin;
                        i++;
                        goto sleden_mesec_otprema;
                    }
                    else
                    {
                        i++;
                        goto sleden_den_otprema;
                    }
                }

               



            sledna_smena:
                while (vkupno_smeni_otprema < 4)
                {
                    double preth_den_HDG_proverka;
                    double preth_den_PPG_proverka;
                    double stok_HDG_otprema_proverka;
                    double stok_PPG_otprema_proverka;

                    if ((stok_HDG_otprema - 1500) > (stok_PPG_otprema - 2500))
                    {
                        preth_den_HDG_proverka = stok_HDG_otprema;
                        stok_HDG_otprema_proverka = (double)(preth_den_HDG_proverka - 310);

                        if (stok_HDG_otprema_proverka >= 1500)
                        {
                            smeni_HDG_otprema++;
                            vkupno_smeni_otprema++;
                            sheetIzlez.Cell(i, 31).Value = smeni_HDG_otprema;
                            preth_den_HDG_otprema = stok_HDG_otprema;
                            stok_HDG_otprema = (double)(preth_den_HDG_otprema - 310);
                            sheetIzlez.Cell(i, 29).Value = stok_HDG_otprema;
                            if (i == posl_den)
                            {
                                for (int x = 29; x <= 33; x++)
                                {
                                    sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                    sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                                }
                            }
                            goto sledna_smena;


                        }
                        else if (stok_HDG_otprema_proverka <= 1500)
                        {
                            sheetIzlez.Cell(i, 29).Value = stok_HDG_otprema;

                            if (i == posl_den)
                            {
                                for (int x = 29; x <= 33; x++)
                                {
                                    sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                    sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                                }

                                sheetIzlez.Cell(0, 29).LeftBorderStyle = LineStyle.Thin;
                                sheetIzlez.Cell(0, 33).LeftBorderStyle = LineStyle.Thin;
                                i++;
                                goto sleden_mesec_otprema;
                            }
                            else
                            {
                                i++;
                                goto sleden_den_otprema;
                            }
                        }

                    }



                    else if ((stok_PPG_otprema - 2500) >= (stok_HDG_otprema - 1500))
                    {
                        preth_den_PPG_proverka = stok_PPG_otprema;
                        stok_PPG_otprema_proverka = (double)(preth_den_PPG_proverka - 310);

                        if (stok_PPG_otprema_proverka >= 2500)
                        {
                            smeni_PPG_otprema++;
                            vkupno_smeni_otprema++;
                            sheetIzlez.Cell(i, 32).Value = smeni_PPG_otprema;
                            preth_den_PPG_otprema = stok_PPG_otprema;
                            stok_PPG_otprema = (double)(preth_den_PPG_otprema - 310);

                            sheetIzlez.Cell(i, 30).Value = stok_PPG_otprema;
                            if (i == posl_den)
                            {
                                for (int x = 29; x <= 33; x++)
                                {
                                    sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                    sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                                }
                            }

                        }

                        else if (stok_PPG_otprema_proverka <= 2500)
                        {

                            sheetIzlez.Cell(i, 30).Value = stok_PPG_otprema;
                            if (i == posl_den)
                            {
                                for (int x = 29; x <= 33; x++)
                                {
                                    sheetIzlez.Cell(i, x).FillPatternForeColor = Color.LightSkyBlue;
                                    sheetIzlez.Cell(i, x).FillPattern = PatternStyle.Solid;
                                }

                                sheetIzlez.Cell(0, 29).LeftBorderStyle = LineStyle.Thin;
                                sheetIzlez.Cell(0, 33).LeftBorderStyle = LineStyle.Thin;
                                i++;
                                goto sleden_mesec_otprema;
                            }
                            else
                            {
                                i++;
                                goto sleden_den_otprema;
                            }



                        }
                    }



                }



            }
        }

        /// <summary> 
        /// The main entry point for the application.
        /// </summary>
        [STAThread]
        static void Main()
        {

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new PPG_nov());

            //// Vlezen FH

            string Januari = PPG_nov.Januari; 
            string Fevruari = PPG_nov.Fevruari;
            string Mart = PPG_nov.Mart;
            string April = PPG_nov.April;
            string Maj = PPG_nov.Maj;
            string Juni = PPG_nov.Juni;
            string Juli = PPG_nov.Juli;
            string Avgust = PPG_nov.Avgust;
            string Septemvri = PPG_nov.Septemvri;
            string Oktomvri = PPG_nov.Oktomvri;
            string Noemvri = PPG_nov.Noemvri;
            string Dekemvri = PPG_nov.Dekemvri;

            ////

            double PPG_januari_proc = PPG_nov.PPG_januari_proc;
            double HDG_januari_proc = PPG_nov.HDG_januari_proc;
            double PPG_fevruari_proc = PPG_nov.PPG_fevruari_proc;
            double HDG_fevruari_proc = PPG_nov.HDG_fevruari_proc;
            double PPG_mart_proc = PPG_nov.PPG_mart_proc;
            double HDG_mart_proc = PPG_nov.HDG_mart_proc;
            double PPG_april_proc = PPG_nov.PPG_april_proc;
            double HDG_april_proc = PPG_nov.HDG_april_proc;
            double PPG_maj_proc = PPG_nov.PPG_maj_proc;
            double HDG_maj_proc = PPG_nov.HDG_maj_proc;
            double PPG_juni_proc = PPG_nov.PPG_juni_proc;
            double HDG_juni_proc = PPG_nov.HDG_juni_proc;
            double PPG_juli_proc = PPG_nov.PPG_juli_proc;
            double HDG_juli_proc = PPG_nov.HDG_juli_proc;
            double PPG_avgust_proc = PPG_nov.PPG_avgust_proc;
            double HDG_avgust_proc = PPG_nov.HDG_avgust_proc;
            double PPG_septemvri_proc = PPG_nov.PPG_septemvri_proc;
            double HDG_septemvri_proc = PPG_nov.HDG_septemvri_proc;
            double PPG_oktomvri_proc = PPG_nov.PPG_oktomvri_proc;
            double HDG_oktomvri_proc = PPG_nov.HDG_oktomvri_proc;
            double PPG_noemvri_proc = PPG_nov.PPG_noemvri_proc;
            double HDG_noemvri_proc = PPG_nov.HDG_noemvri_proc;
            double PPG_dekemvri_proc = PPG_nov.PPG_dekemvri_proc;
            double HDG_dekemvri_proc = PPG_nov.HDG_dekemvri_proc;


            int Den_jan = PPG_nov.pochetok_jan;
            int Den_fev = PPG_nov.pochetok_fev;
            int Den_mart = PPG_nov.pochetok_mart;
            int Den_april = PPG_nov.pochetok_april;
            int Den_maj = PPG_nov.pochetok_maj;
            int Den_juni = PPG_nov.pochetok_juni;
            int Den_juli = PPG_nov.pochetok_juli;
            int Den_avg = PPG_nov.pochetok_avg;
            int Den_sept = PPG_nov.pochetok_sep;
            int Den_okt = PPG_nov.pochetok_okt;
            int Den_noem = PPG_nov.pochetok_noem;
            int Den_dek = PPG_nov.pochetok_dek;

            //Vadenje podatoci od Wip Flow i zapishuvanje vo baza
            string WipStock = "\\\\10.18.0.180\\Excel2\\reports\\WIP Stock.xlsx";

            Spreadsheet document1 = new Spreadsheet();

            document1.LoadFromFile(WipStock);

            Worksheet worksheet2 = document1.Workbook.Worksheets[0];

            double mesecenPocinkalnaZaHDG = 0;
            double mesecenPocinkalnaZaPPG = 0;

            double mesecenDresirenZaHDG = 0;
            double mesecenDresirenZaPPG = 0;

            double mesecenRamnalkaZaHDG = 0;
            double mesecenRamnalkaZaPPG = 0;

            double mesecenNozhicaZaHDG = 0;
            double mesecenNozhicaZaPPG = 0;

            double mesecenPlastikaZaPPG = 0;

            if (DateTime.Today.Day == 1)
            {

                //Pocinkalna
                double.TryParse(Convert.ToString(worksheet2.Cell(15, 4).Value), out double q1);
                double.TryParse(Convert.ToString(worksheet2.Cell(15, 8).Value), out double p1);
                
                mesecenPocinkalnaZaHDG = p1 + q1;

                double.TryParse(Convert.ToString(worksheet2.Cell(25, 4).Value), out double q2);
                double.TryParse(Convert.ToString(worksheet2.Cell(25, 8).Value), out double p2);
                mesecenPocinkalnaZaPPG = p2 + q2;

                //Dresiren
                double.TryParse(Convert.ToString(worksheet2.Cell(15, 10).Value), out q1);
                
                mesecenDresirenZaHDG = q1;

                double.TryParse(Convert.ToString(worksheet2.Cell(25, 10).Value), out q2);
                double.TryParse(Convert.ToString(worksheet2.Cell(25, 23).Value), out p2);
                double.TryParse(Convert.ToString(worksheet2.Cell(25, 31).Value), out double o2);
                mesecenDresirenZaPPG = o2 + p2 + q2;

                //Ramnalka
                double.TryParse(Convert.ToString(worksheet2.Cell(15, 19).Value), out q1);
                mesecenRamnalkaZaHDG = q1;

                double.TryParse(Convert.ToString(worksheet2.Cell(25, 11).Value), out q2);
                double.TryParse(Convert.ToString(worksheet2.Cell(25, 19).Value), out p2);
                mesecenRamnalkaZaPPG = p2 + q2;

                // Nozhica
                for (int c = 16; c <= 24; c++)
                {
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 4).Value), out q1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 8).Value), out p1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 10).Value), out double o1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 11).Value), out double s1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 12).Value), out double t1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 14).Value), out double m1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 17).Value), out double v1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 19).Value), out double w1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 22).Value), out double z1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 26).Value), out double x1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 27).Value), out double n1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 29).Value), out double y1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 31).Value), out double a1);
                    mesecenNozhicaZaHDG += o1 + p1 + q1 + s1 + t1 + m1 + v1 + w1 + z1 + x1 + n1 + y1 + a1;

                }
                
                double.TryParse(Convert.ToString(worksheet2.Cell(15, 11).Value), out double c1);
                double.TryParse(Convert.ToString(worksheet2.Cell(15, 12).Value), out double d1);
                double.TryParse(Convert.ToString(worksheet2.Cell(15, 14).Value), out double e1);
                double.TryParse(Convert.ToString(worksheet2.Cell(15, 17).Value), out double f1);
                double.TryParse(Convert.ToString(worksheet2.Cell(15, 22).Value), out double g1);
                double.TryParse(Convert.ToString(worksheet2.Cell(15, 23).Value), out double h1);
                double.TryParse(Convert.ToString(worksheet2.Cell(15, 27).Value), out double i1);
                double.TryParse(Convert.ToString(worksheet2.Cell(15, 29).Value), out double j1);
                double.TryParse(Convert.ToString(worksheet2.Cell(15, 31).Value), out double k1);
                mesecenNozhicaZaHDG += c1 + d1 + e1 + f1 + g1 + h1 + i1 + j1 + k1;

                double.TryParse(Convert.ToString(worksheet2.Cell(38, 11).Value), out c1);
                double.TryParse(Convert.ToString(worksheet2.Cell(38, 12).Value), out d1);
                double.TryParse(Convert.ToString(worksheet2.Cell(38, 14).Value), out e1);
                double.TryParse(Convert.ToString(worksheet2.Cell(38, 17).Value), out f1);
                double.TryParse(Convert.ToString(worksheet2.Cell(38, 22).Value), out g1);
                double.TryParse(Convert.ToString(worksheet2.Cell(38, 23).Value), out h1);
                double.TryParse(Convert.ToString(worksheet2.Cell(38, 27).Value), out i1);
                double.TryParse(Convert.ToString(worksheet2.Cell(38, 29).Value), out j1);
                double.TryParse(Convert.ToString(worksheet2.Cell(38, 31).Value), out k1);
                double.TryParse(Convert.ToString(worksheet2.Cell(38, 1).Value), out double r2);
                double.TryParse(Convert.ToString(worksheet2.Cell(38, 4).Value), out double t2);
                double.TryParse(Convert.ToString(worksheet2.Cell(38, 8).Value), out double m2);
                double.TryParse(Convert.ToString(worksheet2.Cell(38, 9).Value), out double v2);
                double.TryParse(Convert.ToString(worksheet2.Cell(38, 10).Value), out double z2);
                double.TryParse(Convert.ToString(worksheet2.Cell(38, 19).Value), out double x2);
                double.TryParse(Convert.ToString(worksheet2.Cell(38, 26).Value), out double n2);
                mesecenNozhicaZaHDG += c1 + d1 + e1 + f1 + g1 + h1 + i1 + j1 + k1 + r2 + t2 + m2 + v2 + z2 + x2 + n2;


                for (int c = 26; c <= 34; c++)
                {
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 4).Value), out q1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 8).Value), out p1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 10).Value), out double o1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 11).Value), out double s1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 12).Value), out double t1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 14).Value), out double m1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 17).Value), out double v1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 19).Value), out double w1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 22).Value), out double z1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 26).Value), out double x1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 27).Value), out double n1);
                    double.TryParse(Convert.ToString(worksheet2.Cell(c, 29).Value), out double y1);
                   
                    mesecenNozhicaZaPPG += o1 + p1 + q1 + s1 + t1 + m1 + v1 + w1 + z1 + x1 + n1 + y1;

                }

                
                double.TryParse(Convert.ToString(worksheet2.Cell(25, 12).Value), out d1);
                double.TryParse(Convert.ToString(worksheet2.Cell(25, 14).Value), out e1);
                double.TryParse(Convert.ToString(worksheet2.Cell(25, 17).Value), out f1);
                double.TryParse(Convert.ToString(worksheet2.Cell(25, 27).Value), out i1);
                double.TryParse(Convert.ToString(worksheet2.Cell(25, 29).Value), out j1);
                mesecenNozhicaZaPPG += d1 + e1 + f1 + i1 + j1;

                double.TryParse(Convert.ToString(worksheet2.Cell(39, 11).Value), out c1);
                double.TryParse(Convert.ToString(worksheet2.Cell(39, 12).Value), out d1);
                double.TryParse(Convert.ToString(worksheet2.Cell(39, 14).Value), out e1);
                double.TryParse(Convert.ToString(worksheet2.Cell(39, 17).Value), out f1);
                double.TryParse(Convert.ToString(worksheet2.Cell(39, 22).Value), out g1);
                double.TryParse(Convert.ToString(worksheet2.Cell(39, 23).Value), out h1);
                double.TryParse(Convert.ToString(worksheet2.Cell(39, 27).Value), out i1);
                double.TryParse(Convert.ToString(worksheet2.Cell(39, 29).Value), out j1);
                double.TryParse(Convert.ToString(worksheet2.Cell(39, 31).Value), out k1);
                double.TryParse(Convert.ToString(worksheet2.Cell(39, 1).Value), out r2);
                double.TryParse(Convert.ToString(worksheet2.Cell(39, 4).Value), out t2);
                double.TryParse(Convert.ToString(worksheet2.Cell(39, 8).Value), out m2);
                double.TryParse(Convert.ToString(worksheet2.Cell(39, 9).Value), out v2);
                double.TryParse(Convert.ToString(worksheet2.Cell(39, 10).Value), out z2);
                double.TryParse(Convert.ToString(worksheet2.Cell(39, 19).Value), out x2);
                double.TryParse(Convert.ToString(worksheet2.Cell(39, 26).Value), out n2);
                mesecenNozhicaZaPPG += c1 + d1 + e1 + f1 + g1 + h1 + i1 + j1 + k1 + r2 + t2 + m2 + v2 + z2 + x2 + n2;
                
                
                // Plastika

                double.TryParse(Convert.ToString(worksheet2.Cell(25, 22).Value), out q2);
                double.TryParse(Convert.ToString(worksheet2.Cell(25, 26).Value), out p2);
                mesecenPlastikaZaPPG = p2 + q2;


            }
            //Proverka
            //Properties.Settings.Default.NHDG_april = mesecenNozhicaZaHDG;
            //Properties.Settings.Default.NPPG_april = mesecenNozhicaZaPPG;
            //Properties.Settings.Default.RHDG_april = mesecenRamnalkaZaHDG;
            //Properties.Settings.Default.RPPG_april = mesecenRamnalkaZaPPG;
            //Properties.Settings.Default.DHDG_april = mesecenDresirenZaHDG;
            //Properties.Settings.Default.DPPG_april = mesecenDresirenZaPPG;
            //Properties.Settings.Default.PHDG_april = mesecenPocinkalnaZaHDG;
            //Properties.Settings.Default.PPPG_april = mesecenPocinkalnaZaPPG;
            //Properties.Settings.Default.PlasPPG_april = mesecenPlastikaZaPPG;

            //Properties.Settings.Default.Save();


            if (DateTime.Today.Month == 1 && DateTime.Today.Day == 1)
            {
                Properties.Settings.Default.PHDG_dekemvri = mesecenPocinkalnaZaHDG;
                Properties.Settings.Default.PPPG_dekemvri = mesecenPocinkalnaZaPPG;

                Properties.Settings.Default.DHDG_dekemvri = mesecenDresirenZaHDG;
                Properties.Settings.Default.DPPG_dekemvri = mesecenDresirenZaPPG;

                Properties.Settings.Default.RHDG_dekemvri = mesecenRamnalkaZaHDG;
                Properties.Settings.Default.RPPG_dekemvri = mesecenRamnalkaZaPPG;

                Properties.Settings.Default.NHDG_dekemvri = mesecenNozhicaZaHDG;
                Properties.Settings.Default.NPPG_dekemvri = mesecenNozhicaZaPPG;

                Properties.Settings.Default.PlasPPG_dekemvri = mesecenPlastikaZaPPG;
            }

            if (DateTime.Today.Month == 2 && DateTime.Today.Day == 1)
            {
                Properties.Settings.Default.PHDG_januari = mesecenPocinkalnaZaHDG;
                Properties.Settings.Default.PPPG_januari = mesecenPocinkalnaZaPPG;

                Properties.Settings.Default.DPPG_januari = mesecenDresirenZaPPG;
                Properties.Settings.Default.DHDG_januari = mesecenDresirenZaHDG;

                Properties.Settings.Default.RHDG_januari = mesecenRamnalkaZaHDG;
                Properties.Settings.Default.RPPG_januari = mesecenRamnalkaZaPPG;

                Properties.Settings.Default.NHDG_januari = mesecenNozhicaZaHDG;
                Properties.Settings.Default.NPPG_januari = mesecenNozhicaZaPPG;

                Properties.Settings.Default.PlasPPG_januari = mesecenPlastikaZaPPG;
            }

            if (DateTime.Today.Month == 3 && DateTime.Today.Day == 1)
            {
                Properties.Settings.Default.PHDG_fevruari = mesecenPocinkalnaZaHDG;
                Properties.Settings.Default.PPPG_fevruari = mesecenPocinkalnaZaPPG;

                Properties.Settings.Default.DHDG_fevruari = mesecenDresirenZaHDG;
                Properties.Settings.Default.DPPG_fevruari = mesecenDresirenZaPPG;

                Properties.Settings.Default.RHDG_fevruari = mesecenRamnalkaZaHDG;
                Properties.Settings.Default.RPPG_fevruari = mesecenRamnalkaZaPPG;

                Properties.Settings.Default.NHDG_fevruari = mesecenNozhicaZaHDG;
                Properties.Settings.Default.NPPG_fevruari = mesecenNozhicaZaPPG;

                Properties.Settings.Default.PlasPPG_fevruari = mesecenPlastikaZaPPG;

            }

            if (DateTime.Today.Month == 4 && DateTime.Today.Day == 1)
            {
                Properties.Settings.Default.PHDG_mart = mesecenPocinkalnaZaHDG;
                Properties.Settings.Default.PPPG_mart = mesecenPocinkalnaZaPPG;

                Properties.Settings.Default.DPPG_mart = mesecenDresirenZaPPG;
                Properties.Settings.Default.DHDG_mart = mesecenDresirenZaHDG;

                Properties.Settings.Default.RHDG_mart = mesecenRamnalkaZaHDG;
                Properties.Settings.Default.RPPG_mart = mesecenRamnalkaZaPPG;

                Properties.Settings.Default.NHDG_mart = mesecenNozhicaZaHDG;
                Properties.Settings.Default.NPPG_mart = mesecenNozhicaZaPPG;

                Properties.Settings.Default.PlasPPG_mart = mesecenPlastikaZaPPG;

            }

            if (DateTime.Today.Month == 5 && DateTime.Today.Day == 1)
            {
                Properties.Settings.Default.PHDG_april = mesecenPocinkalnaZaHDG;
                Properties.Settings.Default.PPPG_april = mesecenPocinkalnaZaPPG;

                Properties.Settings.Default.DHDG_april = mesecenDresirenZaHDG;
                Properties.Settings.Default.DPPG_april = mesecenDresirenZaPPG;

                Properties.Settings.Default.RHDG_april = mesecenRamnalkaZaHDG;
                Properties.Settings.Default.RPPG_april = mesecenRamnalkaZaPPG;

                Properties.Settings.Default.NHDG_april = mesecenNozhicaZaHDG;
                Properties.Settings.Default.NPPG_april = mesecenNozhicaZaPPG;

                Properties.Settings.Default.PlasPPG_april = mesecenPlastikaZaPPG;
            }

            if (DateTime.Today.Month == 6 && DateTime.Today.Day == 1)
            {
                Properties.Settings.Default.PHDG_maj = mesecenPocinkalnaZaHDG;
                Properties.Settings.Default.PPPG_maj = mesecenPocinkalnaZaPPG;

                Properties.Settings.Default.DHDG_maj = mesecenDresirenZaHDG;
                Properties.Settings.Default.DPPG_maj = mesecenDresirenZaPPG;

                Properties.Settings.Default.RHDG_maj = mesecenRamnalkaZaHDG;
                Properties.Settings.Default.RPPG_maj = mesecenRamnalkaZaPPG;

                Properties.Settings.Default.NHDG_maj = mesecenNozhicaZaHDG;
                Properties.Settings.Default.NPPG_maj = mesecenNozhicaZaPPG;

                Properties.Settings.Default.PlasPPG_maj = mesecenPlastikaZaPPG;


            }

            if (DateTime.Today.Month == 7 && DateTime.Today.Day == 1)
            {
                Properties.Settings.Default.PHDG_juni = mesecenPocinkalnaZaHDG;
                Properties.Settings.Default.PPPG_juni = mesecenPocinkalnaZaPPG;

                Properties.Settings.Default.DHDG_juni = mesecenDresirenZaHDG;
                Properties.Settings.Default.DPPG_juni = mesecenDresirenZaPPG;

                Properties.Settings.Default.RHDG_juni = mesecenRamnalkaZaHDG;
                Properties.Settings.Default.RPPG_juni = mesecenRamnalkaZaPPG;

                Properties.Settings.Default.NHDG_juni = mesecenNozhicaZaHDG;
                Properties.Settings.Default.NPPG_juni = mesecenNozhicaZaPPG;

                Properties.Settings.Default.PlasPPG_juni = mesecenPlastikaZaPPG;


            }

            if (DateTime.Today.Month == 8 && DateTime.Today.Day == 1)
            {
                Properties.Settings.Default.PHDG_juli = mesecenPocinkalnaZaHDG;
                Properties.Settings.Default.PPPG_juli = mesecenPocinkalnaZaPPG;

                Properties.Settings.Default.DPPG_juli = mesecenDresirenZaPPG;
                Properties.Settings.Default.DHDG_juli = mesecenDresirenZaHDG;

                Properties.Settings.Default.RHDG_juli = mesecenRamnalkaZaHDG;
                Properties.Settings.Default.RPPG_juli = mesecenRamnalkaZaPPG;

                Properties.Settings.Default.NHDG_juli = mesecenNozhicaZaHDG;
                Properties.Settings.Default.NPPG_juli = mesecenNozhicaZaPPG;

                Properties.Settings.Default.PlasPPG_juli = mesecenPlastikaZaPPG;


            }

            if (DateTime.Today.Month == 9 && DateTime.Today.Day == 1)
            {
                Properties.Settings.Default.PHDG_avgust = mesecenPocinkalnaZaHDG;
                Properties.Settings.Default.PPPG_avgust = mesecenPocinkalnaZaPPG;

                Properties.Settings.Default.DHDG_avgust = mesecenDresirenZaHDG;
                Properties.Settings.Default.DPPG_avgust = mesecenDresirenZaPPG;

                Properties.Settings.Default.RHDG_avgust = mesecenRamnalkaZaHDG;
                Properties.Settings.Default.RPPG_avgust = mesecenRamnalkaZaPPG;

                Properties.Settings.Default.NHDG_avgust = mesecenNozhicaZaHDG;
                Properties.Settings.Default.NPPG_avgust = mesecenNozhicaZaPPG;

                Properties.Settings.Default.PlasPPG_avgust = mesecenPlastikaZaPPG;

            }

            if (DateTime.Today.Month == 10 && DateTime.Today.Day == 1)
            {
                Properties.Settings.Default.PHDG_septemvri = mesecenPocinkalnaZaHDG;
                Properties.Settings.Default.PPPG_septemvri = mesecenPocinkalnaZaPPG;

                Properties.Settings.Default.DHDG_septemvri = mesecenDresirenZaHDG;
                Properties.Settings.Default.DPPG_septemvri = mesecenDresirenZaPPG;

                Properties.Settings.Default.RHDG_septemvri = mesecenRamnalkaZaHDG;
                Properties.Settings.Default.RPPG_septemvri = mesecenRamnalkaZaPPG;

                Properties.Settings.Default.NHDG_septemvri = mesecenNozhicaZaHDG;
                Properties.Settings.Default.NPPG_septemvri = mesecenNozhicaZaPPG;

                Properties.Settings.Default.PlasPPG_septemvri = mesecenPlastikaZaPPG;


            }

            if (DateTime.Today.Month == 11 && DateTime.Today.Day == 1)
            {
                Properties.Settings.Default.PHDG_oktomvri = mesecenPocinkalnaZaHDG;
                Properties.Settings.Default.PPPG_oktomvri = mesecenPocinkalnaZaPPG;

                Properties.Settings.Default.DHDG_oktomvri = mesecenDresirenZaHDG;
                Properties.Settings.Default.DPPG_oktomvri = mesecenDresirenZaPPG;

                Properties.Settings.Default.RHDG_oktomvri = mesecenRamnalkaZaHDG;
                Properties.Settings.Default.RPPG_oktomvri = mesecenRamnalkaZaPPG;

                Properties.Settings.Default.NHDG_oktomvri = mesecenNozhicaZaHDG;
                Properties.Settings.Default.NPPG_oktomvri = mesecenNozhicaZaPPG;

                Properties.Settings.Default.PlasPPG_oktomvri = mesecenPlastikaZaPPG;


            }

            if (DateTime.Today.Month == 12 && DateTime.Today.Day == 1)
            {
                Properties.Settings.Default.PHDG_noemvri = mesecenPocinkalnaZaHDG;
                Properties.Settings.Default.PPPG_noemvri = mesecenPocinkalnaZaPPG;

                Properties.Settings.Default.DHDG_noemvri = mesecenDresirenZaHDG;
                Properties.Settings.Default.DPPG_noemvri = mesecenDresirenZaPPG;

                Properties.Settings.Default.RHDG_noemvri = mesecenRamnalkaZaHDG;
                Properties.Settings.Default.RPPG_noemvri = mesecenRamnalkaZaPPG;

                Properties.Settings.Default.NHDG_noemvri = mesecenNozhicaZaHDG;
                Properties.Settings.Default.NPPG_noemvri = mesecenNozhicaZaPPG;

                Properties.Settings.Default.PlasPPG_noemvri = mesecenPlastikaZaPPG;

            }

            Properties.Settings.Default.Save();



            string userName = Environment.UserName;
            string fileIzlez = $@"C:\Users\{userName}\OneDrive - GFG Alliance\Desktop\Automated Stock Management\Release\Stock_management.xlsx";

            Spreadsheet izlez = new Spreadsheet();

            izlez.LoadFromFile(fileIzlez);

            Worksheet sheetIzlez = izlez.Workbook.Worksheets[0];



            // Brishenje na podatocite od prethodnite zachuvuvanja
            for (int red = 1; red <= denovi_godina + 1; red++)
            {
                for (int kolona = 1; kolona <= 38; kolona++)
                {
                    if (kolona != 7 && red != 1)
                    {
                        sheetIzlez.Cell(red, kolona).Value = "";

                        sheetIzlez.Cell(red, kolona).LeftBorderStyle = LineStyle.None;
                        sheetIzlez.Cell(red, kolona).RightBorderStyle = LineStyle.None;
                        sheetIzlez.Cell(red, kolona).TopBorderStyle = LineStyle.None;
                        sheetIzlez.Cell(red, kolona).BottomBorderStyle = LineStyle.None;

                        sheetIzlez.Cell(red, kolona).FillPattern = PatternStyle.Solid;
                        sheetIzlez.Cell(red, kolona).FillPatternForeColor = Color.White;
                    }

                }
            }

            sheetIzlez.Cell("B2").Value = "Број на недела";

            sheetIzlez.Cell("C2").Value = "Датум";

            sheetIzlez.Cell("D2").Value = "Примен на FH во Скопје ";

            DateTime datum_denes = DateTime.Today;

            int godina = datum_denes.Year;
            int days_feb = DateTime.DaysInMonth(godina, 2);

            

            if (days_feb == 29)
                denovi_godina = 366;
            else
                denovi_godina = 365;

            DateTime startDate = new DateTime(godina, 1, 1);
            DateTime endDate = new DateTime(godina, 12, 31);

            int rowIndex = 2;

            while (startDate <= endDate)
            {
                
                sheetIzlez.Cell(rowIndex, 2).Value = startDate.ToString("dd.MM.yyyy");
                //MessageBox.Show(sheetIzlez.Cell(rowIndex, 2).ValueAsString);
                sheetIzlez.Cell(rowIndex, 2).Font = new Font("Calibri", 11, FontStyle.Bold);

                

                int weekNum = WeekNum(startDate);

                sheetIzlez.Cell(rowIndex, 1).Value = weekNum;

                sheetIzlez.Cell(rowIndex, 1).Font = new Font("Calibri", 11, FontStyle.Bold);

                startDate = startDate.AddDays(1);
                rowIndex++;
            }

            



            //Naslov POCINKALNA
            sheetIzlez.Range("F1:J1").Merge();
            sheetIzlez.Cell(0, 5).Value = "Поцинкална";
            sheetIzlez.Cell(0, 5).Wrap = true;
            sheetIzlez.Cell(0, 5).Font = new Font("Calibri", 15, FontStyle.Bold);
            sheetIzlez.Cell(0, 5).AlignmentHorizontal = AlignmentHorizontal.Centered;
            sheetIzlez.Cell(0, 5).AlignmentVertical = AlignmentVertical.Centered;
            sheetIzlez.Rows[1].Height = 60;
            sheetIzlez.Rows[0].Height = 80;
            sheetIzlez.Cell(0, 5).FillPatternForeColor = Color.LightGray;
            sheetIzlez.Cell(0, 5).FillPattern = PatternStyle.Solid;
            sheetIzlez.Cell(0, 5).LeftBorderStyle = LineStyle.Thin;
            sheetIzlez.Cell(0, 5).RightBorderStyle = LineStyle.Thin;
            sheetIzlez.Cell(0, 5).BottomBorderStyle = LineStyle.Thin;
            sheetIzlez.Cell(0, 5).TopBorderStyle = LineStyle.Thin;


            // edit - Prviot red so naslovite na sekoja kolona
            for (int m = 1; m <= 38; m++)
            {
                sheetIzlez.Cell(1, m).Wrap = true;
                sheetIzlez.Cell(1, m).Font = new Font("Calibri", 12, FontStyle.Bold);
                sheetIzlez.Cell(1, m).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(1, m).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(1, m).FillPatternForeColor = Color.Yellow;
                sheetIzlez.Cell(1, m).FillPattern = PatternStyle.Solid;


            }


            //sheetIzlez.ViewOptions.SplitHorizontal = 2;
            //sheetIzlez.ViewOptions.PanesFrozen = true;


            // Januari FH
            int prvDenJan = PrvDenMesec(1); // brojot na redovi kade zapochuva i zavrshuva daden mesec
            int poslDenJan = PoslDenMesec(1, 31);



            int kolichinaJan;
            int.TryParse(Januari, out kolichinaJan); // Vlez na FH za januari

            VlezenFH(kolichinaJan, prvDenJan, poslDenJan, sheetIzlez); // raspedelba na FH po denovi

            // Fevruari FH
            int prvDenFev = PrvDenMesec(2);
            int poslDenFev;
            if (denovi_godina == 366)
                poslDenFev = PoslDenMesec(2, 29);
            else
                poslDenFev = PoslDenMesec(2, 28);


            int kolichinaFev;
            int.TryParse(Fevruari, out kolichinaFev);

            VlezenFH(kolichinaFev, prvDenFev, poslDenFev, sheetIzlez);

            // Mart FH
            int prvDenMart = PrvDenMesec(3);
            int poslDenMart = PoslDenMesec(3, 31);

            ////MessageBox.Show(prvDenMart.ToString());
            ////MessageBox.Show(poslDenMart.ToString());
            int kolichinaMart;
            int.TryParse(Mart, out kolichinaMart);

            VlezenFH(kolichinaMart, prvDenMart, poslDenMart, sheetIzlez);

            // April FH
            int prvDenApril = PrvDenMesec(4);
            int poslDenApril = PoslDenMesec(4, 30);

            int kolichinaApril;
            int.TryParse(April, out kolichinaApril);

            VlezenFH(kolichinaApril, prvDenApril, poslDenApril, sheetIzlez);

            //Maj FH
            int prvDenMaj = PrvDenMesec(5);
            int poslDenMaj = PoslDenMesec(5, 31);

            int kolichinaMaj;
            int.TryParse(Maj, out kolichinaMaj);

            VlezenFH(kolichinaMaj, prvDenMaj, poslDenMaj, sheetIzlez);

            //Juni FH
            int prvDenJuni = PrvDenMesec(6);
            int poslDenJuni = PoslDenMesec(6, 30);

            int kolichinaJuni;
            int.TryParse(Juni, out kolichinaJuni);

            VlezenFH(kolichinaJuni, prvDenJuni, poslDenJuni, sheetIzlez);

            //Juli FH
            int prvDenJuli = PrvDenMesec(7);
            int poslDenJuli = PoslDenMesec(7, 31);

            int kolichinaJuli;
            int.TryParse(Juli, out kolichinaJuli);

            VlezenFH(kolichinaJuli, prvDenJuli, poslDenJuli, sheetIzlez);

            //Avgust FH
            int prvDenAvg = PrvDenMesec(8);
            int poslDenAvg = PoslDenMesec(8, 31);

            int kolichinaAvg;
            int.TryParse(Avgust, out kolichinaAvg);

            VlezenFH(kolichinaAvg, prvDenAvg, poslDenAvg, sheetIzlez);

            //Septemvri FH
            int prvDenSep = PrvDenMesec(9);
            int poslDenSep = PoslDenMesec(9, 30);

            int kolichinaSep;
            int.TryParse(Septemvri, out kolichinaSep);

            VlezenFH(kolichinaSep, prvDenSep, poslDenSep, sheetIzlez);

            //Oktomvri FH
            int prvDenOkt = PrvDenMesec(10);
            int poslDenOkt = PoslDenMesec(10, 31);

            int kolichinaOkt;
            int.TryParse(Oktomvri, out kolichinaOkt);

            VlezenFH(kolichinaOkt, prvDenOkt, poslDenOkt, sheetIzlez);

            //Noemvri FH
            int prvDenNov = PrvDenMesec(11);
            int poslDenNov = PoslDenMesec(11, 30);

            int kolichinaNov;
            int.TryParse(Noemvri, out kolichinaNov);

            VlezenFH(kolichinaNov, prvDenNov, poslDenNov, sheetIzlez);

            //Dekemvri FH
            int prvDenDec = PrvDenMesec(12);
            int poslDenDec = PoslDenMesec(12, 31);

            int kolichinaDec;
            int.TryParse(Dekemvri, out kolichinaDec);

            VlezenFH(kolichinaDec, prvDenDec, poslDenDec, sheetIzlez);


            //Naslovi na kolonite za PPG i NDG
            sheetIzlez.Cell(1, 5).Value = "Stok пред поцинкална за HDG";
            sheetIzlez.Cell(1, 6).Value = "Stok пред поцинкална за PPG";
            sheetIzlez.Cell(1, 7).Value = "Број на смени на поцинкална за HDG";
            sheetIzlez.Cell(1, 8).Value = "Број на смени на поцинкална за PPG";

            // Gi bojam kjeliite za smenite
            for (int p = 2; p <= denovi_godina + 1; p++)
            {
                sheetIzlez.Cell(p, 7).FillPatternForeColor = Color.LightSalmon;
                sheetIzlez.Cell(p, 8).FillPatternForeColor = Color.LightSalmon;
                sheetIzlez.Cell(p, 7).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(p, 8).FillPattern = PatternStyle.Solid;
            }

            // Pocinkalna. Go presmetuvam samo prviot red, zoshto za toj red kako pochetni vrednosti imam default vrednosti

            sheetIzlez.Cell(2, 5).Value = 717;
            sheetIzlez.Cell(2, 6).Value = 621;


            double decimalPrecentagePPG = PPG_januari_proc / 100;
            double decimalPrecentageHDG = HDG_januari_proc / 100;

            double dopolnitelen_PPG_stok = Convert.ToDouble(sheetIzlez.Cell(2, 3).Value) * decimalPrecentagePPG; // go presmetuvam delot od FH koj treba da se dodade na stok PPG

            double dopolnitelen_HDG_stok = Convert.ToDouble(sheetIzlez.Cell(2, 3).Value) * decimalPrecentageHDG; // delot od FH koj treba da se dodade na stok HDG



            double stock_HDG_prv = Convert.ToDouble(sheetIzlez.Cell(2, 5).Value) + dopolnitelen_HDG_stok;
            double stock_PPG_prv = Convert.ToDouble(sheetIzlez.Cell(2, 6).Value) + dopolnitelen_PPG_stok; // na pochetokot go dodavam i dopolnitelniot stok za PPG i HDG

            sheetIzlez.Cell(2, 7).Value = 0; // Smeni za HDG na pochetokot se 0
            sheetIzlez.Cell(2, 8).Value = 0; // Smeni za PPG na pochetokot se 0


            int smena_HDG_prv = 0;
            int smena_PPG_prv = 0;



            // Proverka za dali kje ima zastoj //

            double preth_den_proverka = stock_PPG_prv;
            double stock_PPG_prv_proverka = (double)(preth_den_proverka - (3 * 160 * 1.002)); // 3 pati go namaluvam stock_PPG, no go smestuvam vo pomoshna promenliva za da ne go zagubam

            if (stock_PPG_prv_proverka < 500)
            {
                zastoj = true;
                den_zastoj = 3;

                sheetIzlez.Cell(2, 5).Value = stock_HDG_prv;
                sheetIzlez.Cell(2, 6).Value = stock_PPG_prv;

                sheetIzlez.Cell(2, 7).Value = 0;
                sheetIzlez.Cell(2, 8).Value = 0;

                sheetIzlez.Cell(2, 7).FillPatternForeColor = Color.Red;
                sheetIzlez.Cell(2, 7).FillPattern = PatternStyle.Solid;

                sheetIzlez.Cell(2, 8).FillPatternForeColor = Color.Red;
                sheetIzlez.Cell(2, 8).FillPattern = PatternStyle.Solid;

                string datum = sheetIzlez.Cell(2, 2).ValueAsString;
                DateTime dateTime;
                DateTime.TryParse(datum, out dateTime);

                mesec = dateTime.Month;

                den_zastoj--;

                goto sleden_red;

            }





            while ((smena_HDG_prv != 3 || smena_PPG_prv != 0) && (smena_HDG_prv != 0 || smena_PPG_prv != 3) &&
                   (smena_HDG_prv != 2 || smena_PPG_prv != 1) && (smena_HDG_prv != 1 || smena_PPG_prv != 2))
            {
                if (stock_PPG_prv >= stock_HDG_prv) // presmetuvam za prviot den
                {
                    smena_PPG_prv++;
                    double preth_den = stock_PPG_prv;
                    stock_PPG_prv = (double)(preth_den - (160 * 1.002));
                    sheetIzlez.Cell(2, 8).Value = smena_PPG_prv;

                    sheetIzlez.Cell(2, 6).Value = stock_PPG_prv;
                    sheetIzlez.Cell(2, 5).Value = stock_HDG_prv;


                }
                else if (stock_HDG_prv > stock_PPG_prv)
                {
                    smena_HDG_prv++;
                    sheetIzlez.Cell(2, 7).Value = smena_HDG_prv;
                    double preth_den = stock_HDG_prv;
                    stock_HDG_prv = (double)(preth_den - (160 * 1.002));
                    sheetIzlez.Cell(2, 5).Value = stock_HDG_prv;
                    sheetIzlez.Cell(2, 6).Value = stock_PPG_prv;

                }

            }

        sleden_red:
            // Stokovi na PPG i HDG zaedno so dopolnitelniot FH i raspredelba na smeni
            //Za januari kje zapochnam od vtoriot den zatoa shto prviot den vekje go presmetav
            Raspredelba_stokovi_pocinkalna(PPG_januari_proc, HDG_januari_proc, PrvDenMesec(1) + 1, PoslDenMesec(1, 31), sheetIzlez, Properties.Settings.Default.PPPG_januari, Properties.Settings.Default.PHDG_januari, 1, Den_jan);
            //Fevruari 
            Raspredelba_stokovi_pocinkalna(PPG_fevruari_proc, HDG_fevruari_proc, PrvDenMesec(2), poslDenFev, sheetIzlez, Properties.Settings.Default.PPPG_fevruari, Properties.Settings.Default.PHDG_fevruari, 2, Den_fev);
            //Mart
            Raspredelba_stokovi_pocinkalna(PPG_mart_proc, HDG_mart_proc, PrvDenMesec(3), PoslDenMesec(3, 31), sheetIzlez, Properties.Settings.Default.PPPG_mart, Properties.Settings.Default.PHDG_mart, 3, Den_mart);
            //April
            Raspredelba_stokovi_pocinkalna(PPG_april_proc, HDG_april_proc, PrvDenMesec(4), PoslDenMesec(4, 30), sheetIzlez, Properties.Settings.Default.PPPG_april, Properties.Settings.Default.PHDG_april, 4, Den_april);
            //Maj
            Raspredelba_stokovi_pocinkalna(PPG_maj_proc, HDG_maj_proc, PrvDenMesec(5), PoslDenMesec(5, 31), sheetIzlez, Properties.Settings.Default.PPPG_maj, Properties.Settings.Default.PHDG_maj, 5, Den_maj);
            //Juni
            Raspredelba_stokovi_pocinkalna(PPG_juni_proc, HDG_juni_proc, PrvDenMesec(6), PoslDenMesec(6, 30), sheetIzlez, Properties.Settings.Default.PPPG_juni, Properties.Settings.Default.PHDG_juni, 6, Den_juni);
            //Juli
            Raspredelba_stokovi_pocinkalna(PPG_juli_proc, HDG_juli_proc, PrvDenMesec(7), PoslDenMesec(7, 31), sheetIzlez, Properties.Settings.Default.PPPG_juli, Properties.Settings.Default.PHDG_juli, 7, Den_juli);
            //Avgust
            Raspredelba_stokovi_pocinkalna(PPG_avgust_proc, HDG_avgust_proc, PrvDenMesec(8), PoslDenMesec(8, 31), sheetIzlez, Properties.Settings.Default.PPPG_avgust, Properties.Settings.Default.PHDG_avgust, 8, Den_avg);
            //Septemvri
            Raspredelba_stokovi_pocinkalna(PPG_septemvri_proc, HDG_septemvri_proc, PrvDenMesec(9), PoslDenMesec(9, 30), sheetIzlez, Properties.Settings.Default.PPPG_septemvri, Properties.Settings.Default.PHDG_septemvri, 9, Den_sept);
            //Oktomvri
            Raspredelba_stokovi_pocinkalna(PPG_oktomvri_proc, HDG_oktomvri_proc, PrvDenMesec(10), PoslDenMesec(10, 31), sheetIzlez, Properties.Settings.Default.PPPG_oktomvri, Properties.Settings.Default.PHDG_oktomvri, 10, Den_okt);
            //Noemvri
            Raspredelba_stokovi_pocinkalna(PPG_noemvri_proc, HDG_noemvri_proc, PrvDenMesec(11), PoslDenMesec(11, 30), sheetIzlez, Properties.Settings.Default.PPPG_noemvri, Properties.Settings.Default.PHDG_noemvri, 11, Den_noem);
            //Dekemvri
            Raspredelba_stokovi_pocinkalna(PPG_dekemvri_proc, HDG_dekemvri_proc, PrvDenMesec(12), PoslDenMesec(12, 31), sheetIzlez, Properties.Settings.Default.PPPG_dekemvri, Properties.Settings.Default.PHDG_dekemvri, 12, Den_dek);


            // Vkupno proizvodstvo na pocinkalna

            sheetIzlez.Cell(1, 9).Value = "Вкупно производство за поцинкална";
            for (int red = 2; red <= denovi_godina + 1; red++)
            {
                int smeni_PPG = Convert.ToInt32(sheetIzlez.Cell(red, 8).Value);
                int smeni_HDG = Convert.ToInt32(sheetIzlez.Cell(red, 7).Value);

                double vkupno_proizvodstvo_pocinkalna = (double)((smeni_PPG + smeni_HDG) * 160 * 1.002);
                sheetIzlez.Cell(red, 9).Value = vkupno_proizvodstvo_pocinkalna;
                sheetIzlez.Cell(red, 9).FillPatternForeColor = Color.LightGreen;
                sheetIzlez.Cell(red, 9).FillPattern = PatternStyle.Solid;


            }

            // Stok FH
            int stock = 1000;

            sheetIzlez.Cell(2, 4).Value = stock + Convert.ToInt32(sheetIzlez.Cell(2, 3).Value) - ((Convert.ToDouble(sheetIzlez.Cell(2, 9).Value)) / 1.002);

            sheetIzlez.Cell(1, 4).Value = "Stock FH";

            for (int i = 3; i <= denovi_godina + 1; i++)
            {
                int stock_preth = Convert.ToInt32(sheetIzlez.Cell(i - 1, 4).Value);
                // stock od prethodnata redica

                int FH = Convert.ToInt32(sheetIzlez.Cell(i, 3).Value);
                // FH za toj den

                int stock_den = (int)(stock_preth + FH - ((Convert.ToDouble(sheetIzlez.Cell(i, 9).Value)) / 1.002)); //Noviot stock
                sheetIzlez.Cell(i, 4).Value = stock_den;

            }

            //Stock HDG i PPG za dresiren
            //Prv red dresiren
            sheetIzlez.Range("K1:O1").Merge();
            sheetIzlez.Cell("K1").Font = new Font("Calibri", 15, FontStyle.Bold);
            sheetIzlez.Cell("K1").AlignmentHorizontal = AlignmentHorizontal.Centered;
            sheetIzlez.Cell("K1").AlignmentVertical = AlignmentVertical.Centered;
            sheetIzlez.Cell("K1").FillPatternForeColor = Color.LightGray;
            sheetIzlez.Cell("K1").FillPattern = PatternStyle.Solid;
            sheetIzlez.Rows[0].Height = 80;
            sheetIzlez.Cell("K1").Value = "Дресирен";

            sheetIzlez.Cell("K1").BottomBorderStyle = LineStyle.Thin;
            sheetIzlez.Cell("K1").TopBorderStyle = LineStyle.Thin;
            sheetIzlez.Cell("K1").LeftBorderStyle = LineStyle.Thin;
            sheetIzlez.Cell("K1").RightBorderStyle = LineStyle.Thin;

            sheetIzlez.Cell(1, 10).Value = "Stok пред дресирен за HDG";
            sheetIzlez.Cell(1, 11).Value = "Stok пред дресирен за PPG";
            sheetIzlez.Cell(1, 12).Value = "Број на смени на дресирен за HDG";
            sheetIzlez.Cell(1, 13).Value = "Број на смени на дресирен за PPG";
            sheetIzlez.Cell(1, 14).Value = "Вкупно производство за дресирен";

            for (int p = 10; p <= 14; p++)
            {
                sheetIzlez.Cell(1, p).Font = new Font("Calibri", 12, FontStyle.Bold);
                sheetIzlez.Cell(1, p).Wrap = true;
                sheetIzlez.Cell(1, p).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(1, p).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(1, p).FillPatternForeColor = Color.Yellow;
                sheetIzlez.Cell(1, p).FillPattern = PatternStyle.Solid;
            }

            int default_HDG_dresiren = 150;
            int default_PPG_dresiren = 97;

            int vkupno_smeni_prv_red = 1;
            double stok_PPG_dresiren_prv_red = (double)(default_PPG_dresiren + (sheetIzlez.Cell(2, 8).ValueAsInteger * 160 * 1.002));
            double stok_HDG_dresiren_prv_red = (double)(default_HDG_dresiren + (sheetIzlez.Cell(2, 7).ValueAsInteger * 160 * 1.002 * 0.1));
            double preth_den_dresiren_prv_red;
            int smena_HDG_dresiren_prv_red = 0;
            int smena_PPG_dresiren_prv_red = 0;
            sheetIzlez.Cell(2, 10).Value = stok_HDG_dresiren_prv_red;
            sheetIzlez.Cell(2, 11).Value = stok_PPG_dresiren_prv_red;

            sheetIzlez.Cell(2, 12).FillPatternForeColor = Color.LightSalmon;
            sheetIzlez.Cell(2, 12).FillPattern = PatternStyle.Solid;
            sheetIzlez.Cell(2, 13).FillPatternForeColor = Color.LightSalmon;
            sheetIzlez.Cell(2, 13).FillPattern = PatternStyle.Solid;
            sheetIzlez.Cell(2, 12).AlignmentHorizontal = AlignmentHorizontal.Centered;
            sheetIzlez.Cell(2, 12).AlignmentVertical = AlignmentVertical.Centered;
            sheetIzlez.Cell(2, 13).AlignmentHorizontal = AlignmentHorizontal.Centered;
            sheetIzlez.Cell(2, 13).AlignmentVertical = AlignmentVertical.Centered;

            DateTime date = sheetIzlez.Cell(2, 2).ValueAsDateTime;
            if (date.DayOfWeek == DayOfWeek.Saturday || date.DayOfWeek == DayOfWeek.Sunday)
            {
                if (date.DayOfWeek == DayOfWeek.Saturday)
                {
                    sheetIzlez.Cell(2, 2).FillPatternForeColor = Color.DarkOrange;
                    sheetIzlez.Cell(2, 2).FillPattern = PatternStyle.Solid;

                    sheetIzlez.Cell(2, 12).FillPatternForeColor = Color.DarkOrange;
                    sheetIzlez.Cell(2, 12).FillPattern = PatternStyle.Solid;

                    sheetIzlez.Cell(2, 13).FillPatternForeColor = Color.DarkOrange;
                    sheetIzlez.Cell(2, 12).FillPattern = PatternStyle.Solid;
                }
                else
                {
                    sheetIzlez.Cell(2, 2).FillPatternForeColor = Color.Gray;
                    sheetIzlez.Cell(2, 2).FillPattern = PatternStyle.Solid;

                    sheetIzlez.Cell(2, 12).FillPatternForeColor = Color.Gray;
                    sheetIzlez.Cell(2, 12).FillPattern = PatternStyle.Solid;

                    sheetIzlez.Cell(2, 13).FillPatternForeColor = Color.Gray;
                    sheetIzlez.Cell(2, 13).FillPattern = PatternStyle.Solid;
                }

                goto sleden_red_dresiren;
            }







        sledna_smena:
            while (vkupno_smeni_prv_red < 3) // mozhe maksimum dve smeni za dresiren
            {
                if (stok_HDG_dresiren_prv_red > stok_PPG_dresiren_prv_red)
                {
                    double preth_den_dresiren_HDG_proverka = stok_HDG_dresiren_prv_red;
                    double stok_HDG_dresiren_proverka = (double)(preth_den_dresiren_HDG_proverka - (180 * 0.959));

                    if (stok_HDG_dresiren_proverka > 0)
                    {
                        smena_HDG_dresiren_prv_red++;
                        vkupno_smeni_prv_red++;
                        sheetIzlez.Cell(2, 12).Value = smena_HDG_dresiren_prv_red;
                        sheetIzlez.Cell(2, 13).Value = smena_PPG_dresiren_prv_red;
                        preth_den_dresiren_prv_red = stok_HDG_dresiren_prv_red;
                        stok_HDG_dresiren_prv_red = (double)(preth_den_dresiren_prv_red - (180 * 0.959));
                        sheetIzlez.Cell(2, 10).Value = stok_HDG_dresiren_prv_red;
                        sheetIzlez.Cell(2, 11).Value = stok_PPG_dresiren_prv_red;
                        goto sledna_smena;

                    }
                    else
                    {
                        sheetIzlez.Cell(2, 10).Value = stok_HDG_dresiren_prv_red;
                        sheetIzlez.Cell(2, 11).Value = stok_PPG_dresiren_prv_red;
                        sheetIzlez.Cell(2, 12).Value = smena_HDG_dresiren_prv_red;
                        sheetIzlez.Cell(2, 13).Value = smena_PPG_dresiren_prv_red;
                        goto sleden_red_dresiren;
                    }


                }
                else if (stok_PPG_dresiren_prv_red > stok_HDG_dresiren_prv_red)
                {
                    double preth_den_dresiren_PPG_proverka = stok_PPG_dresiren_prv_red;
                    double stok_PPG_dresiren_proverka = (double)(preth_den_dresiren_PPG_proverka - 250);

                    if (stok_PPG_dresiren_proverka > 0)
                    {
                        smena_PPG_dresiren_prv_red++;
                        vkupno_smeni_prv_red++;
                        sheetIzlez.Cell(2, 13).Value = smena_PPG_dresiren_prv_red;
                        sheetIzlez.Cell(2, 12).Value = smena_HDG_dresiren_prv_red;
                        preth_den_dresiren_prv_red = stok_PPG_dresiren_prv_red;
                        stok_PPG_dresiren_prv_red = (double)(preth_den_dresiren_prv_red - 250);
                        sheetIzlez.Cell(2, 11).Value = stok_PPG_dresiren_prv_red;
                        sheetIzlez.Cell(2, 10).Value = stok_HDG_dresiren_prv_red;
                    }

                    else
                    {
                        sheetIzlez.Cell(2, 11).Value = stok_PPG_dresiren_prv_red;
                        sheetIzlez.Cell(2, 10).Value = stok_HDG_dresiren_prv_red;
                        sheetIzlez.Cell(2, 13).Value = smena_PPG_dresiren_prv_red;
                        sheetIzlez.Cell(2, 12).Value = smena_HDG_dresiren_prv_red;
                        goto sleden_red_dresiren;
                    }

                }

            }



        // Stokovi i smeni dresiren za sekoj mesec
        sleden_red_dresiren:

            // Januari
            stok_smeni_dresiren(PrvDenMesec(1) + 1, PoslDenMesec(1, 31), sheetIzlez, Properties.Settings.Default.DPPG_januari, Properties.Settings.Default.DHDG_januari, 1);
            //Fevruari
            stok_smeni_dresiren(PrvDenMesec(2), poslDenFev, sheetIzlez, Properties.Settings.Default.DPPG_fevruari, Properties.Settings.Default.DHDG_fevruari, 2);
            //Mart
            stok_smeni_dresiren(PrvDenMesec(3), PoslDenMesec(3, 31), sheetIzlez, Properties.Settings.Default.DPPG_mart, Properties.Settings.Default.DHDG_mart, 3);
            //April
            stok_smeni_dresiren(PrvDenMesec(4), PoslDenMesec(4, 30), sheetIzlez, Properties.Settings.Default.DPPG_april, Properties.Settings.Default.DHDG_april, 4);
            //Maj
            stok_smeni_dresiren(PrvDenMesec(5), PoslDenMesec(5, 31), sheetIzlez, Properties.Settings.Default.DPPG_maj, Properties.Settings.Default.DHDG_maj, 5);
            //Juni
            stok_smeni_dresiren(PrvDenMesec(6), PoslDenMesec(6, 30), sheetIzlez, Properties.Settings.Default.DPPG_juni, Properties.Settings.Default.DHDG_juni, 6);
            //Juli
            stok_smeni_dresiren(PrvDenMesec(7), PoslDenMesec(7, 31), sheetIzlez, Properties.Settings.Default.DPPG_juli, Properties.Settings.Default.DHDG_juli, 7);
            //Avgust
            stok_smeni_dresiren(PrvDenMesec(8), PoslDenMesec(8, 31), sheetIzlez, Properties.Settings.Default.DPPG_avgust, Properties.Settings.Default.DHDG_avgust, 8);
            //Septemvri
            stok_smeni_dresiren(PrvDenMesec(9), PoslDenMesec(9, 30), sheetIzlez, Properties.Settings.Default.DPPG_septemvri, Properties.Settings.Default.DHDG_septemvri, 9);
            //Oktomvri
            stok_smeni_dresiren(PrvDenMesec(10), PoslDenMesec(10, 31), sheetIzlez, Properties.Settings.Default.DPPG_oktomvri, Properties.Settings.Default.DHDG_oktomvri, 10);
            //Noemvri
            stok_smeni_dresiren(PrvDenMesec(11), PoslDenMesec(11, 30), sheetIzlez, Properties.Settings.Default.DPPG_noemvri, Properties.Settings.Default.DHDG_noemvri, 11);
            //Dekemvri
            stok_smeni_dresiren(PrvDenMesec(12), PoslDenMesec(12, 31), sheetIzlez, Properties.Settings.Default.DPPG_dekemvri, Properties.Settings.Default.DHDG_dekemvri, 12);

            //Vkupno proizvodstvo na dresiren
            double vkupno_proizvodstvo_dresiren;
            for (int n = 2; n <= denovi_godina + 1; n++)
            {
                vkupno_proizvodstvo_dresiren = (double)(sheetIzlez.Cell(n, 12).ValueAsInteger * 180 * 0.959 + sheetIzlez.Cell(n, 13).ValueAsInteger * 250 * 1);
                sheetIzlez.Cell(n, 14).Value = vkupno_proizvodstvo_dresiren;

                sheetIzlez.Cell(n, 14).FillPatternForeColor = Color.LightGreen;
                sheetIzlez.Cell(n, 14).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(n, 14).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(n, 14).AlignmentVertical = AlignmentVertical.Centered;
            }

            // RAMNALKA
            sheetIzlez.Range("P1:T1").Merge();
            sheetIzlez.Cell("P1").Value = "Рамналка";
            sheetIzlez.Cell("P1").Font = new Font("Calibri", 15, FontStyle.Bold);
            sheetIzlez.Cell("P1").AlignmentHorizontal = AlignmentHorizontal.Centered;
            sheetIzlez.Cell("P1").AlignmentVertical = AlignmentVertical.Centered;
            sheetIzlez.Cell("P1").FillPattern = PatternStyle.Solid;
            sheetIzlez.Cell("P1").FillPatternForeColor = Color.LightGray;

            sheetIzlez.Cell(1, 15).Value = "Stok пред рамналка за HDG";
            sheetIzlez.Cell(1, 16).Value = "Stok пред рамналка за PPG";
            sheetIzlez.Cell(1, 17).Value = "Број на смени на рамналка за HDG";
            sheetIzlez.Cell(1, 18).Value = "Број на смени на рамналка за PPG";
            sheetIzlez.Cell(1, 19).Value = "Вкупно производство за рамналка";

            for (int i = 15; i <= 19; i++)
            {
                sheetIzlez.Cell(1, i).Font = new Font("Calibri", 12, FontStyle.Bold);
                sheetIzlez.Cell(1, i).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(1, i).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(1, i).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(1, i).FillPatternForeColor = Color.Yellow;
            }

            //Prv red RAMNALKA

            int default_HDG_ramnalka = 445;
            int default_PPG_ramnalka = 26;

            int vkupno_smeni_prv_red_ramnalka = 1;
            double stok_PPG_ramnalka_prv_red = (double)(default_PPG_ramnalka + (sheetIzlez.Cell(2, 13).ValueAsInteger * 250));
            double stok_HDG_ramnalka_prv_red = (double)(default_HDG_ramnalka + (sheetIzlez.Cell(2, 7).ValueAsInteger * 160 * 1.002 * 0.3));
            double preth_den_ramnalka_prv_red;
            int smena_HDG_ramnalka_prv_red = 0;
            int smena_PPG_ramnalka_prv_red = 0;
            sheetIzlez.Cell(2, 15).Value = stok_HDG_ramnalka_prv_red;
            sheetIzlez.Cell(2, 16).Value = stok_PPG_ramnalka_prv_red;

            sheetIzlez.Cell(2, 17).FillPatternForeColor = Color.LightSalmon;
            sheetIzlez.Cell(2, 17).FillPattern = PatternStyle.Solid;
            sheetIzlez.Cell(2, 18).FillPatternForeColor = Color.LightSalmon;
            sheetIzlez.Cell(2, 18).FillPattern = PatternStyle.Solid;
            sheetIzlez.Cell(2, 17).AlignmentVertical = AlignmentVertical.Centered;
            sheetIzlez.Cell(2, 17).AlignmentHorizontal = AlignmentHorizontal.Centered;
            sheetIzlez.Cell(2, 18).AlignmentVertical = AlignmentVertical.Centered;
            sheetIzlez.Cell(2, 18).AlignmentHorizontal = AlignmentHorizontal.Centered;




        sledna_smena_ramnalka:
            while (vkupno_smeni_prv_red_ramnalka < 4) // mozhe maksimum tri smeni za ramnalka
            {
                if (stok_HDG_ramnalka_prv_red > stok_PPG_ramnalka_prv_red)
                {
                    double preth_den_ramnalka_HDG_proverka = stok_HDG_ramnalka_prv_red;
                    double stok_HDG_ramnalka_proverka = (double)(preth_den_ramnalka_HDG_proverka - (155 * 0.98));

                    if (stok_HDG_ramnalka_proverka > 0)
                    {
                        smena_HDG_ramnalka_prv_red++;
                        vkupno_smeni_prv_red_ramnalka++;
                        sheetIzlez.Cell(2, 17).Value = smena_HDG_ramnalka_prv_red;
                        sheetIzlez.Cell(2, 18).Value = smena_PPG_ramnalka_prv_red;
                        preth_den_ramnalka_prv_red = stok_HDG_ramnalka_prv_red;
                        stok_HDG_ramnalka_prv_red = (double)(preth_den_ramnalka_prv_red - (155 * 0.98));
                        sheetIzlez.Cell(2, 15).Value = stok_HDG_ramnalka_prv_red;
                        sheetIzlez.Cell(2, 16).Value = stok_PPG_ramnalka_prv_red;
                        goto sledna_smena_ramnalka;

                    }
                    else
                    {
                        sheetIzlez.Cell(2, 15).Value = stok_HDG_ramnalka_prv_red;
                        sheetIzlez.Cell(2, 16).Value = stok_PPG_ramnalka_prv_red;
                        sheetIzlez.Cell(2, 17).Value = smena_HDG_ramnalka_prv_red;
                        sheetIzlez.Cell(2, 18).Value = smena_PPG_ramnalka_prv_red;
                        goto sleden_red_ramnalka;
                    }


                }
                else if (stok_PPG_ramnalka_prv_red >= stok_HDG_ramnalka_prv_red)
                {
                    double preth_den_ramnalka_PPG_proverka = stok_PPG_ramnalka_prv_red;
                    double stok_PPG_ramnalka_proverka = (double)(preth_den_ramnalka_PPG_proverka - (155 * 0.985));

                    if (stok_PPG_ramnalka_proverka > 0)
                    {
                        smena_PPG_ramnalka_prv_red++;
                        vkupno_smeni_prv_red_ramnalka++;
                        sheetIzlez.Cell(2, 18).Value = smena_PPG_ramnalka_prv_red;
                        sheetIzlez.Cell(2, 17).Value = smena_HDG_ramnalka_prv_red;
                        preth_den_ramnalka_prv_red = stok_PPG_ramnalka_prv_red;
                        stok_PPG_ramnalka_prv_red = (double)(preth_den_ramnalka_prv_red - (155 * 0.985));
                        sheetIzlez.Cell(2, 16).Value = stok_PPG_ramnalka_prv_red;
                        sheetIzlez.Cell(2, 15).Value = stok_HDG_ramnalka_prv_red;
                        goto sledna_smena_ramnalka;
                    }

                    else
                    {
                        sheetIzlez.Cell(2, 15).Value = stok_HDG_ramnalka_prv_red;
                        sheetIzlez.Cell(2, 16).Value = stok_PPG_ramnalka_prv_red;
                        sheetIzlez.Cell(2, 17).Value = smena_HDG_ramnalka_prv_red;
                        sheetIzlez.Cell(2, 18).Value = smena_PPG_ramnalka_prv_red;
                        goto sleden_red_ramnalka;
                    }

                }

            }


        sleden_red_ramnalka:
            // Januari
            stok_smeni_ramnalka(PrvDenMesec(1) + 1, PoslDenMesec(1, 31), sheetIzlez, Properties.Settings.Default.RHDG_januari, Properties.Settings.Default.RPPG_januari, 1);
            //Fevruari
            stok_smeni_ramnalka(PrvDenMesec(2), poslDenFev, sheetIzlez, Properties.Settings.Default.RHDG_fevruari, Properties.Settings.Default.RPPG_fevruari, 2);
            //Mart
            stok_smeni_ramnalka(PrvDenMesec(3), PoslDenMesec(3, 31), sheetIzlez, Properties.Settings.Default.RHDG_mart, Properties.Settings.Default.RPPG_mart, 3);
            //April
            stok_smeni_ramnalka(PrvDenMesec(4), PoslDenMesec(4, 30), sheetIzlez, Properties.Settings.Default.RHDG_april, Properties.Settings.Default.RPPG_april, 4);
            //Maj
            stok_smeni_ramnalka(PrvDenMesec(5), PoslDenMesec(5, 31), sheetIzlez, Properties.Settings.Default.RHDG_maj, Properties.Settings.Default.RPPG_maj, 5);
            //Juni
            stok_smeni_ramnalka(PrvDenMesec(6), PoslDenMesec(6, 30), sheetIzlez, Properties.Settings.Default.RHDG_juni, Properties.Settings.Default.RPPG_juni, 6);
            //Juli
            stok_smeni_ramnalka(PrvDenMesec(7), PoslDenMesec(7, 31), sheetIzlez, Properties.Settings.Default.RHDG_juli, Properties.Settings.Default.RPPG_juli, 7);
            //Avgust
            stok_smeni_ramnalka(PrvDenMesec(8), PoslDenMesec(8, 31), sheetIzlez, Properties.Settings.Default.RHDG_avgust, Properties.Settings.Default.RPPG_avgust, 8);
            //Septemvri
            stok_smeni_ramnalka(PrvDenMesec(9), PoslDenMesec(9, 30), sheetIzlez, Properties.Settings.Default.RHDG_septemvri, Properties.Settings.Default.RPPG_septemvri, 9);
            //Oktomvri
            stok_smeni_ramnalka(PrvDenMesec(10), PoslDenMesec(10, 31), sheetIzlez, Properties.Settings.Default.RHDG_oktomvri, Properties.Settings.Default.RPPG_oktomvri, 10);
            //Noemvri
            stok_smeni_ramnalka(PrvDenMesec(11), PoslDenMesec(11, 30), sheetIzlez, Properties.Settings.Default.RHDG_noemvri, Properties.Settings.Default.RPPG_noemvri, 11);
            //Dekemvri
            stok_smeni_ramnalka(PrvDenMesec(12), PoslDenMesec(12, 31), sheetIzlez, Properties.Settings.Default.RHDG_dekemvri, Properties.Settings.Default.RPPG_dekemvri, 12);

            //Vkupno proizvodstvo ramnalka

            for (int q = 2; q <= sheetIzlez.NotEmptyRowMax; q++)
            {
                double proizv_ramnalka = (double)(sheetIzlez.Cell(q, 17).ValueAsInteger * 155 * 0.98 + sheetIzlez.Cell(q, 18).ValueAsInteger * 155 * 0.985);
                sheetIzlez.Cell(q, 19).Value = proizv_ramnalka;

                sheetIzlez.Cell(q, 19).FillPatternForeColor = Color.LightGreen;
                sheetIzlez.Cell(q, 19).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(q, 19).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(q, 19).AlignmentVertical = AlignmentVertical.Centered;
            }

            // Bold brojki kade shto ima smeni za Pocinkalna, Dresiren i Ramnalka
            for (int r = 2; r <= denovi_godina + 1; r++)
            {
                sheetIzlez.Cell(r, 1).Font = new Font("Calibri", 12, FontStyle.Bold);
                sheetIzlez.Cell(r, 2).Font = new Font("Calibri", 12, FontStyle.Bold);
                if (sheetIzlez.Cell(r, 7).ValueAsInteger != 0)
                {
                    sheetIzlez.Cell(r, 7).Font = new Font("calibri", 12, FontStyle.Bold);
                }
                if (sheetIzlez.Cell(r, 8).ValueAsInteger != 0)
                {
                    sheetIzlez.Cell(r, 8).Font = new Font("Calibri", 12, FontStyle.Bold);
                }
                if (sheetIzlez.Cell(r, 12).ValueAsInteger != 0)
                {
                    sheetIzlez.Cell(r, 12).Font = new Font("Calibri", 12, FontStyle.Bold);
                }
                if (sheetIzlez.Cell(r, 13).ValueAsInteger != 0)
                {
                    sheetIzlez.Cell(r, 13).Font = new Font("Calibri", 12, FontStyle.Bold);
                }
                if (sheetIzlez.Cell(r, 17).ValueAsInteger != 0)
                {
                    sheetIzlez.Cell(r, 17).Font = new Font("Calibri", 12, FontStyle.Bold);
                }

                if (sheetIzlez.Cell(r, 18).ValueAsInteger != 0)
                {
                    sheetIzlez.Cell(r, 18).Font = new Font("Calibri", 12, FontStyle.Bold);
                }
            }

            //Plastika

            sheetIzlez.Range("U1:X1").Merge();
            sheetIzlez.Cell("U1").FillPatternForeColor = Color.LightGray;
            sheetIzlez.Cell("U1").FillPattern = PatternStyle.Solid;
            sheetIzlez.Cell("U1").AlignmentHorizontal = AlignmentHorizontal.Centered;
            sheetIzlez.Cell("U1").AlignmentVertical = AlignmentVertical.Centered;
            sheetIzlez.Cell("U1").Font = new Font("Calibri", 15, FontStyle.Bold);
            sheetIzlez.Cell("U1").Value = "Пластификација";

            sheetIzlez.Cell("U2").Value = "Stok пред пластификација";
            sheetIzlez.Cell("V2").Value = "Stok на пластифициран лим пред пластификација";
            sheetIzlez.Cell("W2").Value = "Број на смени на пластификација";
            sheetIzlez.Cell("X2").Value = "Вкупно производство на пластификација";
            for (int x = 20; x <= 23; x++)
            {
                sheetIzlez.Cell(1, x).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(1, x).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(1, x).Font = new Font("Calibri", 12, FontStyle.Bold);
                sheetIzlez.Cell(1, x).FillPatternForeColor = Color.Yellow;
                sheetIzlez.Cell(1, x).FillPattern = PatternStyle.Solid;
            }

            sheetIzlez.Cell(2, 22).FillPatternForeColor = Color.LightSalmon;
            sheetIzlez.Cell(2, 22).FillPattern = PatternStyle.Solid;
            sheetIzlez.Cell(2, 22).Font = new Font("Calibri", 12, FontStyle.Bold);
            sheetIzlez.Cell(2, 22).AlignmentHorizontal = AlignmentHorizontal.Centered;
            sheetIzlez.Cell(2, 22).AlignmentVertical = AlignmentVertical.Centered;


            double stok_plastika_default = 2000;
            double preth_vred_plastika;
            double stok_plastika = (double)(stok_plastika_default + (sheetIzlez.Cell(2, 18).ValueAsInteger * 155 * 0.985));

            int vk_smeni_plastika = 1;
            int smena_plastika = 0;




            while (vk_smeni_plastika < 4)
            {
                preth_vred_plastika = stok_plastika;
                stok_plastika = (double)(preth_vred_plastika - (1 * 71 * 0.99));
                smena_plastika++;
                vk_smeni_plastika++;
                sheetIzlez.Cell(2, 20).Value = stok_plastika;
                sheetIzlez.Cell(2, 22).Value = smena_plastika;
            }

            double stok_plastificiran_pred_plastifikacija;
            stok_plastificiran_pred_plastifikacija = (double)(stok_plastika + sheetIzlez.Cell(2, 16).ValueAsDouble + sheetIzlez.Cell(2, 11).ValueAsDouble);
            sheetIzlez.Cell(2, 21).Value = stok_plastificiran_pred_plastifikacija;

            // Platika za januari
            stok_smeni_plastika(PrvDenMesec(1) + 1, PoslDenMesec(1, 31), sheetIzlez, Properties.Settings.Default.PlasPPG_januari, 1);
            //Plastika za fevruari
            stok_smeni_plastika(PrvDenMesec(2), poslDenFev, sheetIzlez, Properties.Settings.Default.PlasPPG_fevruari, 2);
            //Plastika za mart
            stok_smeni_plastika(PrvDenMesec(3), PoslDenMesec(3, 31), sheetIzlez, Properties.Settings.Default.PlasPPG_mart, 3);
            //Plastika za april
            stok_smeni_plastika(PrvDenMesec(4), PoslDenMesec(4, 30), sheetIzlez, Properties.Settings.Default.PlasPPG_april, 4);
            //Plastika za maj
            stok_smeni_plastika(PrvDenMesec(5), PoslDenMesec(5, 31), sheetIzlez, Properties.Settings.Default.PlasPPG_maj, 5);
            //Plastika za juni
            stok_smeni_plastika(PrvDenMesec(6), PoslDenMesec(6, 30), sheetIzlez, Properties.Settings.Default.PlasPPG_juni, 6);
            //Plastika za juli
            stok_smeni_plastika(PrvDenMesec(7), PoslDenMesec(7, 31), sheetIzlez, Properties.Settings.Default.PlasPPG_juli, 7);
            //Plastika za avgust
            stok_smeni_plastika(PrvDenMesec(8), PoslDenMesec(8, 31), sheetIzlez, Properties.Settings.Default.PlasPPG_avgust, 8);
            //Plastika za septemvri
            stok_smeni_plastika(PrvDenMesec(9), PoslDenMesec(9, 30), sheetIzlez, Properties.Settings.Default.PlasPPG_septemvri, 9);
            //Plastika za oktomvri
            stok_smeni_plastika(PrvDenMesec(10), PoslDenMesec(10, 31), sheetIzlez, Properties.Settings.Default.PlasPPG_oktomvri, 10);
            //Plastika za noemvri
            stok_smeni_plastika(PrvDenMesec(11), PoslDenMesec(11, 30), sheetIzlez, Properties.Settings.Default.PlasPPG_noemvri, 11);
            //Plastika za dekemvri
            stok_smeni_plastika(PrvDenMesec(12), PoslDenMesec(12, 31), sheetIzlez, Properties.Settings.Default.PlasPPG_dekemvri, 12);

            double vk_proiz_plastika;

            for (int p = 2; p <= denovi_godina + 1; p++)
            {
                sheetIzlez.Cell(p, 20).Font = new Font("Calibri", 12);
                sheetIzlez.Cell(p, 21).Font = new Font("Calibri", 12);
                sheetIzlez.Cell(p, 21).AlignmentHorizontal = AlignmentHorizontal.Right;
                sheetIzlez.Cell(p, 20).AlignmentHorizontal = AlignmentHorizontal.Right;



                vk_proiz_plastika = (double)(sheetIzlez.Cell(p, 22).ValueAsInteger * 71 * 0.99);
                sheetIzlez.Cell(p, 23).Value = vk_proiz_plastika;
                sheetIzlez.Cell(p, 23).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(p, 23).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(p, 23).FillPatternForeColor = Color.LightGreen;
                sheetIzlez.Cell(p, 23).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(p, 23).Font = new Font("Calibri", 12);

            }



            //NOZHICA

            sheetIzlez.Range("Y1:AC1").Merge();
            sheetIzlez.Cell("Y1").Value = "Ножица";
            sheetIzlez.Cell("Y1").BottomBorderStyle = LineStyle.Thin;
            sheetIzlez.Cell("Y1").TopBorderStyle = LineStyle.Thin;
            sheetIzlez.Cell("Y1").LeftBorderStyle = LineStyle.Thin;
            sheetIzlez.Cell("Y1").RightBorderStyle = LineStyle.Thin;
            sheetIzlez.Cell("Y1").FillPatternForeColor = Color.LightGray;
            sheetIzlez.Cell("Y1").FillPattern = PatternStyle.Solid;
            sheetIzlez.Cell("Y1").Font = new Font("Calibri", 15, FontStyle.Bold);
            sheetIzlez.Cell("Y1").AlignmentHorizontal = AlignmentHorizontal.Centered;
            sheetIzlez.Cell("Y1").AlignmentVertical = AlignmentVertical.Centered;
            sheetIzlez.Cell(1, 24).Value = "Stok пред ножица за HDG";
            sheetIzlez.Cell(1, 25).Value = "Stok пред ножица пред PPG";
            sheetIzlez.Cell(1, 26).Value = "Број на смени на ножица за HDG";
            sheetIzlez.Cell(1, 27).Value = "Број на смени на ножица за PPG";
            sheetIzlez.Cell(1, 28).Value = "Количина предадена во магацин";
            for (int i = 24; i <= 28; i++)
            {
                sheetIzlez.Cell(1, i).Font = new Font("Calibri", 12, FontStyle.Bold);
                sheetIzlez.Cell(1, i).FillPatternForeColor = Color.Yellow;
                sheetIzlez.Cell(1, i).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(1, i).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(1, i).AlignmentVertical = AlignmentVertical.Centered;
            }

            //Prv red nozhica

            double nozica_PPG_default = 0;
            double nozica_HDG_default = 0;
            double nozica_HDG_stok_prv_den = (double)(nozica_HDG_default + sheetIzlez.Cell(2, 7).ValueAsInteger * 160 * 1.002 * 0.6 + sheetIzlez.Cell(2, 12).ValueAsInteger * 180 * 0.959 + sheetIzlez.Cell(2, 17).ValueAsInteger * 155 * 0.98);
            double nozica_PPG_stok_prv_den = (double)(nozica_PPG_default + sheetIzlez.Cell(2, 23).ValueAsDouble);
            int vkupno_smeni_nozica = 1;
            int nozica_HDG_smeni_prv_den = 0;
            int nozica_PPG_smeni_prv_den = 0;
            double preth_vred_prv_den_nozica;

            sheetIzlez.Cell(2, 26).FillPatternForeColor = Color.LightSalmon;
            sheetIzlez.Cell(2, 26).FillPattern = PatternStyle.Solid;
            sheetIzlez.Cell(2, 27).FillPatternForeColor = Color.LightSalmon;
            sheetIzlez.Cell(2, 27).FillPattern = PatternStyle.Solid;
            sheetIzlez.Cell(2, 26).AlignmentVertical = AlignmentVertical.Centered;
            sheetIzlez.Cell(2, 26).AlignmentHorizontal = AlignmentHorizontal.Centered;
            sheetIzlez.Cell(2, 27).AlignmentVertical = AlignmentVertical.Centered;
            sheetIzlez.Cell(2, 27).AlignmentHorizontal = AlignmentHorizontal.Centered;
            sheetIzlez.Cell(2, 24).AlignmentHorizontal = AlignmentHorizontal.Right;
            sheetIzlez.Cell(2, 25).AlignmentHorizontal = AlignmentHorizontal.Right;
            sheetIzlez.Cell(2, 27).Font = new Font("Calibri", 12);
            sheetIzlez.Cell(2, 26).Font = new Font("Calibri", 12);
            sheetIzlez.Cell(2, 24).Font = new Font("Calibri", 12);
            sheetIzlez.Cell(2, 25).Font = new Font("Calibri", 12);
            sheetIzlez.Cell(2, 25).Font = new Font("Calibri", 12);
            sheetIzlez.Cell(2, 28).Font = new Font("Calibri", 12);


        sledna_smena_nozica:
            while (vkupno_smeni_nozica < 4)
            {
                if (nozica_HDG_stok_prv_den > nozica_PPG_stok_prv_den)
                {
                    double nozica_HDG_preth_vred_proverka = nozica_HDG_stok_prv_den;
                    double nozica_HDG_stok_proverka_prv_den = (double)(nozica_HDG_preth_vred_proverka - 310);

                    if (nozica_HDG_stok_proverka_prv_den > 0)
                    {
                        preth_vred_prv_den_nozica = nozica_HDG_stok_prv_den;
                        nozica_HDG_stok_prv_den = (double)(preth_vred_prv_den_nozica - 310);
                        vkupno_smeni_nozica++;
                        nozica_HDG_smeni_prv_den++;
                        sheetIzlez.Cell(2, 24).Value = nozica_HDG_stok_prv_den;
                        sheetIzlez.Cell(2, 25).Value = nozica_PPG_stok_prv_den;
                        sheetIzlez.Cell(2, 26).Value = nozica_HDG_smeni_prv_den;
                        sheetIzlez.Cell(2, 27).Value = nozica_PPG_smeni_prv_den;
                        goto sledna_smena_nozica;
                    }
                    else
                    {
                        vkupno_smeni_nozica++;
                        sheetIzlez.Cell(2, 24).Value = nozica_HDG_stok_prv_den;
                        sheetIzlez.Cell(2, 25).Value = nozica_PPG_stok_prv_den;
                        sheetIzlez.Cell(2, 26).Value = nozica_HDG_smeni_prv_den;
                        sheetIzlez.Cell(2, 27).Value = nozica_PPG_smeni_prv_den;
                        goto sleden_red_nozica;
                    }
                }
                else if (nozica_PPG_stok_prv_den >= nozica_HDG_stok_prv_den)
                {
                    double nozica_PPG_preth_vred_proverka = nozica_PPG_stok_prv_den;
                    double nozica_PPG_stok_proverka_prv_den = (double)(nozica_PPG_preth_vred_proverka - 310);

                    if (nozica_PPG_stok_proverka_prv_den > 0)
                    {
                        preth_vred_prv_den_nozica = nozica_PPG_stok_prv_den;
                        nozica_PPG_stok_prv_den = (double)(preth_vred_prv_den_nozica - 310);
                        vkupno_smeni_nozica++;
                        nozica_PPG_smeni_prv_den++;
                        nozica_HDG_smeni_prv_den++;
                        sheetIzlez.Cell(2, 24).Value = nozica_HDG_stok_prv_den;
                        sheetIzlez.Cell(2, 25).Value = nozica_PPG_stok_prv_den;
                        sheetIzlez.Cell(2, 26).Value = nozica_HDG_smeni_prv_den;
                        sheetIzlez.Cell(2, 27).Value = nozica_PPG_smeni_prv_den;
                        goto sledna_smena_nozica;
                    }
                    else
                    {
                        vkupno_smeni_nozica++;
                        sheetIzlez.Cell(2, 24).Value = nozica_HDG_stok_prv_den;
                        sheetIzlez.Cell(2, 25).Value = nozica_PPG_stok_prv_den;
                        sheetIzlez.Cell(2, 26).Value = nozica_HDG_smeni_prv_den;
                        sheetIzlez.Cell(2, 27).Value = nozica_PPG_smeni_prv_den;
                        goto sleden_red_nozica;
                    }
                }
            }

        sleden_red_nozica:
            //Januari nozhica
            stok_smeni_nozica(PrvDenMesec(1) + 1, PoslDenMesec(1, 31), sheetIzlez, Properties.Settings.Default.NHDG_januari, Properties.Settings.Default.NPPG_januari, 1);
            //Fevrurari nozhica
            stok_smeni_nozica(PrvDenMesec(2), poslDenFev, sheetIzlez, Properties.Settings.Default.NHDG_fevruari, Properties.Settings.Default.NPPG_fevruari, 2);
            //Mart nozhica
            stok_smeni_nozica(PrvDenMesec(3), PoslDenMesec(3, 31), sheetIzlez, Properties.Settings.Default.NHDG_mart, Properties.Settings.Default.NPPG_mart, 3);
            //April nozhica
            stok_smeni_nozica(PrvDenMesec(4), PoslDenMesec(4, 30), sheetIzlez, Properties.Settings.Default.NHDG_april, Properties.Settings.Default.NPPG_april, 4);
            //Maj nozhica
            stok_smeni_nozica(PrvDenMesec(5), PoslDenMesec(5, 31), sheetIzlez, Properties.Settings.Default.NHDG_maj, Properties.Settings.Default.NPPG_maj, 5);
            //Juni nozhica
            stok_smeni_nozica(PrvDenMesec(6), PoslDenMesec(6, 30), sheetIzlez, Properties.Settings.Default.NHDG_juni, Properties.Settings.Default.NPPG_juni, 6);
            //Juli nozhica
            stok_smeni_nozica(PrvDenMesec(7), PoslDenMesec(7, 31), sheetIzlez, Properties.Settings.Default.NHDG_juli, Properties.Settings.Default.NPPG_juli, 7);
            //Avgust nozhica
            stok_smeni_nozica(PrvDenMesec(8), PoslDenMesec(8, 31), sheetIzlez, Properties.Settings.Default.NHDG_avgust, Properties.Settings.Default.NPPG_avgust, 8);
            //Septemvri nozhica
            stok_smeni_nozica(PrvDenMesec(9), PoslDenMesec(9, 30), sheetIzlez, Properties.Settings.Default.NHDG_septemvri, Properties.Settings.Default.NPPG_septemvri, 9);
            //Oktomvri nozhica
            stok_smeni_nozica(PrvDenMesec(10), PoslDenMesec(10, 31), sheetIzlez, Properties.Settings.Default.NHDG_oktomvri, Properties.Settings.Default.NPPG_oktomvri, 10);
            //Noemvri nozhica
            stok_smeni_nozica(PrvDenMesec(11), PoslDenMesec(11, 30), sheetIzlez, Properties.Settings.Default.NHDG_noemvri, Properties.Settings.Default.NPPG_noemvri, 11);
            //Dekemvri nozhica
            stok_smeni_nozica(PrvDenMesec(12), PoslDenMesec(12, 31), sheetIzlez, Properties.Settings.Default.NHDG_dekemvri, Properties.Settings.Default.NPPG_dekemvri, 12);

            // KOlichina predadena vo magacin
            double kolichina_maagacin_nozica = 0;
            for (int i = 2; i <= denovi_godina + 1; i++)
            {
                kolichina_maagacin_nozica = (double)(sheetIzlez.Cell(i, 26).ValueAsInteger * 310 + sheetIzlez.Cell(i, 27).ValueAsInteger * 310);

                sheetIzlez.Cell(i, 28).Value = kolichina_maagacin_nozica;
                sheetIzlez.Cell(i, 28).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(i, 28).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(i, 28).FillPatternForeColor = Color.LightGreen;
                sheetIzlez.Cell(i, 28).FillPattern = PatternStyle.Solid;
            }

            // Bold brojki kade shto ima smena NOZHICA
            for (int i = 2; i <= denovi_godina + 1; i++)
            {
                if (sheetIzlez.Cell(i, 26).ValueAsInteger != 0)
                    sheetIzlez.Cell(i, 26).Font = new Font("Calibri", 12, FontStyle.Bold);

                if (sheetIzlez.Cell(i, 27).ValueAsInteger != 0)
                    sheetIzlez.Cell(i, 27).Font = new Font("Calibri", 12, FontStyle.Bold);
            }


            //OTPREMA
            sheetIzlez.Range("AD1:AH1").Merge();
            sheetIzlez.Cell("AD1").Value = "Отпрема";
            sheetIzlez.Cell("AD1").AlignmentHorizontal = AlignmentHorizontal.Centered;
            sheetIzlez.Cell("AD1").AlignmentVertical = AlignmentVertical.Centered;
            sheetIzlez.Cell("AD1").Font = new Font("Calibri", 15, FontStyle.Bold);
            sheetIzlez.Cell("AD1").FillPatternForeColor = Color.LightGray;
            sheetIzlez.Cell("AD1").FillPattern = PatternStyle.Solid;
            sheetIzlez.Cell(1, 29).Value = "Stok во магацин за HDG";
            sheetIzlez.Cell(1, 30).Value = "Stok во магацин за PPG";
            sheetIzlez.Cell(1, 31).Value = "Број на смени за отпремање на HDG";
            sheetIzlez.Cell(1, 32).Value = "Број на смени за отпремање на PPG";
            sheetIzlez.Cell(1, 33).Value = "Испорачан материјал";

            for (int o = 29; o <= 33; o++)
            {
                sheetIzlez.Cell(1, o).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(1, o).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(1, o).FillPatternForeColor = Color.Yellow;
                sheetIzlez.Cell(1, o).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(1, o).Font = new Font("Calibri", 12, FontStyle.Bold);
            }

            //Prv red otprema

            double otprema_PPG_default = 2500;
            double otprema_HDG_default = 1500;
            double otprema_HDG_stok_prv_den = (double)(otprema_HDG_default + sheetIzlez.Cell(2, 26).ValueAsInteger * 310);
            double otprema_PPG_stok_prv_den = (double)(otprema_PPG_default + sheetIzlez.Cell(2, 27).ValueAsInteger * 310);
            int vkupno_smeni_otprema = 1;
            int otprema_HDG_smeni_prv_den = 0;
            int otprema_PPG_smeni_prv_den = 0;
            double preth_vred_prv_den_otprema;

            sheetIzlez.Cell(2, 31).FillPatternForeColor = Color.LightSalmon;
            sheetIzlez.Cell(2, 31).FillPattern = PatternStyle.Solid;
            sheetIzlez.Cell(2, 32).FillPatternForeColor = Color.LightSalmon;
            sheetIzlez.Cell(2, 32).FillPattern = PatternStyle.Solid;
            sheetIzlez.Cell(2, 31).AlignmentVertical = AlignmentVertical.Centered;
            sheetIzlez.Cell(2, 31).AlignmentHorizontal = AlignmentHorizontal.Centered;
            sheetIzlez.Cell(2, 32).AlignmentVertical = AlignmentVertical.Centered;
            sheetIzlez.Cell(2, 32).AlignmentHorizontal = AlignmentHorizontal.Centered;
            sheetIzlez.Cell(2, 29).AlignmentHorizontal = AlignmentHorizontal.Right;
            sheetIzlez.Cell(2, 30).AlignmentHorizontal = AlignmentHorizontal.Right;
            sheetIzlez.Cell(2, 29).Font = new Font("Calibri", 12);
            sheetIzlez.Cell(2, 30).Font = new Font("Calibri", 12);
            sheetIzlez.Cell(2, 31).Font = new Font("Calibri", 12);
            sheetIzlez.Cell(2, 32).Font = new Font("Calibri", 12);



        sledna_smena_otprema:
            while (vkupno_smeni_otprema < 4)
            {
                if ((otprema_HDG_stok_prv_den) - 1500 > (otprema_PPG_stok_prv_den - 2500))
                {
                    double otprema_HDG_preth_vred_proverka = otprema_HDG_stok_prv_den;
                    double otprema_HDG_stok_proverka_prv_den = (double)(otprema_HDG_preth_vred_proverka - 310);

                    if (otprema_HDG_stok_proverka_prv_den >= 1500)
                    {
                        preth_vred_prv_den_otprema = otprema_HDG_stok_prv_den;
                        otprema_HDG_stok_prv_den = (double)(preth_vred_prv_den_otprema - 310);
                        vkupno_smeni_otprema++;
                        otprema_HDG_smeni_prv_den++;
                        sheetIzlez.Cell(2, 29).Value = otprema_HDG_stok_prv_den;

                        sheetIzlez.Cell(2, 31).Value = otprema_HDG_smeni_prv_den;
                        sheetIzlez.Cell(2, 32).Value = otprema_PPG_smeni_prv_den;
                        goto sledna_smena_otprema;
                    }
                    else
                    {

                        sheetIzlez.Cell(2, 29).Value = otprema_HDG_stok_prv_den;

                        sheetIzlez.Cell(2, 31).Value = otprema_HDG_smeni_prv_den;
                        sheetIzlez.Cell(2, 32).Value = otprema_PPG_smeni_prv_den;

                        goto sleden_red_otprema;
                    }
                }
                else if ((otprema_PPG_stok_prv_den - 2500) >= (otprema_HDG_stok_prv_den - 1500))
                {
                    double otprema_PPG_preth_vred_proverka = otprema_PPG_stok_prv_den;
                    double otprema_PPG_stok_proverka_prv_den = (double)(otprema_PPG_preth_vred_proverka - 310);

                    if (otprema_PPG_stok_proverka_prv_den >= 2500)
                    {
                        preth_vred_prv_den_otprema = otprema_PPG_stok_prv_den;
                        otprema_PPG_stok_prv_den = (double)(preth_vred_prv_den_otprema - 310);
                        vkupno_smeni_otprema++;
                        otprema_PPG_smeni_prv_den++;


                        sheetIzlez.Cell(2, 30).Value = otprema_PPG_stok_prv_den;
                        sheetIzlez.Cell(2, 31).Value = otprema_HDG_smeni_prv_den;
                        sheetIzlez.Cell(2, 32).Value = otprema_PPG_smeni_prv_den;
                        goto sledna_smena_otprema;
                    }
                    else
                    {


                        sheetIzlez.Cell(2, 30).Value = otprema_PPG_stok_prv_den;
                        sheetIzlez.Cell(2, 31).Value = otprema_HDG_smeni_prv_den;
                        sheetIzlez.Cell(2, 32).Value = otprema_PPG_smeni_prv_den;


                        goto sleden_red_otprema;
                    }
                }
            }

        sleden_red_otprema:
            //Januari otprema
            stok_smeni_otprema(PrvDenMesec(1) + 1, PoslDenMesec(1, 31), sheetIzlez);
            //Fevruari otprema
            stok_smeni_otprema(PrvDenMesec(2), poslDenFev, sheetIzlez);
            //Mart otprema
            stok_smeni_otprema(PrvDenMesec(3), PoslDenMesec(3, 31), sheetIzlez);
            //April otprema
            stok_smeni_otprema(PrvDenMesec(4), PoslDenMesec(4, 30), sheetIzlez);
            //Maj otprema
            stok_smeni_otprema(PrvDenMesec(5), PoslDenMesec(5, 31), sheetIzlez);
            //Juni otprema
            stok_smeni_otprema(PrvDenMesec(6), PoslDenMesec(6, 30), sheetIzlez);
            //Juli otprema
            stok_smeni_otprema(PrvDenMesec(7), PoslDenMesec(7, 31), sheetIzlez);
            //Avgust otprema
            stok_smeni_otprema(PrvDenMesec(8), PoslDenMesec(8, 31), sheetIzlez);
            //Septemvri otprema
            stok_smeni_otprema(PrvDenMesec(9), PoslDenMesec(9, 30), sheetIzlez);
            //Oktomvri otprema
            stok_smeni_otprema(PrvDenMesec(10), PoslDenMesec(10, 31), sheetIzlez);
            //Noemvri otprema
            stok_smeni_otprema(PrvDenMesec(11), PoslDenMesec(11, 30), sheetIzlez);
            //Dekemvri otprema
            stok_smeni_otprema(PrvDenMesec(12), PoslDenMesec(12, 31), sheetIzlez);

            //Isporachan materijal i bold brojki kade shto ima smena OTPREMA
            double isporachan_materijal_otprema;
            for (int o = 2; o < denovi_godina + 1; o++)
            {
                isporachan_materijal_otprema = sheetIzlez.Cell(o, 31).ValueAsInteger * 310 + sheetIzlez.Cell(o, 32).ValueAsInteger * 310;
                sheetIzlez.Cell(o, 33).Value = isporachan_materijal_otprema;
                sheetIzlez.Cell(o, 33).FillPatternForeColor = Color.LightGreen;
                sheetIzlez.Cell(o, 33).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(o, 33).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(o, 33).Font = new Font("Calibri", 12);

                if (sheetIzlez.Cell(o, 32).ValueAsInteger != 0)
                {
                    sheetIzlez.Cell(o, 32).Font = new Font("Calibri", 12, FontStyle.Bold);

                }
                if (sheetIzlez.Cell(o, 31).ValueAsInteger != 0)
                {
                    sheetIzlez.Cell(o, 31).Font = new Font("Calibri", 12, FontStyle.Bold);

                }
            }

            // WIP 
            sheetIzlez.Range("AI1:AK1").Merge();
            sheetIzlez.Cell("AI1").Value = "WIP";
            sheetIzlez.Cell("AI1").AlignmentHorizontal = AlignmentHorizontal.Centered;
            sheetIzlez.Cell("AI1").AlignmentVertical = AlignmentVertical.Centered;
            sheetIzlez.Cell("AI1").FillPatternForeColor = Color.LightGray;
            sheetIzlez.Cell("AI1").FillPattern = PatternStyle.Solid;
            sheetIzlez.Cell("AI1").Font = new Font("Calibri", 15, FontStyle.Bold);

            sheetIzlez.Cell("AL1").Value = "WH";
            sheetIzlez.Cell("AL1").AlignmentHorizontal = AlignmentHorizontal.Centered;
            sheetIzlez.Cell("AL1").AlignmentVertical = AlignmentVertical.Centered;
            sheetIzlez.Cell("AL1").FillPatternForeColor = Color.LightGray;
            sheetIzlez.Cell("AL1").FillPattern = PatternStyle.Solid;
            sheetIzlez.Cell("AL1").Font = new Font("Calibri", 15, FontStyle.Bold);

            sheetIzlez.Cell(1, 34).Value = "WIP за HDG";
            sheetIzlez.Cell(1, 35).Value = "WIP за PPG";
            sheetIzlez.Cell(1, 36).Value = "Total WIP";
            sheetIzlez.Cell(1, 37).Value = "Total stok за готов производ";
            sheetIzlez.Cell(1, 38).Value = "Total материјал";
            for (int q = 34; q <= 38; q++)
            {
                sheetIzlez.Cell(1, q).AlignmentHorizontal = AlignmentHorizontal.Centered;
                sheetIzlez.Cell(1, q).AlignmentVertical = AlignmentVertical.Centered;
                sheetIzlez.Cell(1, q).Font = new Font("Calibri", 12, FontStyle.Bold);
                sheetIzlez.Cell(1, q).FillPatternForeColor = Color.Yellow;
                sheetIzlez.Cell(1, q).FillPattern = PatternStyle.Solid;
            }



            double WIP_HDG;
            double WIP_PPG;
            double total_WIP;
            double total_stok_gotov_proiz;
            double total_materijal;
            for (int w = 2; w <= denovi_godina + 1; w++)
            {
                WIP_HDG = sheetIzlez.Cell(w, 24).ValueAsDouble + sheetIzlez.Cell(w, 15).ValueAsDouble + sheetIzlez.Cell(w, 10).ValueAsDouble + sheetIzlez.Cell(w, 5).ValueAsDouble;
                sheetIzlez.Cell(w, 34).Value = WIP_HDG;
                WIP_PPG = sheetIzlez.Cell(w, 25).ValueAsDouble + sheetIzlez.Cell(w, 20).ValueAsDouble + sheetIzlez.Cell(w, 16).ValueAsDouble + sheetIzlez.Cell(w, 11).ValueAsDouble + sheetIzlez.Cell(w, 6).ValueAsDouble;
                sheetIzlez.Cell(w, 35).Value = WIP_PPG;
                sheetIzlez.Cell(w, 34).FillPatternForeColor = Color.Khaki;
                sheetIzlez.Cell(w, 34).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(w, 35).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(w, 35).FillPatternForeColor = Color.Khaki;

                total_WIP = WIP_PPG + WIP_HDG;
                sheetIzlez.Cell(w, 36).Value = total_WIP;
                sheetIzlez.Cell(w, 36).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(w, 36).FillPatternForeColor = Color.DarkKhaki;

                total_stok_gotov_proiz = sheetIzlez.Cell(w, 29).ValueAsDouble + sheetIzlez.Cell(w, 30).ValueAsDouble;
                sheetIzlez.Cell(w, 37).Value = total_stok_gotov_proiz;
                sheetIzlez.Cell(w, 37).FillPatternForeColor = Color.Khaki;
                sheetIzlez.Cell(w, 37).FillPattern = PatternStyle.Solid;

                total_materijal = total_WIP + total_stok_gotov_proiz;
                sheetIzlez.Cell(w, 38).Value = total_materijal;
                sheetIzlez.Cell(w, 38).FillPattern = PatternStyle.Solid;
                sheetIzlez.Cell(w, 38).FillPatternForeColor = Color.DarkKhaki;

                for (int k = 34; k <= 38; k++)
                {
                    sheetIzlez.Cell(w, k).AlignmentHorizontal = AlignmentHorizontal.Centered;
                    sheetIzlez.Cell(w, k).AlignmentVertical = AlignmentVertical.Centered;
                    sheetIzlez.Cell(w, k).Font = new Font("Calibri", 12);
                }



            }








            //Borders na site cells

            for (int row = 1; row <= denovi_godina + 1; row++)
            {
                for (int columns = 1; columns <= 38; columns++)
                {
                    sheetIzlez.Cell(row, columns).LeftBorderStyle = LineStyle.Thin;
                    sheetIzlez.Cell(row, columns).RightBorderStyle = LineStyle.Thin;
                    sheetIzlez.Cell(row, columns).TopBorderStyle = LineStyle.Thin;
                    sheetIzlez.Cell(row, columns).BottomBorderStyle = LineStyle.Thin;
                }
            }

            //string userName = Environment.UserName;
            //string timestamp = DateTime.Now.ToString("yyyy-MM-dd");
            //string newFilename = $@"C:\Users\{userName}\OneDrive - GFG Alliance\Desktop\Stefanija\Automated stock managment\Stock_management_{timestamp}.xlsx";


            userName = Environment.UserName;
            string timestamp = DateTime.Now.ToString("yyyy-MM-dd");
            string newFilename = $@"C:\Users\{userName}\OneDrive - GFG Alliance\Desktop\Automated Stock Management\Stock_management_{timestamp}.xlsx";

            izlez.SaveAs(newFilename);
            izlez.Dispose();

        }





    }


}

