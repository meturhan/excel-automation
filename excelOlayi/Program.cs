using System;
using System.Collections.Generic;
using System.Text;
using Excel;
using System.Reflection;

namespace excelOlayi
{
    class Program
    {
        static void Main(string[] args)
        {
            Excel.Application uyg = new Excel.Application(); // excel uygulamas�n� olu�tur
            Excel.Workbook bk; // hanimi� wokbook
            Excel.Worksheet sht; // hanimi� worksheet
            Excel.Range rng; // range nesnesi h�creleri se�memizde bize �nderlik edecek

            Random R = new Random(); // dosya isimleri karga�as�n� �nlemek �zere farkl� kaydederken ihtiyac�m�z olacak rastgele say�

            // a��lacak �al��ma kitab�n� se� , bu dosya bulundu�un klas�r�n i�inde calisma.xls adl� dosya olacak..
            // Missing.Value bir de�er almas�n� istemedi�imiz parametrelerin ilac�,System.Reflection namespace bize bu g�zide nesneyi sa�l�yor.
            bk = (Excel.Workbook) uyg.Workbooks.Open(Environment.CurrentDirectory.ToString()+@"\calisma.xls",Missing.Value,Missing.Value,Missing.Value,Missing.Value,Missing.Value,Missing.Value,Missing.Value,Missing.Value,Missing.Value,Missing.Value,Missing.Value,Missing.Value,Missing.Value,Missing.Value);

            
            sht =(Excel.Worksheet)bk.ActiveSheet; // sht o anki aktif �al��ma sayfam�z

            int fedai; // g�z�n� k�rpmadan her t�rl� aritmetik i�leme girebilecek olan integer fedaimiz.

            rng = sht.get_Range("A1", "A1"); // rng ile A1 den A1 e kadar olan h�creleri se�iyoruz. bu da bize A1 olarak geri d�ner.
            fedai = Convert.ToInt16(rng.Value2.ToString()); // A1 den okudu�umuz de�er �e�itli i�lemlerden ge�erek fedai ye yaz�l�yor.
            rng = sht.get_Range("A2", "A2"); // A2 de gelsin
            fedai += Convert.ToInt16(rng.Value2.ToString()); // A2 den geleni fedainin eski de�eriyle topla ve fedaiye yaz.

            sht.Cells[3, 1] = "=(A1+A2)"; // A3 h�cresine denk gelen yere de bir fonksiyon gitsin

            Console.WriteLine(fedai); // fedai ekrana ��ks�n me�hur olsun

            // saveAs 100.000 parametre alacak diye �ok korktum bi an..
            // �al��ma kitab�n� farkl� kaydettik ki bu da calisma'n�n sonuna random bir say� atanarak yap�ld�.
            bk.SaveAs(Environment.CurrentDirectory.ToString() + @"\calisma"+R.Next(1000).ToString()+".xls",Excel.XlFileFormat.xlWorkbookNormal,Missing.Value,Missing.Value,false,false,Excel.XlSaveAsAccessMode.xlNoChange,Missing.Value,Missing.Value,Missing.Value,Missing.Value,Missing.Value);
            
            Console.ReadKey(); // uygulamay� kapatmak i�in emrimi bekle...
            
            uyg.Quit(); // mutlu son...
         
        }
    }
}

/* Uygulama bir excel dosyas�n� a�ar , A1 ve A2 h�crelerindekileri okur ve bunu toplayarak ekrana yazd�r�r.
   A3 h�cresine de ayn� i�i yapan bir fonksiyon yollar. */
