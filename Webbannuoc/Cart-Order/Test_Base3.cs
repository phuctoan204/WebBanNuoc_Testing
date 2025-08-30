using NUnit.Framework;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium;
using System;
using System.Threading;
using Excel = Microsoft.Office.Interop.Excel;

namespace Webbannuoc.Cart_Order
{
    [TestFixture]
    public class Test_Base3
    {
        public IWebDriver dr;
        public IWebElement ele = null;
        public Excel.Application dataApp; // mo excel app
        public Excel.Workbook workBook;// mo file excel
        public Excel.Worksheet dataSheet; // mo sheet
        public Excel.Range xlRange; //chi dung phan nhap lieu
        [SetUp]
        public void SetUp()
        {
            //Mở trang web
            dr = new ChromeDriver();
            dr.Url = "https://localhost:44375";
            dr.Manage().Window.Maximize();

            //Mở excel
            dataApp = new Excel.Application();
            workBook = dataApp.Workbooks.Open(@"D:\DBCLPM_DoAn\Webbannuoc\TestCase");
            dataSheet = workBook.Sheets[4];
            xlRange = dataSheet.UsedRange;
            Thread.Sleep(5000);
        }
        public void LogResult(int row, string actualResult, string status)
        {
            xlRange.Cells[row, 8] = actualResult;
            xlRange.Cells[row, 9] = status;
        }
        [TearDown]
        public void ClearUp()
        {
            workBook.Save();
            workBook.Close();
            dataApp.Quit();
            dr.Quit();
        }
    }
}
