using NUnit.Framework;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium;
using System;
using System.Threading;
using Excel = Microsoft.Office.Interop.Excel;

namespace Webbannuoc
{
    [TestFixture]
    public class Test_Base
    {
        public IWebDriver dr;
        public IWebElement ele = null;
        public Excel.Application dataApp; // mo excel app
        public  Excel.Workbook workBook;// mo file excel
        public Excel.Worksheet dataSheet; // mo sheet
        public Excel.Range xlRange; //chi dung phan nhap lieu
        [SetUp]
        public void SetUp()
        {
            //Mở trang web
            dr = new ChromeDriver();
            dr.Url = "https://localhost:44375/Admin/Home";
            dr.Manage().Window.Maximize();
            // Clear data cũ
            dr.FindElement(By.XPath("//input[@id='UserName']")).Clear();
            dr.FindElement(By.XPath("//input[@id='passwordField']")).Clear();
            // Dang nhap
            dr.FindElement(By.XPath("//input[@id='UserName']")).SendKeys("admin");
            dr.FindElement(By.XPath("//input[@id='passwordField']")).SendKeys("123456789");
            // Click vào Sign in
            dr.FindElement(By.XPath("//button[@type='submit']")).Click();

            // Click vào mục quản lý sản phẩm 
            dr.FindElement(By.XPath("//p[contains(text(),'Quản lý sản phẩm')]")).Click();
            Thread.Sleep(1000);
            // Click vào Sản phẩm
            dr.FindElement(By.XPath("//p[contains(text(),'Sản phẩm')]")).Click();

            Thread.Sleep(3000);

            //Mở excel
            dataApp = new Excel.Application();
            workBook = dataApp.Workbooks.Open(@"D:\DBCLPM_DoAn\Webbannuoc\TestCase");
            dataSheet = workBook.Sheets[3];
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
