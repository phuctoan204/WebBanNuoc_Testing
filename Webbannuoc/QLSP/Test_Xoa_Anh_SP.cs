using NUnit.Framework;
using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium.Support.UI;
using System;
using System.Threading;
using Excel = Microsoft.Office.Interop.Excel;   
using SeleniumExtras.WaitHelpers;

namespace Webbannuoc
{
    [TestFixture]
    public class Test_Xoa_Anh_SP : Test_Base
    {
        [Test]
        public void Test_Xoa_Anh_SP_01()
        {
            try
            {
                // Tìm kiếm sản phẩm "Nước Biwasa 20l"
                dataSheet = workBook.Sheets[2];
                xlRange = dataSheet.UsedRange;
                string tenSP = xlRange.Cells[10, 2].Value.ToString();
                dr.FindElement(By.Id("searchText")).SendKeys(tenSP);
                dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                Thread.Sleep(2000);
                //  Click vào hình ảnh sản phẩm để chỉnh sửa
                dr.FindElement(By.XPath("//img[@class='imgproduct']")).Click();
                Thread.Sleep(3000);
                dataSheet = workBook.Sheets[3];
                xlRange = dataSheet.UsedRange;
                LogResult(50, "Ok", "Pass");
                dr.SwitchTo().Frame(dr.FindElement(By.TagName("iframe")));
                //Click vào nút xóa
                string imageName = "cay-chanh-day-trai-vang-1.jpg";
                IWebElement deleteButton = dr.FindElement(By.XPath($"//li[.//img[contains(@src, '{imageName}')]]//i[@class='fa fa-trash']"));
                // Click vào nút xóa
                deleteButton.Click();
                Thread.Sleep(2000);
                //Click xác nhận xóa
                dr.SwitchTo().Alert().Accept();
                LogResult(52, "Ok", "Pass");
                Thread.Sleep(2000);
                dr.Navigate().Refresh();
                //Click vào hình ảnh
                dr.FindElement(By.XPath("//img[@class='imgproduct']")).Click();
                WebDriverWait wait1 = new WebDriverWait(dr, TimeSpan.FromSeconds(10));
                bool isImageNotExist = wait1.Until(ExpectedConditions.InvisibilityOfElementLocated(By.XPath("//img[contains(@src, 'cay-chanh-day-trai-vang-1.jpg')]")));
                Assert.That(isImageNotExist, Is.True, " Hình ảnh vẫn còn trên trang.");
                LogResult(54, "Ok", "Pass");
                dr.Navigate().GoToUrl("https://localhost:44375/");
                dr.FindElement(By.XPath("//a[normalize-space()='']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).SendKeys(tenSP);
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//button[@id='button-addon2']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(2000);
                dr.FindElement(By.XPath("//a[contains(text(),'" + tenSP + "')]")).Click();
                LogResult(56, "Ok", "Pass");
                WebDriverWait wait2 = new WebDriverWait(dr, TimeSpan.FromSeconds(10));
                bool isImage2NotExist = wait2.Until(ExpectedConditions.InvisibilityOfElementLocated(By.XPath("//img[contains(@src, 'cay-chanh-day-trai-vang-1.jpg')]")));
                Assert.That(isImage2NotExist, Is.True, " Hình ảnh vẫn còn trên trang.");
                LogResult(57, "Ok", "Pass");
            }
            catch (Exception ex)
            {
                LogResult(57, ex.Message, "Fail");
                Assert.Fail(ex.Message);
            }
        }
    }
}
