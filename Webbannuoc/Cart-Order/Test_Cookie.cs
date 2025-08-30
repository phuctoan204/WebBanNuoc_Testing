using Microsoft.Office.Interop.Excel;
using NUnit.Framework;
using OpenQA.Selenium.Support.UI;
using OpenQA.Selenium;
using SeleniumExtras.WaitHelpers;
using System;
using System.Threading;
using static NUnit.Framework.Constraints.Tolerance;
using OpenQA.Selenium.Chrome;

namespace Webbannuoc.Cart_Order
{
    [TestFixture]
    public class Test_Cookie : Test_Base3
    {
        private int LaySoLuongGioHang()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(dr, TimeSpan.FromSeconds(10));
                IWebElement cartIcon = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("checkout_items")));

                string cartText = cartIcon.Text.Trim();
                if (string.IsNullOrEmpty(cartText))
                {
                    return 0; // Nếu giỏ hàng rỗng, trả về 0
                }

                return int.Parse(cartText);
            }
            catch (NoSuchElementException)
            {
                return 0; // Nếu không tìm thấy phần tử, giỏ hàng đang rỗng
            }
        }

        [Test]
        public void Test_Cookie_ThemSP_01()
        {
            try
            {
                // Khởi tạo WebDriverWait
                WebDriverWait wait = new WebDriverWait(dr, TimeSpan.FromSeconds(10));

                // Đọc dữ liệu từ file Excel
                dataSheet = workBook.Sheets[5];
                xlRange = dataSheet.UsedRange;
                string tenSP = xlRange.Cells[3, 2].Value.ToString();

                Console.WriteLine($" Đang tìm kiếm sản phẩm: {tenSP}");

                // **Tìm kiếm sản phẩm**
                dr.FindElement(By.XPath("//a[normalize-space()='']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).Click();
                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).SendKeys(tenSP);
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//button[@id='button-addon2']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(2000);
                dataSheet = workBook.Sheets[4];
                xlRange = dataSheet.UsedRange;
                // **Thêm sản phẩm vào giỏ hàng**
                Console.WriteLine(" Đang thêm sản phẩm vào giỏ hàng...");
                dr.FindElement(By.XPath("//a[contains(text(),'Nước Aquafina Bình 20L')]")).Click();
                IWebElement addToCartButton = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[@class='btnAddToCart']")));
                ((IJavaScriptExecutor)dr).ExecuteScript("arguments[0].scrollIntoView(true);", addToCartButton);
                Thread.Sleep(500);
                addToCartButton.Click();

                dr.Quit();
                dr = new ChromeDriver();
                dr.Url = "https://localhost:44375";
                dr.Manage().Window.Maximize();
                IWebElement cartIcon = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//i[@class='fa fa-shopping-cart']")));
                cartIcon.Click();
                Thread.Sleep(2000);
                //Kiểm tra xem tên sản phẩm có trong giỏ hàng không**
                bool sanPhamTonTai = dr.PageSource.Contains(tenSP);
                Console.WriteLine(sanPhamTonTai ? $" Sản phẩm '{tenSP}' có trong giỏ hàng!" : $" Sản phẩm '{tenSP}' KHÔNG có trong giỏ hàng!");
                Assert.That(sanPhamTonTai, Is.True, $" Sản phẩm '{tenSP}' không xuất hiện trong giỏ hàng!");

            }
            catch (Exception e)
            {
                Console.WriteLine($" Lỗi xảy ra: {e.Message}");
                LogResult(58, e.Message, "Fail");
                Assert.Fail(e.Message);
            }
        }
    }
}
