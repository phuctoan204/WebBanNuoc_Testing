using NUnit.Framework;
using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium.Support.UI;
using System;
using System.Threading;
using SeleniumExtras.WaitHelpers;
using Microsoft.Office.Interop.Excel;
using System.Text.RegularExpressions;

namespace Webbannuoc.Cart_Order
{
    [TestFixture]
    public class Test_DatHang : Test_Base3
    {
        private int LaySoLuongGioHang()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(dr, TimeSpan.FromSeconds(10));
                IWebElement cartIcon = wait.Until(ExpectedConditions.ElementIsVisible(By.Id("checkout_items")));
                string cartText = cartIcon.Text.Trim();
                return string.IsNullOrEmpty(cartText) ? 0 : int.Parse(cartText);
            }
            catch (NoSuchElementException)
            {
                return 0;
            }
        }

        [Test]
        public void Test_DatHang_01()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(dr, TimeSpan.FromSeconds(10));

                // Đọc dữ liệu từ Excel
                dataSheet = workBook.Sheets[5];
                xlRange = dataSheet.UsedRange;
                string tenSP = xlRange.Cells[3, 2].Value.ToString();

                Console.WriteLine($"Đang tìm kiếm sản phẩm: {tenSP}");

                // Tìm kiếm sản phẩm
                dr.FindElement(By.XPath("//a[normalize-space()='']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).Click();
                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).SendKeys(tenSP);
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//button[@id='button-addon2']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(2000);

                // Lấy số lượng giỏ hàng ban đầu
                int soLuongTruoc = LaySoLuongGioHang();
                Console.WriteLine($"Số lượng giỏ hàng trước khi thêm: {soLuongTruoc}");

                // Thêm sản phẩm vào giỏ hàng
                Console.WriteLine("Đang thêm sản phẩm vào giỏ hàng...");
                dr.FindElement(By.XPath("//a[contains(text(),'Nước Aquafina Bình 20L')]")).Click();
                IWebElement addToCartButton = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[@class='btnAddToCart']")));
                ((IJavaScriptExecutor)dr).ExecuteScript("arguments[0].scrollIntoView(true);", addToCartButton);
                Thread.Sleep(500);
                addToCartButton.Click();

                // Đợi cho đến khi sản phẩm được thêm vào giỏ hàng
                wait.Until(d => LaySoLuongGioHang() > soLuongTruoc);
                Thread.Sleep(2000);

                // Mở giỏ hàng
                Console.WriteLine("Đang mở giỏ hàng...");
                IWebElement cartIcon = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//i[@class='fa fa-shopping-cart']")));
                cartIcon.Click();
                Thread.Sleep(2000);

                // Kiểm tra sản phẩm trong giỏ hàng
                bool sanPhamTonTai = dr.PageSource.Contains(tenSP);
                Console.WriteLine(sanPhamTonTai ? $"Sản phẩm '{tenSP}' có trong giỏ hàng!" : $" Sản phẩm '{tenSP}' KHÔNG có trong giỏ hàng!");
                Assert.That(sanPhamTonTai, Is.True, $"Sản phẩm '{tenSP}' không xuất hiện trong giỏ hàng!");
                dataSheet = workBook.Sheets[4];
                xlRange = dataSheet.UsedRange;
                //Click vào thanh toán
                dr.FindElement(By.XPath("//a[@class='btn btn-success']")).Click();
                dataSheet = workBook.Sheets[5];
                xlRange = dataSheet.UsedRange;
                string tenKH = xlRange.Cells[6, 3].Value.ToString();
                string sdt = xlRange.Cells[6, 4].Value.ToString();
                string diaChi = xlRange.Cells[6, 5].Value.ToString();
                string email = xlRange.Cells[6, 6].Value.ToString();     
                //Nhập thông tin khách hàng
                dr.FindElement(By.Name("CustomerName")).SendKeys(tenKH);
                dr.FindElement(By.Name("Phone")).SendKeys(sdt);
                dr.FindElement(By.Name("Address")).SendKeys(diaChi);
                dr.FindElement(By.Name("Email")).SendKeys(email);
                //Click đặt hàng
                dr.FindElement(By.XPath("//button[@id='btnCheckOut']")).Click();
                Thread.Sleep(10000);
                //Kiểm tra thông báo
                string actualResult = dr.FindElement(By.XPath("//h2[contains(text(),'Bạn đã mua hàng thành công')]")).Text;
                string expectedResult = "Bạn đã mua hàng thành công";
                Assert.That(actualResult, Is.EqualTo(expectedResult), "Bạn đã mua hàng thành công");
                dataSheet = workBook.Sheets[4];
                xlRange = dataSheet.UsedRange;
                LogResult(35, "OK", "Pass");
                //vào tài khoản admin
                dr = new ChromeDriver();
                dr.Url = "https://localhost:44375/admin/account";
                dr.Manage().Window.Maximize();
                Thread.Sleep(3000);

                //Đăng nhập vào tài khoản admin
                dr.FindElement(By.Id("UserName")).SendKeys("admin");
                dr.FindElement(By.Id("passwordField")).SendKeys("123456789");
                dr.FindElement(By.XPath("//button[@type='submit']")).Click();

                //Vào đơn hàng kiểm tra đơn hàng vừa đặt
                dr.FindElement(By.XPath("//p[contains(text(),'Đơn hàng')]")).Click();
                try
                {
                    ele = dr.FindElement(By.XPath("//td[normalize-space()='" + tenKH + "']"));
                    Assert.That(ele.Text, Is.EqualTo(tenKH));
                    Thread.Sleep(1000);
                    ele = dr.FindElement(By.XPath("//td[normalize-space()='" + sdt + "']"));
                    Assert.That(ele.Text, Is.EqualTo(sdt));
                    Thread.Sleep(1000);
                    ele = dr.FindElement(By.XPath("//td[normalize-space()='04/04/2025']"));
                    Assert.That(ele.Text, Is.EqualTo("04/04/2025"));
                    Thread.Sleep(1000);
                    Console.WriteLine("Đơn hàng có tồn tại");
                    dataSheet = workBook.Sheets[4];
                    xlRange = dataSheet.UsedRange;
                    LogResult(39, "Ok", "Pass");
                }
                catch (NoSuchElementException e)
                {
                    Console.WriteLine(e.Message);
                    Console.WriteLine("Không tồn tại đơn hàng này");
                }


            }
            catch (Exception e)
            {
                Console.WriteLine($"Lỗi xảy ra: {e.Message}");
                LogResult(39, e.Message, "Fail");
                Assert.Fail(e.Message);
            }
        }
        [Test]
        public void Test_DatHang_02()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(dr, TimeSpan.FromSeconds(10));

                // Đọc dữ liệu từ Excel
                dataSheet = workBook.Sheets[5];
                xlRange = dataSheet.UsedRange;
                string tenSP = xlRange.Cells[3, 2].Value.ToString();

                Console.WriteLine($"Đang tìm kiếm sản phẩm: {tenSP}");

                // Tìm kiếm sản phẩm
                dr.FindElement(By.XPath("//a[normalize-space()='']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).Click();
                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).SendKeys(tenSP);
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//button[@id='button-addon2']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(2000);

                // Lấy số lượng giỏ hàng ban đầu
                int soLuongTruoc = LaySoLuongGioHang();
                Console.WriteLine($"Số lượng giỏ hàng trước khi thêm: {soLuongTruoc}");

                // Thêm sản phẩm vào giỏ hàng
                Console.WriteLine("Đang thêm sản phẩm vào giỏ hàng...");
                dr.FindElement(By.XPath("//a[contains(text(),'Nước Aquafina Bình 20L')]")).Click();
                IWebElement addToCartButton = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[@class='btnAddToCart']")));
                ((IJavaScriptExecutor)dr).ExecuteScript("arguments[0].scrollIntoView(true);", addToCartButton);
                Thread.Sleep(500);
                addToCartButton.Click();

                // Đợi cho đến khi sản phẩm được thêm vào giỏ hàng
                wait.Until(d => LaySoLuongGioHang() > soLuongTruoc);
                Thread.Sleep(2000);

                // Mở giỏ hàng
                Console.WriteLine("Đang mở giỏ hàng...");
                IWebElement cartIcon = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//i[@class='fa fa-shopping-cart']")));
                cartIcon.Click();
                Thread.Sleep(2000);

                // Kiểm tra sản phẩm trong giỏ hàng
                bool sanPhamTonTai = dr.PageSource.Contains(tenSP);
                Console.WriteLine(sanPhamTonTai ? $"Sản phẩm '{tenSP}' có trong giỏ hàng!" : $" Sản phẩm '{tenSP}' KHÔNG có trong giỏ hàng!");
                Assert.That(sanPhamTonTai, Is.True, $"Sản phẩm '{tenSP}' không xuất hiện trong giỏ hàng!");
                dataSheet = workBook.Sheets[4];
                xlRange = dataSheet.UsedRange;
                //Click vào thanh toán
                dr.FindElement(By.XPath("//a[@class='btn btn-success']")).Click();
                dataSheet = workBook.Sheets[5];
                xlRange = dataSheet.UsedRange;
                string tenKH = xlRange.Cells[6, 3].Value.ToString();
                string sdt = xlRange.Cells[6, 4].Value.ToString();
                string diaChi = xlRange.Cells[6, 5].Value.ToString();
                string email = xlRange.Cells[6, 6].Value.ToString();
                //Nhập thông tin khách hàng
                dr.FindElement(By.Name("Phone")).SendKeys(sdt);
                dr.FindElement(By.Name("Address")).SendKeys(diaChi);
                dr.FindElement(By.Name("Email")).SendKeys(email);
                //Click đặt hàng
                dr.FindElement(By.XPath("//button[@id='btnCheckOut']")).Click();
                Thread.Sleep(10000);
                //Kiểm tra thông báo
                string actualResult = dr.FindElement(By.XPath("//label[@id='CustomerName-error']")).Text;
                string expectedResult = "Bạn khổng để trống trường này";
                Assert.That(actualResult, Is.EqualTo(expectedResult), "Bạn khổng để trống trường này");
                dataSheet = workBook.Sheets[4];
                xlRange = dataSheet.UsedRange;
                LogResult(46, "OK", "Pass");
               


            }
            catch (Exception e)
            {
                Console.WriteLine($"Lỗi xảy ra: {e.Message}");
                LogResult(46, e.Message, "Fail");
                Assert.Fail(e.Message);
            }
        }
    }
}

