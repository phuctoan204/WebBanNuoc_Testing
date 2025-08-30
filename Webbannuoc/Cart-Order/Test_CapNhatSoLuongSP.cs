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
    public class Test_CapNhatSoLuongSP : Test_Base3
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

        private double ChuyenDoiTien(string priceText)
        {
            try
            {
                // Loại bỏ tất cả các ký tự không phải số và dấu chấm
                string cleanPrice = Regex.Replace(priceText, @"[^\d.]", "");
                return double.Parse(cleanPrice);
            }
            catch (Exception e)
            {
                Console.WriteLine($"Lỗi khi chuyển đổi giá tiền: {priceText}");
                throw;
            }
        }

        [Test]
        public void Test_CapNhatSoLuongSP_01()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(dr, TimeSpan.FromSeconds(10));

                // Bước 1: Tìm kiếm sản phẩm Nước Aquafina Bình 20l và thêm vào giỏ hàng
                Console.WriteLine("Bước 1: Tìm kiếm và thêm Aquafina Bình 20L vào giỏ hàng");
                dataSheet = workBook.Sheets[5];
                xlRange = dataSheet.UsedRange;
                string tenSP = xlRange.Cells[3, 2].Value.ToString();

                dr.FindElement(By.XPath("//a[normalize-space()='']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).Click();
                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).SendKeys(tenSP);
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//button[@id='button-addon2']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(2000);

                dr.FindElement(By.XPath("//a[contains(text(),'Nước Aquafina Bình 20L')]")).Click();
                IWebElement addToCartButton = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[@class='btnAddToCart']")));
                ((IJavaScriptExecutor)dr).ExecuteScript("arguments[0].scrollIntoView(true);", addToCartButton);
                Thread.Sleep(500);
                addToCartButton.Click();

                // Bước 2: Nhấn vào giỏ hàng kiểm tra đồng thời kiểm tra icon số lượng của giỏ có tăng không
                Console.WriteLine("Bước 2: Kiểm tra giỏ hàng và icon số lượng");
                int soLuongSau = LaySoLuongGioHang();
                Assert.That(soLuongSau, Is.EqualTo(1), "Số lượng giỏ hàng không tăng!");

                IWebElement cartIcon = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//i[@class='fa fa-shopping-cart']")));
                cartIcon.Click();
                Thread.Sleep(2000);
                IWebElement quantityInput = wait.Until(ExpectedConditions.ElementIsVisible(By.XPath("//input[@type='number']")));
                quantityInput.Clear();
                quantityInput.SendKeys("2");

                IWebElement updateButton = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[@class='btn btn-sm btn-success btnUpdate']")));
                updateButton.Click();
                Thread.Sleep(2000);

                // Kiểm tra số lượng và tổng tiền sau cập nhật
                IWebElement totalPriceElement = wait.Until(ExpectedConditions.ElementIsVisible(By.XPath("//th[@id='totalPrice']")));
                string totalPriceAfter = totalPriceElement.Text;
                double totalAfter = ChuyenDoiTien(totalPriceAfter);

                IWebElement priceElement = wait.Until(ExpectedConditions.ElementIsVisible(By.XPath("//td[5]")));
                string productPriceText = priceElement.Text;
                double productPrice = ChuyenDoiTien(productPriceText);

                double expectedTotal = productPrice * 2;
                Assert.That(totalAfter, Is.EqualTo(expectedTotal), "Tổng tiền không khớp sau khi cập nhật số lượng!");
                dataSheet = workBook.Sheets[4];
                xlRange = dataSheet.UsedRange;
                LogResult(29, "Cập nhật số lượng thành công", "Pass");
            }
            catch (Exception e)
            {
                Console.WriteLine($"Lỗi xảy ra: {e.Message}");
                LogResult(29, e.Message, "Fail");
                Assert.Fail(e.Message);
            }
        }
        [Test]
        public void Test_CapNhatSoLuongSP_02()
        {
            try
            {
                WebDriverWait wait = new WebDriverWait(dr, TimeSpan.FromSeconds(10));

                // Bước 1: Tìm kiếm sản phẩm Nước Aquafina Bình 20l và thêm vào giỏ hàng
                Console.WriteLine("Bước 1: Tìm kiếm và thêm Aquafina Bình 20L vào giỏ hàng");
                dataSheet = workBook.Sheets[5];
                xlRange = dataSheet.UsedRange;
                string tenSP = xlRange.Cells[3, 2].Value.ToString();

                dr.FindElement(By.XPath("//a[normalize-space()='']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).Click();
                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).SendKeys(tenSP);
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//button[@id='button-addon2']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(2000);

                dr.FindElement(By.XPath("//a[contains(text(),'Nước Aquafina Bình 20L')]")).Click();
                IWebElement addToCartButton = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[@class='btnAddToCart']")));
                ((IJavaScriptExecutor)dr).ExecuteScript("arguments[0].scrollIntoView(true);", addToCartButton);
                Thread.Sleep(500);
                addToCartButton.Click();

                // Bước 2: Nhấn vào giỏ hàng kiểm tra đồng thời kiểm tra icon số lượng của giỏ có tăng không
                Console.WriteLine("Bước 2: Kiểm tra giỏ hàng và icon số lượng");
                int soLuongSau = LaySoLuongGioHang();
                Assert.That(soLuongSau, Is.EqualTo(1), "Số lượng giỏ hàng không tăng!");

                IWebElement cartIcon = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//i[@class='fa fa-shopping-cart']")));
                cartIcon.Click();
                Thread.Sleep(2000);
                IWebElement quantityInput = wait.Until(ExpectedConditions.ElementIsVisible(By.XPath("//input[@type='number']")));
                quantityInput.Clear();
                quantityInput.SendKeys("-2");

                IWebElement updateButton = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[@class='btn btn-sm btn-success btnUpdate']")));
                updateButton.Click();
                Thread.Sleep(2000);

                // Kiểm tra số lượng và tổng tiền sau cập nhật
                IWebElement totalPriceElement = wait.Until(ExpectedConditions.ElementIsVisible(By.XPath("//th[@id='totalPrice']")));
                string totalPriceAfter = totalPriceElement.Text;
                double totalAfter = ChuyenDoiTien(totalPriceAfter);

                IWebElement priceElement = wait.Until(ExpectedConditions.ElementIsVisible(By.XPath("//td[5]")));
                string productPriceText = priceElement.Text;
                double productPrice = ChuyenDoiTien(productPriceText);

                double expectedTotal = productPrice * 1; // Không thay đổi vì số lượng không hợp lệ
                Assert.That(totalAfter, Is.EqualTo(expectedTotal), "Tổng tiền thay đổi khi nhập số lượng không hợp lệ!");
                dataSheet = workBook.Sheets[4];
                xlRange = dataSheet.UsedRange;
                LogResult(55, "Cập nhật số lượng thất bại như mong đợi", "Pass");
            }
            catch (Exception e)
            {
                Console.WriteLine($"Lỗi xảy ra: {e.Message}");
                LogResult(55, e.Message, "Fail");
                Assert.Fail(e.Message);
            }
        }
    }
}

