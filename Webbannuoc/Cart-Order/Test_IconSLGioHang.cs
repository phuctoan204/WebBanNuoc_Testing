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
    public class Test_IconSLGioHang : Test_Base3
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
        public void Test_IconSL_GioHang_01()
        {
                try
                {
                    WebDriverWait wait = new WebDriverWait(dr, TimeSpan.FromSeconds(20));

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
                dataSheet = workBook.Sheets[4];
                xlRange = dataSheet.UsedRange;
                LogResult(47, "Ok", "Pass");

                // Bước 2: Nhấn vào giỏ hàng kiểm tra đồng thời kiểm tra icon số lượng của giỏ có tăng không
                Console.WriteLine("Bước 2: Kiểm tra giỏ hàng và icon số lượng");
                    int soLuongSau = LaySoLuongGioHang();
                    Assert.That(soLuongSau, Is.EqualTo(1), "Số lượng giỏ hàng không tăng!");

                    IWebElement cartIcon = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//i[@class='fa fa-shopping-cart']")));
                    cartIcon.Click();
                    Thread.Sleep(2000);
                    LogResult(48, "Ok", "Pass");

                    // Bước 3: Thêm 1 sản phẩm khác (Nước Biwawa 20l)
                    Console.WriteLine("Bước 3: Thêm sản phẩm Biwawa 20L");
                    dr.FindElement(By.XPath("//a[normalize-space()='']//i[@class='fa fa-search']")).Click();
                    Thread.Sleep(1000);
                    dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).Clear();
                    dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).SendKeys("Nước Biwasa 20l");
                    Thread.Sleep(1000);
                    dr.FindElement(By.XPath("//button[@id='button-addon2']//i[@class='fa fa-search']")).Click();
                    Thread.Sleep(2000);

                dr.FindElement(By.XPath("//a[contains(text(),'Nước Biwasa 20l')]")).Click();
                    dr.FindElement(By.XPath("//a[@class='btnAddToCart']")).Click();
                LogResult(49, "Ok", "Pass");

                // Bước 4: Nhấn vào giỏ hàng kiểm tra đồng thời kiểm tra icon số lượng của giỏ có tăng không
                Console.WriteLine("Bước 4: Kiểm tra giỏ hàng sau khi thêm sản phẩm thứ 2");
                    soLuongSau = LaySoLuongGioHang();
                    Assert.That(soLuongSau, Is.EqualTo(2), "Số lượng giỏ hàng không tăng!");

                    cartIcon = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//i[@class='fa fa-shopping-cart']")));
                    cartIcon.Click();
                    Thread.Sleep(2000);
                    LogResult(50, "Ok", "Pass");
                dataSheet = workBook.Sheets[5];
                xlRange = dataSheet.UsedRange;
                dr.FindElement(By.XPath("//a[normalize-space()='']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).Click();
                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).SendKeys(tenSP);
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//button[@id='button-addon2']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(2000);
                dr.FindElement(By.XPath("//a[contains(text(),'Nước Aquafina Bình 20L')]")).Click();
                IWebElement addToCartButton1 = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[@class='btnAddToCart']")));
                ((IJavaScriptExecutor)dr).ExecuteScript("arguments[0].scrollIntoView(true);", addToCartButton1);
                Thread.Sleep(500);
                addToCartButton1.Click();
                dataSheet = workBook.Sheets[4];
                xlRange = dataSheet.UsedRange;
                LogResult(51, "Ok", "Pass");
                cartIcon = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//i[@class='fa fa-shopping-cart']")));
                cartIcon.Click();
                Thread.Sleep(2000);
                //Check xem cột số lượng ở sản phẩm nước aquafina có tăng lên là 2 không
                IWebElement aquafinaRow = wait.Until(ExpectedConditions.ElementIsVisible(By.XPath("//a[contains(text(),'Nước Aquafina Bình 20L')]")));
                IWebElement quantityInput = wait.Until(ExpectedConditions.ElementIsVisible(By.XPath("//input[@type='number']")));
                // Bước 4: Lấy giá trị số lượng và kiểm tra
                string quantityValue = quantityInput.GetAttribute("value");
                Assert.That(quantityValue, Is.EqualTo("2"), "Số lượng của Nước Aquafina Bình 20L không đúng!");
                Console.WriteLine("✅ Số lượng Nước Aquafina Bình 20L trong giỏ hàng là 2.");
                soLuongSau = LaySoLuongGioHang();
                Assert.That(soLuongSau, Is.EqualTo(2), "Số lượng giỏ hàng không tăng!");
                LogResult(51, "Ok", "Pass");

            }
                catch (Exception e)
                {
                    Console.WriteLine($"Lỗi xảy ra: {e.Message}");
                    LogResult(33, e.Message, "Fail");
                    Assert.Fail(e.Message);
                }
            }
        }
    }
