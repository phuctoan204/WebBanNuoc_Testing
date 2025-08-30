using NUnit.Framework;
using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium.Support.UI;
using System;
using System.Collections.Generic;
using System.Threading;
using Excel = Microsoft.Office.Interop.Excel;
using OpenQA.Selenium.Interactions;
namespace Webbannuoc
{
    [TestFixture]
    public class Test_Cap_Nhat_SP : Test_Base 
    {
        [Test]
        public void Test_CapNhatSP_01()
        {
            try
            {
                dataSheet = workBook.Sheets[2];
                xlRange = dataSheet.UsedRange;
                //  Tìm kiếm sản phẩm "Nước Aquafina Bình 20L"**
                string tenSP = xlRange.Cells[6, 2].Value.ToString();
                dr.FindElement(By.Id("searchText")).SendKeys(tenSP);
                dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                Thread.Sleep(2000);

                // Click vào nút Edit**
                dr.FindElement(By.XPath("//a[@class='btn btn-sm btn-primary']")).Click();
                Thread.Sleep(2000);
                dataSheet = workBook.Sheets[3];
                xlRange = dataSheet.UsedRange;
                LogResult(62, "Ok", "Pass");
                //  Cập nhật thông tin sản phẩm**
                dataSheet = workBook.Sheets[2];
                xlRange = dataSheet.UsedRange;
                string price = xlRange.Cells[6, 3].Value.ToString();
                string description = xlRange.Cells[6, 4].Value.ToString().Trim();
                dr.FindElement(By.Id("Description")).Clear();
                dr.FindElement(By.Id("Description")).SendKeys(description);
                Thread.Sleep(1500);
                dr.FindElement(By.Id("demoPrice")).Clear();
                dr.FindElement(By.Id("demoPrice")).SendKeys(price);
                Thread.Sleep(1500);

                // Click nút Save
                dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                Thread.Sleep(3000);
                dataSheet = workBook.Sheets[3]; 
                xlRange = dataSheet.UsedRange;
                LogResult(63, "Ok", "Pass");
                //  Load lại trang & tìm kiếm lại sản phẩm để kiểm tra**
                dr.Navigate().Refresh();
                Thread.Sleep(2000);
                dr.FindElement(By.Id("searchText")).SendKeys(tenSP);
                dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                Thread.Sleep(2000);

                //  Nhấn vào Edit để kiểm tra thông tin đã lưu**
                dr.FindElement(By.XPath("//a[@class='btn btn-sm btn-primary']")).Click();
                Thread.Sleep(2000);
                // **Lấy dữ liệu hiển thị sau khi cập nhật**
                string updatedPrice = dr.FindElement(By.Id("demoPrice")).GetAttribute("value");
                updatedPrice = updatedPrice.Replace(",", "").Replace(".", "").Trim();

                string updatedDesc = dr.FindElement(By.Id("Description")).Text;

                // **Kiểm tra xem dữ liệu đã được cập nhật thành công chưa**
                Assert.That(updatedPrice, Is.EqualTo("4500000"), "Giá chưa được cập nhật đúng.");
                Assert.That(updatedDesc, Is.EqualTo("Nước ngon lắm"), "Mô tả chưa được cập nhật đúng.");
                Console.WriteLine(" Cập nhật sản phẩm thành công trên trang admin."); 
                LogResult(64, "Ok", "Pass");

                //  Truy cập trang người dùng**
                dr.Navigate().GoToUrl("https://localhost:44375/");
                // Bước 6: Truy cập trang người dùng và kiểm tra hiển thị
                dr.FindElement(By.XPath("//a[normalize-space()='']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).SendKeys(tenSP);
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//button[@id='button-addon2']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(2000);

                //  Kiểm tra thông tin sản phẩm đã cập nhật**
                var productDisplayed = dr.FindElements(By.XPath("//a[contains(text(),'" + tenSP + "')]")).Count > 0;
                Assert.That(productDisplayed, Is.True, "Sản phẩm không hiển thị trên trang người dùng");
                LogResult(66, "Ok", "Pass");

                //Click vào chi tiết sản phẩm
                dr.FindElement(By.XPath("//a[contains(text(),'" + tenSP + "')]")).Click();
                // Kiểm tra giá bán hiển thị đúng
                string displayedPrice = dr.FindElement(By.XPath("//div[@class='product_price']")).Text;
                // Chuẩn hóa giá: loại bỏ dấu phẩy hàng nghìn để so sánh chính xác
                displayedPrice = displayedPrice.Replace(",", "").Trim();
                price = price.Trim();
                Assert.That(displayedPrice, Is.EqualTo(price), "Giá bán không đúng");
                string displayedDescription = dr.FindElement(By.XPath("//p[contains(text(),'Nước ngon lắm')]")).Text;
                Assert.That(displayedDescription, Is.EqualTo(description), "Mô tả sản phẩm không chính xác");

                Console.WriteLine("Thông tin sản phẩm sau cập nhật hiển thị đúng trên trang người dùng.");

                LogResult(67, "Ok", "Pass");
            }
            catch (Exception ex)
            {
                LogResult(67, ex.Message, "Failed");
                Assert.Fail(ex.Message);
            }
        }
        [Test]
        public void Test_CapNhatSP_02()
        {
            try
            {
                dataSheet = workBook.Sheets[2];
                xlRange = dataSheet.UsedRange;
                //  Tìm kiếm sản phẩm "Nước Aquafina Bình 20L"**
                string tenSP = xlRange.Cells[7, 2].Value.ToString();
                dr.FindElement(By.Id("searchText")).SendKeys(tenSP);
                dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                Thread.Sleep(2000);

                // Click vào nút Edit**
                dr.FindElement(By.XPath("//a[@class='btn btn-sm btn-primary']")).Click();
                Thread.Sleep(2000);
                dataSheet = workBook.Sheets[3];
                xlRange = dataSheet.UsedRange;
                LogResult(71, "Ok", "Pass");
                //  Cập nhật thông tin sản phẩm**
                dataSheet = workBook.Sheets[2];
                xlRange = dataSheet.UsedRange;
                string price = xlRange.Cells[7, 2].Value.ToString();
                dr.FindElement(By.Id("Title")).Clear();
                dr.FindElement(By.Id("demoPrice")).Clear();
                dr.FindElement(By.Id("demoPrice")).SendKeys(price);
                Thread.Sleep(1500);
                // Click nút Save
                dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                var errorMessage = dr.FindElement(By.XPath("//span[@class='field-validation-error text-danger']")).Text;
                Assert.That(errorMessage, Is.Not.Empty, "Không có thông báo lỗi khi thiếu tên sản phẩm");
                dataSheet = workBook.Sheets[3];
                xlRange = dataSheet.UsedRange;
                LogResult(72, "Ok", "Passed");
            }
            catch (Exception ex)
            {
                LogResult(72, ex.Message, "Fail");
                Assert.Fail(ex.Message);
            }
        }
        [Test]
        public void Test_CapNhatSP_03()
        {
            try
            {
                dataSheet = workBook.Sheets[2];
                xlRange = dataSheet.UsedRange;
                //  Tìm kiếm sản phẩm "Nước Aquafina Bình 20L"
                string tenSP = xlRange.Cells[8, 2].Value.ToString();
                dr.FindElement(By.Id("searchText")).SendKeys(tenSP);
                dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                    Thread.Sleep(2000);

                    // Click vào nút Edit**
                    dr.FindElement(By.XPath("//a[@class='btn btn-sm btn-primary']")).Click();
                    Thread.Sleep(2000);
                    dataSheet = workBook.Sheets[3];
                    xlRange = dataSheet.UsedRange;
                    LogResult(76, "Ok", "Pass");
                    //  Cập nhật thông tin sản phẩm**
                    dataSheet = workBook.Sheets[2];
                    xlRange = dataSheet.UsedRange;     
                    string price = xlRange.Cells[8, 3].Value.ToString();
                    dr.FindElement(By.Id("Title")).Clear();
                    dr.FindElement(By.Id("Title")).SendKeys(tenSP);
                    dr.FindElement(By.Id("demoPrice")).Clear();
                    dr.FindElement(By.Id("demoPrice")).SendKeys(price);
                    Thread.Sleep(1500);
                     // Click nút Save
                    dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                    var errorMessage = dr.FindElement(By.XPath("//span[@class='field-validation-error text-danger']")).Text;
                    Assert.That(errorMessage, Is.Not.Empty, "Không có thông báo lỗi khi tên sản phẩm đã tồn tại");
                    dataSheet = workBook.Sheets[3];
                    xlRange = dataSheet.UsedRange;
                    LogResult(77, "Ok", "Passed");
                }
                catch (Exception ex)
                {
                    LogResult(77, ex.Message, "Failed");
                    Assert.Fail(ex.Message);
                }
            }
    }
}
