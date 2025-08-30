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
    public class Test_Xoa_SP : Test_Base

    {
        [Test]
        public void Test_Xoa_SP_01()
        {
            try
            {
                // Tìm kiếm sản phẩm 
                dataSheet = workBook.Sheets[2];
                xlRange = dataSheet.UsedRange;
                string tenSP = xlRange.Cells[11, 2].Value.ToString();
                dr.FindElement(By.Id("searchText")).SendKeys(tenSP);
                dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                Thread.Sleep(2000);
                dataSheet = workBook.Sheets[3];
                xlRange = dataSheet.UsedRange;
                //  Click vào nút xóa sản phẩm
                dr.FindElement(By.XPath("//a[@class='btn btn-sm btn-danger btnDelete']")).Click();
                Thread.Sleep(2000);
                LogResult(81, "Ok", "Pass");
                //Click xác nhận xóa
                dr.SwitchTo().Alert().Accept();
                LogResult(82, "Ok", "Pass");
                dr.Navigate().Refresh();
                //Click vào tìm kiếm
                dataSheet = workBook.Sheets[2];
                xlRange = dataSheet.UsedRange;
                string tenSP1 = xlRange.Cells[11, 2].Value.ToString();
                dr.FindElement(By.Id("searchText")).SendKeys(tenSP1);
                dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                Assert.That(dr.PageSource.Contains("Không có bản ghi nào!!!"), Is.True, "Không hiển thị thông báo 'Không có bản ghi nào!!!'");
                dataSheet = workBook.Sheets[3];
                xlRange = dataSheet.UsedRange;
                LogResult(83, "Ok", "Pass");
                dataSheet = workBook.Sheets[2];
                xlRange = dataSheet.UsedRange;
                dr.Navigate().GoToUrl("https://localhost:44375/");
                dr.FindElement(By.XPath("//a[normalize-space()='']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).SendKeys(tenSP);
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//button[@id='button-addon2']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(2000);
                // Kiểm tra xem có thông báo "Không tìm thấy sản phẩm nào" hay không
                bool isProductDeleted = dr.PageSource.Contains("Không tìm thấy sản phẩm nào");

                if (!isProductDeleted)
                {
                    // Nếu không có thông báo, kiểm tra danh sách sản phẩm có còn sản phẩm không
                    var productList = dr.FindElements(By.XPath("//a[contains(text(),'" + tenSP + "')]"));
                    Assert.That(productList.Count, Is.EqualTo(0), " Sản phẩm vẫn còn hiển thị trên trang người dùng.");
                }
                else
                {
                    Console.WriteLine(" Sản phẩm đã bị xóa thành công trên trang người dùng.");
                }
                LogResult(85, "Ok", "Pass");
            }
            catch (Exception ex)
            {
                LogResult(85, ex.Message, "Failed");
                Assert.Fail(ex.Message);
            }
        }

        [Test]
        public void Test_Xoa_SP_02()
        {
            try
            {

                WebDriverWait wait = new WebDriverWait(dr, TimeSpan.FromSeconds(10));

                // Chọn 3 sản phẩm để xóa
                dr.FindElement(By.XPath("//input[@value='20']")).Click();
                dr.FindElement(By.XPath("//input[@value='19']")).Click();
                dr.FindElement(By.XPath("//input[@value='18']")).Click();
                LogResult(88, "Ok", "Pass");
                // Click vào nút xóa tất cả sản phẩm đã chọn
                dr.FindElement(By.XPath("//a[@id='BtnDeleteAll']")).Click();
                LogResult(89, "Ok", "Pass");
                // Chờ hộp thoại xác nhận xóa xuất hiện rồi nhấn OK
                wait.Until(ExpectedConditions.AlertIsPresent()).Accept();

                // Chờ load lại trang hoặc danh sách sản phẩm thay đổi
                Thread.Sleep(2000);
                LogResult(90, "Ok", "Pass");
                // Kiểm tra lại danh sách sản phẩm sau khi xóa
                int soLuongSanPhamSauXoa = dr.FindElements(By.XPath("//table[contains(@class, 'table-hover')]/tbody/tr")).Count;
                Console.WriteLine($"Số lượng sản phẩm còn lại: {soLuongSanPhamSauXoa}");
                if (soLuongSanPhamSauXoa != 2)
                {
                    Console.WriteLine(" Cảnh báo: Số lượng sản phẩm sau khi xóa không đúng!");
                }
                else
                {
                    Console.WriteLine(" Xóa sản phẩm thành công!");
                }
                LogResult(90,"Sản phẩm vẫn còn tồn tại", "Fail");
            }
            catch (Exception ex)
            {
                LogResult(91, ex.Message, "Failed");
                Console.WriteLine($" Lỗi xảy ra: {ex.Message}");
            }

        }

    }

}

