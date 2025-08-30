using NUnit.Framework;
using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium.Support.UI;
using System;
using System.Collections.Generic;
using System.Threading;
using Excel = Microsoft.Office.Interop.Excel;
using OpenQA.Selenium.Interactions;
using SeleniumExtras.WaitHelpers;


namespace Webbannuoc
{
    [TestFixture]
    public class Test_Tai_Anh_SP : Test_Base
    {
        [Test]
        public void Test_Tai_Anh_SP_01()
        {
            try
            {
                // Tìm kiếm sản phẩm "Nước Biwasa 20l"
                dataSheet = workBook.Sheets[2];
                xlRange = dataSheet.UsedRange;
                string tenSP = xlRange.Cells[9, 2].Value.ToString();
                dr.FindElement(By.Id("searchText")).SendKeys(tenSP);
                dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                Thread.Sleep(2000);
                LogResult(40, "Ok", "Pass");

                // 2 Click vào hình ảnh sản phẩm để chỉnh sửa
                dr.FindElement(By.XPath("//img[@class='imgproduct']")).Click();
                Thread.Sleep(3000);
                LogResult(41, "Ok", "Pass");

                // Danh sách ID của các hình ảnh cần chọn
                string[] imageIds = { "r0", "r1" };
                foreach (var imageId in imageIds)
                {
                    // Chuyển vào iframe trước khi tìm nút "Tải ảnh"
                    dr.SwitchTo().Frame(dr.FindElement(By.TagName("iframe")));

                    // Click vào tải ảnh
                    dr.FindElement(By.XPath("//input[@value='Tải ảnh']")).Click();
                    Thread.Sleep(2000);

                    // Chuyển sang cửa sổ mới (CKFinder)
                    string mainWindow = dr.CurrentWindowHandle;
                    foreach (string window in dr.WindowHandles)
                    {
                        if (window != mainWindow)
                        {
                            dr.SwitchTo().Window(window);
                            break;
                        }
                    }
                    Thread.Sleep(2000);

                    // Chuyển vào iframe chứa danh sách ảnh
                    dr.SwitchTo().Frame(dr.FindElement(By.TagName("iframe")));

                    // Đợi danh sách ảnh xuất hiện
                    WebDriverWait wait = new WebDriverWait(dr, TimeSpan.FromSeconds(10));
                    IWebElement ele = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath($"//*[@id='{imageId}']/div/div")));

                    // Tạo đối tượng Actions
                    Actions actions = new Actions(dr);

                    // Double-click vào phần tử (chọn ảnh)
                    actions.DoubleClick(ele).Perform();

                    // Quay lại cửa sổ chính
                    dr.SwitchTo().Window(mainWindow);
                }
                LogResult(42, "Ok", "Pass");
                //Click vào dấu x để đóng cửa số thêm ảnh

                dr.FindElement(By.XPath("/html/body/div[2]/div[1]/button/span[1]")).Click();
                LogResult(43, "Ok", "Pass");
                //Load lại trang
                dr.Navigate().Refresh();
                //Click vào hình ảnh sp để check xem có thêm thành công
                // ✅ Đợi trang tải xong trước khi kiểm tra hình ảnh
                WebDriverWait wait1 = new WebDriverWait(dr, TimeSpan.FromSeconds(10));

                // ✅ Click vào hình ảnh sản phẩm để mở giao diện chỉnh sửa
                dr.FindElement(By.XPath("//img[@class='imgproduct']")).Click();
                Thread.Sleep(2000);

                // ✅ Nếu phần tử nằm trong iframe → Chuyển vào iframe trước khi tìm
                try
                {
                    dr.SwitchTo().Frame(dr.FindElement(By.TagName("iframe")));
                }
                catch (NoSuchElementException)
                {
                    Console.WriteLine(" Không tìm thấy iframe. Tiếp tục tìm kiếm ảnh ngoài iframe.");
                }

                // ✅ Đợi phần tử xuất hiện trước khi kiểm tra
                IWebElement updateimg1Element = wait1.Until(ExpectedConditions.ElementIsVisible(By.XPath("//img[contains(@src, 'cay-chanh-day-trai-vang-1.jpg')]")));
                IWebElement updateimg2Element = wait1.Until(ExpectedConditions.ElementIsVisible(By.XPath("//img[contains(@src, 'images.jpg')]")));

                // ✅ Lấy giá trị ảnh đã cập nhật
                string updateimg1 = updateimg1Element.GetAttribute("src");
                string updateimg2 = updateimg2Element.GetAttribute("src");


                // ✅ Kiểm tra ảnh có tồn tại đúng không
                Assert.That(updateimg1, Does.Contain("cay-chanh-day-trai-vang-1.jpg"), " Hình ảnh 1 chưa được cập nhật.");
                Assert.That(updateimg2, Does.Contain("images.jpg"), " Hình ảnh 2 chưa được cập nhật.");

                // ✅ Nếu đúng, log kết quả và in ra console
                Console.WriteLine(" Cập nhật sản phẩm thành công trên trang admin.");
                LogResult(44, "Ok", "Pass");

                // ✅ Quay lại trang chính nếu vào iframe
                dr.SwitchTo().DefaultContent();

                // Truy cập trang người dùng và kiểm tra hiển thị
                dr.Navigate().GoToUrl("https://localhost:44375/");

                dr.FindElement(By.XPath("//a[normalize-space()='']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).SendKeys("Nước Biwasa 20l");
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//button[@id='button-addon2']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(2000);
                dr.FindElement(By.XPath("//a[contains(text(),'Nước Biwasa 20l')]")).Click();
                LogResult(46, "Ok", "Pass");
                // Check xem phía người dùng hình ảnh có đúng không
                // ✅ Đợi phần tử xuất hiện trước khi kiểm tra
                IWebElement updateimg3Element = wait1.Until(ExpectedConditions.ElementIsVisible(By.XPath("//img[contains(@src, 'cay-chanh-day-trai-vang-1.jpg')]")));
                IWebElement updateimg4Element = wait1.Until(ExpectedConditions.ElementIsVisible(By.XPath("//img[contains(@src, 'images.jpg')]")));

                // ✅ Lấy giá trị ảnh đã cập nhật
                string updateimg3 = updateimg3Element.GetAttribute("src");
                string updateimg4 = updateimg4Element.GetAttribute("src");


                // ✅ Kiểm tra ảnh có tồn tại đúng không
                Assert.That(updateimg3, Does.Contain("cay-chanh-day-trai-vang-1.jpg"), " Hình ảnh 1 chưa được cập nhật.");
                Assert.That(updateimg4, Does.Contain("images.jpg"), " Hình ảnh 2 chưa được cập nhật.");

                // ✅ Nếu đúng, log kết quả và in ra console
                Console.WriteLine(" Cập nhật sản phẩm thành công trên trang người dùng.");
                LogResult(47, "Ok", "Pass");
            }
            catch (Exception ex)
            {
                LogResult(47, ex.Message, "Failed");
                Assert.Fail(ex.Message);
            }
        }
    }
}
    

