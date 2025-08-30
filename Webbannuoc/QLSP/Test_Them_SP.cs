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
    public class Test_Them_SP : Test_Base
    {
        [Test]
        public void Test_ThemSP_01()
        {
            try
            {
                // Kiểm tra sản phẩm đã tồn tại chưa, nếu có thì xóa
                dataSheet = workBook.Sheets[2];
                xlRange = dataSheet.UsedRange;
                string tenSP = xlRange.Cells[6, 2].Value.ToString();
                dr.FindElement(By.Id("searchText")).SendKeys(tenSP);
                dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                Thread.Sleep(1500);

                // Kiểm tra xem sản phẩm có xuất hiện sau khi tìm kiếm không
                var productExists = dr.FindElements(By.XPath("//td[contains(text(),'" + tenSP + "')]")).Count > 0;
                Console.WriteLine("Sản phẩm tồn tại sau khi tìm kiếm: " + productExists);

                if (productExists)
                {
                    WebDriverWait wait = new WebDriverWait(dr, TimeSpan.FromSeconds(10));
                    var deleteButton = wait.Until(SeleniumExtras.WaitHelpers.ExpectedConditions.ElementToBeClickable(By.XPath("//tr[td[contains(text(),'" + tenSP + "')]]//a[contains(@class, 'btn-danger')]")));
                    deleteButton.Click();

                    Thread.Sleep(3000);
                    dr.SwitchTo().Alert().Accept(); // Xác nhận xóa
                    Console.WriteLine("Đã nhấn nút Xóa thành công!");
                }
                else
                {
                    Console.WriteLine("Không tìm thấy sản phẩm sau khi tìm kiếm!");
                }

                // Bước 2: Nhấn nút "Thêm sản phẩm"
                dr.FindElement(By.XPath("//a[@class='btn btn-primary']")).Click();
                Thread.Sleep(3000);

                dataSheet = workBook.Sheets[2];
                xlRange = dataSheet.UsedRange;
                // xlRange.Cells[column, row]
                
                string alias = xlRange.Cells[3, 3].Value.ToString();
                string sku = xlRange.Cells[3, 4].Value.ToString();
                string category = xlRange.Cells[3, 5].Value.ToString();
                string description = xlRange.Cells[3, 6].Value.ToString();
                string detail = xlRange.Cells[3, 7].Value.ToString();
                string quantity = xlRange.Cells[3, 8].Value.ToString();
                string price = xlRange.Cells[3, 9].Value.ToString();
                string salePrice = xlRange.Cells[3, 10].Value.ToString();
                string importPrice = xlRange.Cells[3, 11].Value.ToString();
                // Bước 3: Nhập thông tin sản phẩm
                dr.FindElement(By.Id("Title")).SendKeys(tenSP);
                Thread.Sleep(1500);
                dr.FindElement(By.Id("Alias")).SendKeys(alias);
                Thread.Sleep(1500);
                dr.FindElement(By.Id("ProductCode")).SendKeys(sku);
                Thread.Sleep(1500);
                // Chọn danh mục sản phẩm từ dropdown
                IWebElement categoryDropdown = dr.FindElement(By.Id("ProductCategoryId"));
                SelectElement selectCategory = new SelectElement(categoryDropdown);
                selectCategory.SelectByText(category); // Chọn danh mục từ dữ liệu Excel
                Thread.Sleep(1500);
                dr.FindElement(By.Id("Description")).SendKeys(description);
                Thread.Sleep(1500);
                // Chuyển vào iframe của CKEditor
                IWebElement iframe = dr.FindElement(By.XPath("//iframe[contains(@class, 'cke_wysiwyg_frame')]"));


                dr.SwitchTo().Frame(iframe);
                IWebElement editorBody = dr.FindElement(By.TagName("body"));
                editorBody.Clear();  // Xóa nội dung cũ (nếu có)
                editorBody.SendKeys(description);
                dr.SwitchTo().DefaultContent();
                dr.FindElement(By.Id("Quantity")).Clear();
                dr.FindElement(By.Id("Quantity")).SendKeys(quantity);
                Thread.Sleep(1500);
                dr.FindElement(By.Id("demoPrice")).Clear();
                dr.FindElement(By.Id("demoPrice")).SendKeys(price);
                Thread.Sleep(1500);
                dr.FindElement(By.Id("demoPriceSale")).Clear();
                dr.FindElement(By.Id("demoPriceSale")).SendKeys(salePrice);
                Thread.Sleep(1500);
                dr.FindElement(By.Id("demoOriginalPrice")).SendKeys(importPrice);
                Thread.Sleep(1500);

                // Xác nhận thêm sản phẩm
                dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                Thread.Sleep(3000);
                dataSheet = workBook.Sheets[3];
                xlRange = dataSheet.UsedRange;
                LogResult(29, "Thêm thành công", "Pass");
                // Kiểm tra sản phẩm có trong danh sách admin
                dr.Navigate().Refresh();

                dr.FindElement(By.Id("searchText")).SendKeys(tenSP);
                dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                Thread.Sleep(2000);

                var productDisplayedInAdmin = dr.FindElements(By.XPath("//td[contains(text(),'" + tenSP + "')]")).Count > 0;
                Assert.That(productDisplayedInAdmin, Is.True, "Sản phẩm không xuất hiện trong danh sách admin");
                LogResult(30, "Ok", "Pass");

                //  Truy cập trang người dùng và kiểm tra hiển thị
                dr.Navigate().GoToUrl("https://localhost:44375/");
                // Truy cập trang người dùng và kiểm tra hiển thị
                dr.FindElement(By.XPath("//a[normalize-space()='']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).SendKeys(tenSP);
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//button[@id='button-addon2']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(2000);

                var productDisplayed = dr.FindElements(By.XPath("//a[contains(text(),'" + tenSP + "')]")).Count > 0;
                Assert.That(productDisplayed, Is.True, "Sản phẩm không hiển thị trên trang người dùng");
                LogResult(32, "Ok", "Pass");
                // Check thông tin sản phẩm 
                //Click vào chi tiết sản phẩm
                dr.FindElement(By.XPath("//a[contains(text(),'" + tenSP + "')]")).Click();
                //Kiểm tra thông tin 

                // Lấy tên sản phẩm hiển thị trên trang chi tiết
                string displayedProductName = dr.FindElement(By.XPath("//h2[contains(text(),'" + tenSP + "')]")).Text;
                Assert.That(displayedProductName, Is.EqualTo(tenSP), "Tên sản phẩm không khớp");

                // Kiểm tra giá bán hiển thị đúng
                string displayedPrice = dr.FindElement(By.XPath("//div[@class='original_price']")).Text;
                // Chuẩn hóa giá: loại bỏ dấu phẩy hàng nghìn để so sánh chính xác
                displayedPrice = displayedPrice.Replace(",", "").Trim();
                price = price.Trim();
                Assert.That(displayedPrice, Is.EqualTo(price), "Giá bán không đúng");

                // Kiểm tra giá khuyến mãi (nếu có)
                string displayedSalePrice = dr.FindElement(By.XPath("//div[@class='product_price']")).Text;
                displayedSalePrice = displayedSalePrice.Replace(",", "").Trim();
                salePrice = salePrice.Trim();
                if (!string.IsNullOrEmpty(salePrice))
                {
                    Assert.That(displayedSalePrice, Is.EqualTo(salePrice), "Giá khuyến mãi không đúng");
                }

                // Kiểm tra mô tả sản phẩm
                string displayedDescription = dr.FindElement(By.XPath("//div[@id='tab_1']//div[@class='row']")).Text;
                Assert.That(displayedDescription, Is.EqualTo(description), "Mô tả sản phẩm không chính xác");
                dataSheet = workBook.Sheets[3];
                xlRange = dataSheet.UsedRange;
                LogResult(33, "Thêm thành công", "Passed");
            }
            catch (Exception ex)
            {
                LogResult(33, ex.Message, "Failed");
                Assert.Fail(ex.Message);
            }
        }
        [Test]
        public void Test_ThemSP_02()
        {
            try
            {
                //  Truy cập trang thêm sản phẩm
                dr.FindElement(By.XPath("//a[@class='btn btn-primary']")).Click();
                Thread.Sleep(1500);

                // Lấy dữ liệu từ file Excel (thiếu giá)
                dataSheet = workBook.Sheets[2];
                xlRange = dataSheet.UsedRange;
                string tenSP = xlRange.Cells[4, 2].Value.ToString();
                string alias = xlRange.Cells[4, 3].Value.ToString();
                string sku = xlRange.Cells[4, 4].Value.ToString();
                string category = xlRange.Cells[4, 5].Value.ToString();
                string description = xlRange.Cells[4, 6].Value.ToString();
                string quantity = xlRange.Cells[4, 8].Value.ToString();
                string salePrice = xlRange.Cells[4, 10].Value.ToString();
                string importPrice = xlRange.Cells[4, 11].Value.ToString();

                //  Nhập thông tin sản phẩm (Không nhập giá bán)
                dr.FindElement(By.Id("Title")).SendKeys(tenSP);
                Thread.Sleep(1500);
                dr.FindElement(By.Id("Alias")).SendKeys(alias);
                Thread.Sleep(1500);
                dr.FindElement(By.Id("ProductCode")).SendKeys(sku);
                Thread.Sleep(1500);

                // Chọn danh mục sản phẩm từ dropdown
                IWebElement categoryDropdown = dr.FindElement(By.Id("ProductCategoryId"));
                SelectElement selectCategory = new SelectElement(categoryDropdown);
                selectCategory.SelectByText(category);
                Thread.Sleep(1500);

                dr.FindElement(By.Id("Description")).SendKeys(description);
                Thread.Sleep(1500);

                // Chuyển vào iframe của CKEditor
                IWebElement iframe = dr.FindElement(By.XPath("//iframe[contains(@class, 'cke_wysiwyg_frame')]"));
                dr.SwitchTo().Frame(iframe);
                IWebElement editorBody = dr.FindElement(By.TagName("body"));
                editorBody.Clear();
                editorBody.SendKeys(description);
                dr.SwitchTo().DefaultContent();

                dr.FindElement(By.Id("Quantity")).Clear();
                dr.FindElement(By.Id("Quantity")).SendKeys(quantity);
                Thread.Sleep(1500);

                dr.FindElement(By.Id("demoPriceSale")).Clear();
                dr.FindElement(By.Id("demoPriceSale")).SendKeys(salePrice);
                Thread.Sleep(1500);

                dr.FindElement(By.Id("demoOriginalPrice")).SendKeys(importPrice);
                Thread.Sleep(1500);

                // Xác nhận thêm sản phẩm
                dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                Thread.Sleep(3000);

                // Kiểm tra lỗi hiển thị
                var errorMessage = dr.FindElement(By.XPath("//span[normalize-space()='The Price field is required.']")).Text;
                Assert.That(errorMessage, Is.Not.Empty, "Không có thông báo lỗi khi thiếu giá bán");
                dataSheet = workBook.Sheets[3];
                xlRange = dataSheet.UsedRange;
                LogResult(35, "Thiếu giá, thêm thất bại", "Pass");
            }
            catch (Exception ex)
            {
                LogResult(35, ex.Message, "Fail");
                Assert.Fail(ex.Message);
            }
        }
        [Test]
        public void Test_ThemSP_03()
        {
            try
            {
                // Kiểm tra sản phẩm đã tồn tại chưa
                dataSheet = workBook.Sheets[2];
                xlRange = dataSheet.UsedRange;
                string tenSP = xlRange.Cells[5, 2].Value.ToString();
                dr.FindElement(By.Id("searchText")).SendKeys(tenSP);
                dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                Thread.Sleep(1500);

                // Kiểm tra sản phẩm có tồn tại không
                var productExists = dr.FindElements(By.XPath("//td[contains(text(),'" + tenSP + "')]")).Count > 0;
                Console.WriteLine("Sản phẩm tồn tại sau khi tìm kiếm: " + productExists);

                if (!productExists)
                {
                    Console.WriteLine("Sản phẩm chưa tồn tại, cần thêm trước để kiểm tra trùng lặp.");

                    // Nếu chưa có, thêm sản phẩm trước
                    dr.FindElement(By.XPath("//a[@class='btn btn-primary']")).Click();
                    Thread.Sleep(3000);

                    dataSheet = workBook.Sheets[2]; // Lấy dữ liệu từ file Excel (Sheet 2)
                    xlRange = dataSheet.UsedRange;                   
                    string alias = xlRange.Cells[5, 3].Value.ToString();
                    string sku = xlRange.Cells[5, 4].Value.ToString();
                    string category = xlRange.Cells[5, 5].Value.ToString();
                    string description = xlRange.Cells[5, 6].Value.ToString();
                    string detail = xlRange.Cells[5, 7].Value.ToString();
                    string quantity = xlRange.Cells[5, 8].Value.ToString();
                    string price = xlRange.Cells[5, 9].Value.ToString();
                    string salePrice = xlRange.Cells[5, 10].Value.ToString();
                    string importPrice = xlRange.Cells[5, 11].Value.ToString();

                    // Nhập thông tin sản phẩm lần đầu tiên
                    dr.FindElement(By.Id("Title")).SendKeys(tenSP);
                    Thread.Sleep(1500);
                    dr.FindElement(By.Id("Alias")).SendKeys(alias);
                    Thread.Sleep(1500);
                    dr.FindElement(By.Id("ProductCode")).SendKeys(sku);
                    Thread.Sleep(1500);

                    // Chọn danh mục sản phẩm từ dropdown
                    IWebElement categoryDropdown = dr.FindElement(By.Id("ProductCategoryId"));
                    SelectElement selectCategory = new SelectElement(categoryDropdown);
                    selectCategory.SelectByText(category);
                    Thread.Sleep(1500);
                    dr.FindElement(By.Id("Description")).SendKeys(description);
                    Thread.Sleep(1500);

                    // Chuyển vào iframe của CKEditor
                    IWebElement iframe = dr.FindElement(By.XPath("//iframe[contains(@class, 'cke_wysiwyg_frame')]"));
                    dr.SwitchTo().Frame(iframe);
                    IWebElement editorBody = dr.FindElement(By.TagName("body"));
                    editorBody.Clear();
                    editorBody.SendKeys(description);
                    dr.SwitchTo().DefaultContent();

                    dr.FindElement(By.Id("Quantity")).Clear();
                    dr.FindElement(By.Id("Quantity")).SendKeys(quantity);
                    Thread.Sleep(1500);
                    dr.FindElement(By.Id("demoPrice")).Clear();
                    dr.FindElement(By.Id("demoPrice")).SendKeys(price);
                    Thread.Sleep(1500);
                    dr.FindElement(By.Id("demoPriceSale")).Clear();
                    dr.FindElement(By.Id("demoPriceSale")).SendKeys(salePrice);
                    Thread.Sleep(1500);
                    dr.FindElement(By.Id("demoOriginalPrice")).SendKeys(importPrice);
                    Thread.Sleep(1500);

                    // Xác nhận thêm sản phẩm
                    dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                    Thread.Sleep(3000);

                    LogResult(38, "Thêm sản phẩm lần đầu tiên thành công", "Pass");
                }

                // **Bước 2: Thử thêm lại sản phẩm với cùng tên để kiểm tra lỗi**
                dr.FindElement(By.XPath("//a[@class='btn btn-primary']")).Click();
                Thread.Sleep(3000);

                dataSheet = workBook.Sheets[2];
                xlRange = dataSheet.UsedRange;
                string tenSPDuplicate = xlRange.Cells[3, 2].Value.ToString(); // Tên sản phẩm trùng

                dr.FindElement(By.Id("Title")).SendKeys(tenSPDuplicate);
                Thread.Sleep(1500);

                dr.FindElement(By.Id("Alias")).SendKeys("nuoc-aquafina-binh-20l");
                Thread.Sleep(1500);
                dr.FindElement(By.Id("ProductCode")).SendKeys("Test_AQ04");
                Thread.Sleep(1500);

                // Chọn danh mục sản phẩm từ dropdown
                IWebElement categoryDropdown2 = dr.FindElement(By.Id("ProductCategoryId"));
                SelectElement selectCategory2 = new SelectElement(categoryDropdown2);
                selectCategory2.SelectByText("Nước Aquafina");
                Thread.Sleep(1500);
                dr.FindElement(By.Id("Description")).SendKeys("Mô tả kiểm tra trùng sản phẩm");
                Thread.Sleep(1500);

                // Xác nhận thêm sản phẩm
                dr.FindElement(By.XPath("//button[@type='submit']")).Click();
                Thread.Sleep(3000);
                dataSheet = workBook.Sheets[3];
                xlRange = dataSheet.UsedRange;
                //  Kiểm tra thông báo lỗi xuất hiện**
                try
                {
                    WebDriverWait wait = new WebDriverWait(dr, TimeSpan.FromSeconds(5));
                    IWebElement errorMessage = wait.Until(SeleniumExtras.WaitHelpers.ExpectedConditions.ElementIsVisible(By.XPath("//span[@class='field-validation-error text-danger']")));

                    Assert.That(errorMessage.Displayed, Is.True, "Không hiển thị thông báo lỗi khi nhập trùng tên sản phẩm.");
                    Console.WriteLine("Thông báo lỗi trùng tên sản phẩm đã xuất hiện!");

                    LogResult(38, "Thêm sản phẩm thất bại do trùng tên", "Pass");
                }
                catch (WebDriverTimeoutException)
                {
                    Console.WriteLine("Không tìm thấy thông báo lỗi khi thêm sản phẩm trùng.");

                    LogResult(38, "Không tìm thấy thông báo lỗi", "Fail");
                    Assert.Fail("Thông báo lỗi không xuất hiện khi thêm sản phẩm trùng.");
                }
            }
            catch (Exception ex)
            {
                LogResult(38, ex.Message, "Fail");
                Assert.Fail(ex.Message);
            }
        }



    }
}
