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
    public class Test_Xem_DS_SP : Test_Base
    {
        [Test]
        public void Test_Xem_DS_SP_01()
        {
            try
            {
                string[] expectedFields = { "STT", "Hình ảnh", "Tên sản phẩm", "Danh mục", "Số lượng", "Giá", "Ngày tạo", "Home", "Sale", "Hiển thị" };

                WebDriverWait wait = new WebDriverWait(dr, TimeSpan.FromSeconds(10));
                wait.Until(driver => driver.FindElement(By.CssSelector("table.table.table-hover")).Displayed);

                var productTable = dr.FindElement(By.CssSelector("table.table.table-hover"));
                var headers = productTable.FindElements(By.XPath(".//thead/tr/th"));
                List<string> actualFields = new List<string>();

                for (int i = 1; i < headers.Count; i++) // Bỏ qua cột đầu tiên (checkbox)
                {
                    string text = headers[i].Text.Trim();
                    if (!string.IsNullOrEmpty(text))
                    {
                        actualFields.Add(text);
                    }
                }

                bool allFieldsPresent = true;
                List<string> missingFields = new List<string>();

                foreach (var field in expectedFields)
                {
                    if (!actualFields.Contains(field))
                    {
                        allFieldsPresent = false;
                        missingFields.Add(field);
                    }
                }

                string logMessage = allFieldsPresent
                    ? "Tất cả các trường hiển thị đầy đủ và chính xác"
                    : $"Thiếu các trường: {string.Join(", ", missingFields)}";
                string logStatus = allFieldsPresent ? "Pass" : "Fail";

                LogResult(15, logMessage, logStatus);
                Assert.That(allFieldsPresent, Is.True, logMessage);
            }
            catch (Exception ex)
            {
                LogResult(15, $"Lỗi: {ex.Message}", "Fail");
                Assert.Fail($"Lỗi: {ex.Message}");
            }
        }
        [Test]
        public void Test_Xem_DS_SP_02()
        {
            try
            {
                // Chờ danh sách sản phẩm tải xong
                WebDriverWait wait = new WebDriverWait(dr, TimeSpan.FromSeconds(10));
                wait.Until(d => d.FindElements(By.XPath("//table/tbody/tr")).Count > 0);

                // Lấy danh sách tất cả các dòng sản phẩm trong bảng
                var productRows = dr.FindElements(By.XPath("//table/tbody/tr"));
                bool allButtonsDisplayed = true;

                foreach (var row in productRows)
                {
                    try
                    {
                        var editButton = row.FindElement(By.XPath(".//a[contains(@class, 'btn-primary') and contains(text(),'Sửa')]"));
                        var deleteButton = row.FindElement(By.XPath(".//a[contains(@class, 'btn-danger') and contains(text(),'Xóa')]"));

                        if (!editButton.Displayed || !deleteButton.Displayed)
                        {
                            allButtonsDisplayed = false;
                            break; // Dừng kiểm tra nếu tìm thấy lỗi
                        }
                    }
                    catch (NoSuchElementException)
                    {
                        allButtonsDisplayed = false;
                        break; // Dừng kiểm tra nếu không tìm thấy nút
                    }
                }

                string resultMessage = allButtonsDisplayed ? "Tất cả các nút sửa và xóa hiển thị đầy đủ" : "Có sản phẩm không hiển thị nút sửa hoặc xóa";
                string resultStatus = allButtonsDisplayed ? "Pass" : "Fail";
                LogResult(16, resultMessage, resultStatus);

                Assert.That(allButtonsDisplayed, Is.True, "Có sản phẩm không hiển thị nút sửa hoặc xóa.");
            }
            catch (Exception ex)
            {
                LogResult(16, ex.Message, "Fail");
                Assert.Fail(ex.Message);
            }
        }
    }
}
