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
    public class Test_Phan_Trang : Test_Base
    {
        [Test]
        public void Test_PhanTrang_02()
        {
            try
            {
                // Xác minh đang ở trang 1
                string currentPage = dr.FindElement(By.CssSelector(".pagination .active a")).Text;
                Assert.That(currentPage, Is.EqualTo("1"), "Không ở trang 1");

                // Đếm số sản phẩm trên trang 1
                var productsOnFirstPage = dr.FindElements(By.CssSelector("tbody tr")).Count;
                Assert.That(productsOnFirstPage, Is.EqualTo(10), "Số sản phẩm trên trang 1 không đúng");

                // Kiểm tra nút "Previous" trên trang 1 (nếu có)
                bool isPreviousDisabled = dr.FindElements(By.CssSelector(".PagedList-skipToPrevious")).Count == 0;
                Assert.That(isPreviousDisabled, Is.True, "Nút Previous không bị vô hiệu hóa trên trang 1");

                // Kiểm tra nút "Next" trên trang 1
                bool isNextEnabled = dr.FindElement(By.CssSelector(".PagedList-skipToNext a")).Enabled;
                Assert.That(isNextEnabled, Is.True, "Nút Next không khả dụng trên trang 1");
                LogResult(22, "Hiển thị chính xác", "Pass");

                // Nhấn "Next" và chờ tải trang
                dr.FindElement(By.CssSelector(".PagedList-skipToNext a")).Click();
                Thread.Sleep(2000);

                // Xác minh đang ở trang 2
                currentPage = dr.FindElement(By.CssSelector(".pagination .active a")).Text;
                Assert.That(currentPage, Is.EqualTo("2"), "Không ở trang 2");

                // Đếm số sản phẩm trên trang 2
                var productsOnSecondPage = dr.FindElements(By.CssSelector("tbody tr")).Count;
                Assert.That(productsOnSecondPage, Is.EqualTo(1), "Số sản phẩm trên trang 2 không đúng");

                // Kiểm tra nút "Next" trên trang 2
                bool isNextDisabled = dr.FindElements(By.CssSelector(".PagedList-skipToNext")).Count == 0;
                Assert.That(isNextDisabled, Is.True, "Nút Next không bị vô hiệu hóa trên trang 2");

                // Kiểm tra nút "Previous" trên trang 2
                bool isPreviousEnabled = dr.FindElement(By.CssSelector(".PagedList-skipToPrevious a")).Enabled;
                Assert.That(isPreviousEnabled, Is.True, "Nút Previous không khả dụng trên trang 2");
                LogResult(23, "Hiển thị chính xác", "Pass");
                // Nhấn "Previous" và chờ tải trang
                dr.FindElement(By.CssSelector(".PagedList-skipToPrevious a")).Click();
                Thread.Sleep(2000);

                //  Xác minh lại đang ở trang 1
                currentPage = dr.FindElement(By.CssSelector(".pagination .active a")).Text;
                Assert.That(currentPage, Is.EqualTo("1"), "Không quay lại trang 1");


                LogResult(24, "Hiển thị chính xác", "Pass");
            }
            catch (Exception ex)
            {

                LogResult(24, ex.Message, "Failed");
                Assert.Fail(ex.Message);
            }
        }
        [Test]
        public void Test_PhanTrang_01()
        {
            try
            {
                // Xác minh có đúng 10 sản phẩm
                var productsOnPage = dr.FindElements(By.CssSelector("tbody tr")).Count;
                Assert.That(productsOnPage, Is.EqualTo(10), "Số sản phẩm hiển thị không đúng");

                // Kiểm tra nếu nút "Next" và "Previous" đều bị vô hiệu hóa
                bool isPreviousDisabled = dr.FindElements(By.CssSelector(".PagedList-skipToPrevious a")).Count == 0;
                bool isNextDisabled = dr.FindElements(By.CssSelector(".PagedList-skipToNext a")).Count == 0;

                Assert.That(isPreviousDisabled && isNextDisabled, Is.True, "Hệ thống hiển thị phân trang khi không cần thiết");

                // Ghi kết quả vào Excel
                LogResult(19, "Hiển thị chính xác", "Pass");
            }
            catch (Exception ex)
            {
                // Ghi lỗi vào Excel và đánh dấu bài test thất bại
                LogResult(19, ex.Message, "Failed");
                Assert.Fail(ex.Message);
            }
        }
        [Test]
        public void Test_PhanTrang_03()
        {
            try
            {
                // Xác minh có đúng 10 sản phẩm
                var productsOnPage = dr.FindElements(By.CssSelector("tbody tr")).Count;
                Assert.That(productsOnPage, Is.EqualTo(9), "Số sản phẩm hiển thị không đúng");

                // Kiểm tra nếu nút "Next" và "Previous" đều bị vô hiệu hóa
                bool isPreviousDisabled = dr.FindElements(By.CssSelector(".PagedList-skipToPrevious a")).Count == 0;
                bool isNextDisabled = dr.FindElements(By.CssSelector(".PagedList-skipToNext a")).Count == 0;

                Assert.That(isPreviousDisabled && isNextDisabled, Is.True, "Hệ thống hiển thị phân trang khi không cần thiết");

                LogResult(25, "Hiển thị chính xác", "Pass");
            }
            catch (Exception ex)
            {

                LogResult(25, ex.Message, "Failed");
                Assert.Fail(ex.Message);
            }
        }
    }
}
