using NUnit.Framework;
using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium.Support.UI;
using System;
using System.Threading;
using SeleniumExtras.WaitHelpers;

namespace Webbannuoc.Cart_Order
{
    [TestFixture]
    public class Test_Xoa_SP_Khoi_Gio_Hang : Test_Base3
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
        public void Test_XoaSP_01()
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

                dr.FindElement(By.XPath("//input[@placeholder='Tìm kiếm']")).SendKeys(tenSP);
                Thread.Sleep(1000);
                dr.FindElement(By.XPath("//button[@id='button-addon2']//i[@class='fa fa-search']")).Click();
                Thread.Sleep(2000);
                // **Lấy số lượng giỏ hàng trước khi thêm**
                int soLuongTruoc = LaySoLuongGioHang();
                Console.WriteLine($" Số lượng giỏ hàng trước khi thêm: {soLuongTruoc}");

                // **Thêm sản phẩm vào giỏ hàng**
                Console.WriteLine(" Đang thêm sản phẩm vào giỏ hàng...");
                dr.FindElement(By.XPath("//a[contains(text(),'Nước Aquafina Bình 20L')]")).Click();
                IWebElement addToCartButton = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//a[@class='btnAddToCart']")));
                ((IJavaScriptExecutor)dr).ExecuteScript("arguments[0].scrollIntoView(true);", addToCartButton);
                Thread.Sleep(500);
                addToCartButton.Click();
                // **Chờ số lượng giỏ hàng cập nhật**
                bool soLuongThayDoi = wait.Until(d => LaySoLuongGioHang() > soLuongTruoc);
                int soLuongSau = LaySoLuongGioHang();
                Console.WriteLine($" Số lượng giỏ hàng sau khi thêm: {soLuongSau}");
                Assert.That(soLuongSau, Is.EqualTo(soLuongTruoc + 1), " Số lượng giỏ hàng không tăng!");
                // **Mở giỏ hàng kiểm tra sản phẩm**
                Console.WriteLine(" Đang mở giỏ hàng...");
                IWebElement cartIcon = wait.Until(ExpectedConditions.ElementToBeClickable(By.XPath("//i[@class='fa fa-shopping-cart']")));
                cartIcon.Click();
                Thread.Sleep(2000);

                // **Kiểm tra xem tên sản phẩm có trong giỏ hàng không**
                bool sanPhamTonTai = dr.PageSource.Contains(tenSP);
                Console.WriteLine(sanPhamTonTai ? $" Sản phẩm '{tenSP}' có trong giỏ hàng!" : $"❌ Sản phẩm '{tenSP}' KHÔNG có trong giỏ hàng!");
                Assert.That(sanPhamTonTai, Is.True, $" Sản phẩm '{tenSP}' không xuất hiện trong giỏ hàng!");
                Console.WriteLine(" Đang xóa sản phẩm khỏi giỏ hàng...");

                dr.FindElement(By.XPath("//a[@class='btn btn-sm btn-danger btnDelete']")).Click();
                dataSheet = workBook.Sheets[4];
                xlRange = dataSheet.UsedRange;
                LogResult(20, "OK", "Pass");
                dr.SwitchTo().Alert().Accept();


                LogResult(21, "OK", "Pass");

                // ✅ Chờ giỏ hàng cập nhật
                WebDriverWait wait1 = new WebDriverWait(dr, TimeSpan.FromSeconds(10));
                wait1.Until(ExpectedConditions.InvisibilityOfElementLocated(By.XPath("//a[@class='btn btn-sm btn-danger btnDelete']")));

                // 🔄 Refresh trang để cập nhật giỏ hàng
                dr.Navigate().Refresh();
                Thread.Sleep(2000);

                // ✅ Kiểm tra giỏ hàng trống
                try
                {
                    string xpathThongBao = "//th[contains(text(),'Không có sản phẩm trong giỏ hàng')]";

                    // ✅ Chờ thông báo xuất hiện
                    wait1.Until(ExpectedConditions.ElementIsVisible(By.XPath(xpathThongBao)));

                    // ✅ Kiểm tra giỏ hàng trống
                    IWebElement thongBaoGioHang = dr.FindElement(By.XPath(xpathThongBao));
                    bool gioHangTrong = thongBaoGioHang.Displayed;

                    Assert.That(gioHangTrong, Is.True, "❌ Giỏ hàng không trống sau khi xóa sản phẩm!");
                }
                catch (WebDriverTimeoutException)
                {
                    Assert.Fail("❌ Giỏ hàng không trống sau khi xóa sản phẩm! (Timeout)");
                }
                dataSheet = workBook.Sheets[4];
                xlRange = dataSheet.UsedRange;
                LogResult(22, "OK", "Pass");
            }
            catch (Exception e)
            {
                Console.WriteLine($" Lỗi xảy ra: {e.Message}");
                LogResult(22, e.Message, "Fail");
                Assert.Fail(e.Message);
            }
        }
    }
}
        
    





