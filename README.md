# Webbannuoc - Automated Testing Project

Đây là project automation test viết bằng C# (Selenium) cho website **PHUCTOANWATER** 
👉 Source code website: [WebBanNuoc](https://github.com/phuctoan204/toan-truong-water)  

## 📋 Mô tả dự án

Đây là một dự án kiểm thử tự động (Automated Testing) được phát triển bằng C# và Selenium WebDriver để kiểm thử website bán nước online. Dự án sử dụng NUnit framework và tích hợp với Microsoft Excel để quản lý test data.

## 🏗️ Cấu trúc dự án

```
Webbannuoc/
├── Webbannuoc.sln                    # Solution file
├── TestCase.xlsx                     # Test data file
└── Webbannuoc/                      # Main project
    ├── Cart-Order/                  # Giỏ hàng và đặt hàng test cases
    │   ├── Test_Base3.cs            # Base class cho Cart-Order tests
    │   ├── Test_ThemSP_VaoGioHang.cs    # Test thêm sản phẩm vào giỏ hàng
    │   ├── Test_Xoa_SP_Khoi_Gio_Hang.cs # Test xóa sản phẩm khỏi giỏ hàng
    │   ├── Test_CapNhatSoLuongSP.cs     # Test cập nhật số lượng sản phẩm
    │   ├── Test_DatHang.cs              # Test đặt hàng
    │   ├── Test_IconSLGioHang.cs        # Test icon số lượng giỏ hàng
    │   └── Test_Cookie.cs               # Test cookie
    └── QLSP/                        # Quản lý sản phẩm test cases
        ├── Test_Base.cs             # Base class cho QLSP tests
        ├── Test_Them_SP.cs          # Test thêm sản phẩm
        ├── Test_Xem_DS_SP.cs        # Test xem danh sách sản phẩm
        ├── Test_Phan_Trang.cs       # Test phân trang
        ├── Test_Cap_Nhat_SP.cs      # Test cập nhật sản phẩm
        ├── Test_Tai_Anh_SP.cs       # Test tải ảnh sản phẩm
        ├── Test_Xoa_Anh_SP.cs       # Test xóa ảnh sản phẩm
        ├── Test_Xoa_SP.cs           # Test xóa sản phẩm
        └── Test_Bat_Tat_SP.cs       # Test bật/tắt sản phẩm
```

## 🛠️ Công nghệ sử dụng

### Framework và Libraries
- **.NET Framework 4.7.2**
- **NUnit 4.3.2** - Testing framework
- **Selenium WebDriver 4.29.0** - Web automation
- **ChromeDriver 134.0.6998.8800** - Chrome browser driver
- **Microsoft Office Interop Excel** - Excel data management
- **MSTest Framework 2.2.10** - Alternative testing framework

### Dependencies chính
- `Selenium.Support` - Selenium support libraries
- `DotNetSeleniumExtras.WaitHelpers` - Wait helpers for Selenium
- `System.Text.Json` - JSON processing
- `System.Buffers`, `System.Memory` - Performance optimization

## 🎯 Chức năng kiểm thử

### 1. Quản lý sản phẩm (QLSP)
- **Thêm sản phẩm mới**: Kiểm thử form thêm sản phẩm với đầy đủ thông tin
- **Xem danh sách sản phẩm**: Kiểm thử hiển thị danh sách và tìm kiếm
- **Phân trang**: Kiểm thử chức năng phân trang
- **Cập nhật sản phẩm**: Kiểm thử chỉnh sửa thông tin sản phẩm
- **Tải ảnh sản phẩm**: Kiểm thử upload ảnh
- **Xóa ảnh sản phẩm**: Kiểm thử xóa ảnh
- **Xóa sản phẩm**: Kiểm thử xóa sản phẩm
- **Bật/tắt sản phẩm**: Kiểm thử trạng thái sản phẩm

### 2. Giỏ hàng và đặt hàng (Cart-Order)
- **Thêm sản phẩm vào giỏ hàng**: Kiểm thử thêm sản phẩm
- **Xóa sản phẩm khỏi giỏ hàng**: Kiểm thử xóa sản phẩm
- **Cập nhật số lượng**: Kiểm thử thay đổi số lượng sản phẩm
- **Đặt hàng**: Kiểm thử quy trình đặt hàng hoàn chỉnh
- **Icon số lượng giỏ hàng**: Kiểm thử hiển thị số lượng
- **Cookie**: Kiểm thử lưu trữ thông tin giỏ hàng


## 🐛 Troubleshooting

### Lỗi thường gặp
1. **Chrome Driver không tương thích**: Update Chrome browser hoặc ChromeDriver
2. **Excel file không tìm thấy**: Kiểm tra đường dẫn trong base classes
3. **Web application không chạy**: Đảm bảo web app đang hoạt động
4. **Test timeout**: Tăng thời gian wait trong WebDriverWait

### Debug
- Sử dụng `Thread.Sleep()` để debug UI interactions
- Kiểm tra console output để xem log messages
- Sử dụng Visual Studio debugger để step-through code



