# Excel Trace Source

**Where did this number come from?**
A small VBA add-in for Excel: click a formula cell and see the exact cell it reads from,
jump there, jump back, and even edit that source cell without leaving the sheet you are on.

[English](#english) · [Tiếng Việt](#tiếng-việt)

---

## English

### Why

In planning and reporting work, one number in a summary is often the end of a long chain of
formulas across sheets and workbooks. When it looks wrong, Excel's *Trace Precedents* only shows
arrows one level at a time, and with lookups (VLOOKUP, HLOOKUP, INDEX...) it points at the whole
table, not the one cell the lookup actually returns.

### What it does

| Action | What happens |
|---|---|
| Click a formula cell | The status bar shows the source cell and its value |
| `Ctrl+Shift+D` | Go to the source cell (if there are several, pick one from a list) |
| `Ctrl+Shift+V` | Go back to where you jumped from (remembers up to 50 jumps) |
| `Ctrl+Shift+N` | Reverse: which formulas in this workbook take their value from the selected cell |
| `Ctrl+Shift+E` | Edit the source cell in a small box, without leaving your sheet. If the source is itself a formula, you can step deeper to the cell that was actually typed in |
| `Ctrl+Shift+Z` | Undo the last `Ctrl+Shift+E` edit (last 30 edits) |

- Understands **HLOOKUP, VLOOKUP, XLOOKUP, INDEX, OFFSET, INDIRECT**: it finds the exact cell the lookup returns, not the whole table.
- Also handles plain references such as `='Data'!B12` or `SUM(C5:C9)`, other sheets, and other open workbooks.
- Read-only, except `Ctrl+Shift+E` / `Ctrl+Shift+Z`, which change only the one cell you confirm.

### Install

Desktop Excel (Mac or Windows). VBA does not run in Excel on the web.

1. Download `src/TraceSource.bas` and `src/CTraceEvents.cls`.
2. Open the Visual Basic Editor
   (Windows: `Alt+F11`; Mac: **Tools › Macro › Visual Basic Editor**).
3. Select a workbook (a new blank one is fine), then **File › Import File…** and import both files.
4. Save that workbook as an **Excel Add-in (`.xlam`)** and turn it on in the Add-ins dialog,
   or keep the code in your Personal Macro Workbook.
5. It turns on automatically when the file opens. You can also run the macros `TraceOn` / `TraceOff`.

### Good to know

- If the source is in a **closed workbook**, open that workbook first.
- `Ctrl+Shift+N` searches the **current workbook** only.
- Like any macro that edits cells, `Ctrl+Shift+E` clears Excel's normal Undo list; use `Ctrl+Shift+Z` instead.
- In recent Microsoft 365 versions, `Ctrl+Shift+V` is Excel's own *Paste Values* shortcut. While Trace Source is on,
  it is used for "go back". Run `TraceOff` to get it back, or change `KEY_BACK` at the top of `TraceSource.bas`.

---

## Tiếng Việt

### Vì sao có tool này

Trong công việc kế hoạch và báo cáo, một con số trong file tổng hợp thường là điểm cuối của cả
một chuỗi công thức qua nhiều sheet, nhiều file. Khi số có vẻ sai, *Trace Precedents* của Excel
mỗi lần chỉ hiện một tầng mũi tên, và với hàm tra cứu (VLOOKUP, HLOOKUP, INDEX...) nó chỉ vào cả
bảng chứ không chỉ đúng ô mà hàm thực sự lấy ra.

### Tool làm được gì

| Thao tác | Kết quả |
|---|---|
| Bấm vào ô có công thức | Thanh trạng thái hiện ô nguồn và giá trị của nó |
| `Ctrl+Shift+D` | Nhảy tới ô nguồn (nếu có nhiều nguồn thì chọn từ danh sách) |
| `Ctrl+Shift+V` | Quay lại chỗ vừa nhảy đi (nhớ tối đa 50 lần nhảy) |
| `Ctrl+Shift+N` | Chiều ngược lại: những công thức nào trong file đang lấy giá trị từ ô đang chọn |
| `Ctrl+Shift+E` | Sửa ô nguồn trong một hộp nhỏ, không cần rời sheet đang xem. Nếu ô nguồn cũng là công thức, có thể đi sâu tiếp tới ô được gõ tay |
| `Ctrl+Shift+Z` | Hoàn tác lần sửa `Ctrl+Shift+E` gần nhất (nhớ 30 lần) |

- Hiểu được **HLOOKUP, VLOOKUP, XLOOKUP, INDEX, OFFSET, INDIRECT**: tìm đúng ô mà hàm tra cứu trả về, không phải cả bảng.
- Xử lý cả tham chiếu thường như `='Data'!B12` hay `SUM(C5:C9)`, sang sheet khác và file khác đang mở.
- Chỉ đọc, trừ `Ctrl+Shift+E` / `Ctrl+Shift+Z`: hai phím này chỉ sửa đúng một ô bạn đã xác nhận.

### Cài đặt

Dùng cho Excel bản desktop (Mac hoặc Windows). VBA không chạy trên Excel bản web.

1. Tải `src/TraceSource.bas` và `src/CTraceEvents.cls`.
2. Mở Visual Basic Editor (Windows: `Alt+F11`; Mac: **Tools › Macro › Visual Basic Editor**).
3. Chọn một workbook (file trắng mới cũng được), vào **File › Import File…** và import cả hai file.
4. Lưu workbook đó dưới dạng **Excel Add-in (`.xlam`)** rồi bật trong hộp thoại Add-ins,
   hoặc để code trong Personal Macro Workbook.
5. Tool tự bật khi mở file. Có thể chạy macro `TraceOn` / `TraceOff` để bật/tắt.

### Lưu ý

- Nếu ô nguồn nằm trong **file đang đóng**, hãy mở file đó trước.
- `Ctrl+Shift+N` chỉ tìm trong **file hiện tại**.
- Giống mọi macro sửa ô, `Ctrl+Shift+E` sẽ xoá lịch sử Undo bình thường của Excel; hãy dùng `Ctrl+Shift+Z` để hoàn tác.
- Trên Microsoft 365 bản mới, `Ctrl+Shift+V` là phím tắt *Paste Values* có sẵn của Excel. Khi Trace Source đang bật,
  phím này được dùng để "quay lại". Chạy `TraceOff` để lấy lại, hoặc đổi `KEY_BACK` ở đầu file `TraceSource.bas`.

---

## Feedback

Found a formula it can't trace, or have an idea? Please open an [Issue](../../issues).

Gặp công thức mà tool chưa lần ra được, hoặc có ý tưởng góp ý? Hãy mở một [Issue](../../issues) nhé.
