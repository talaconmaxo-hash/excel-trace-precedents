# Excel Trace Source

**Where did this number come from?**
Trace any value in an Excel report back to the original file, sheet and cell it came from.

> **Status:** 💡 Idea stage. I'm sharing the concept first; code will come later.
> Feedback is very welcome (see [Feedback](#feedback)).

[English](#english) · [Tiếng Việt](#tiếng-việt)

---

## English

### The problem

In planning and reporting work, one number in a summary is often the end of a long chain:
a cell points to another sheet, that sheet pulls from another workbook, and that workbook
was pasted from a system export.

When a number looks wrong, you have to click through the formulas one level at a time to
find where it really came from. Excel's built-in *Trace Precedents* shows one step per click
and gets awkward across sheets and workbooks. It's slow, and easy to lose track.

### The idea

Pick a cell, and the tool follows the formula chain all the way back to the raw input,
then shows the whole path in one view:

```text
Summary.xlsx › Report!F12        = SUM(Data!C2:C40)
└─ Summary.xlsx › Data!C17       = '[Input.xlsx]Raw'!D9 * 1.02
   └─ Input.xlsx › Raw!D9        = 1,250   ← original value (typed or pasted)
```

*(Example uses made-up file names and numbers.)*

**Core**
- Follow references across sheets and across workbooks
- Show the full chain as a tree, ending at the original typed or pasted value

**Possible extras**
- Highlight risky spots along the way, e.g. numbers hard-coded inside formulas, or links to missing files
- Export the trace as a simple report

### Who might find this useful

Anyone who maintains multi-layer Excel reports: planners, project managers, analysts, finance teams.

---

## Tiếng Việt

### Vấn đề

Trong công việc kế hoạch và báo cáo, một con số trong file tổng hợp thường là điểm cuối của
cả một chuỗi: ô này trỏ sang sheet khác, sheet đó lấy từ một file khác, file đó lại được dán
từ dữ liệu xuất ra từ hệ thống.

Khi thấy một con số có vẻ sai, ta phải bấm lần theo từng công thức, từng tầng một, mới tìm ra
nó thực sự lấy từ đâu. Chức năng *Trace Precedents* có sẵn của Excel mỗi lần bấm chỉ hiện một
bước và khá bất tiện khi đi qua nhiều sheet, nhiều file. Vừa mất thời gian, vừa dễ lạc.

### Ý tưởng

Chọn một ô, tool sẽ lần theo chuỗi công thức về tận dữ liệu gốc, rồi hiển thị toàn bộ đường đi
trong một màn hình (xem ví dụ ở phần English phía trên, tên file và số liệu đều là giả).

**Phần cốt lõi**
- Lần theo tham chiếu qua nhiều sheet và nhiều file
- Hiển thị cả chuỗi dạng cây, dừng ở giá trị gốc được gõ tay hoặc dán vào

**Có thể thêm sau**
- Đánh dấu chỗ rủi ro trên đường đi, ví dụ số gõ cứng trong công thức, hoặc link tới file không còn tồn tại
- Xuất kết quả truy nguồn thành báo cáo đơn giản

### Ai có thể cần

Những ai phải duy trì báo cáo Excel nhiều tầng: planner, PM, chuyên viên phân tích, tài chính.

---

## Feedback

Have you run into this problem? What would you want the tool to show you?
Please open an [Issue](../../issues) and tell me.

Bạn đã từng gặp vấn đề này chưa? Bạn muốn tool hiển thị những gì?
Hãy mở một [Issue](../../issues) để góp ý nhé.
