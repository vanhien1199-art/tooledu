import XLSX from "xlsx";

export async function onRequestPost({ request, env }) {
  try {
    const body = await request.json();

    const {
      mon_hoc = "",
      lop = "",
      bo_sach = "",
      bai_hoc = "",
      c1 = 0,
      c2 = 0,
      c3 = 0,
      c4 = 0,
      c5 = 0,
      c6 = 0
    } = body;

    if (!mon_hoc || !bai_hoc) {
      return new Response("Vui lòng nhập đủ thông tin môn và bài học.", {
        status: 400
      });
    }

    const header_str =
      "STT|Loại câu hỏi|Độ khó|Mức độ nhận thức|Đơn vị kiến thức|Mức độ đánh giá|Là câu hỏi con của câu hỏi chùm?|Nội dung câu hỏi|Đáp án đúng|Đáp án 1|Đáp án 2|Đáp án 3|Đáp án 4|Đáp án 5|Đáp án 6|Đáp án 7|Đáp án 8|Tags (phân cách nhau bằng dấu ;)|Giải thích|Đảo đáp án|Tính điểm mỗi đáp án đúng|Nhóm đáp án theo từng chỗ trống";

    const prompt = `
HEADER:
${header_str}

Chủ đề: ${bai_hoc}
Môn: ${mon_hoc}
Lớp: ${lop}
Bộ sách: ${bo_sach}

Số lượng cần tạo:
Một lựa chọn: ${c1}
Đúng/Sai: ${c2}
Điền khuyết: ${c3}
Kéo thả: ${c4}
Chùm: ${c5}
Tự luận: ${c6}

--- YÊU CẦU QUAN TRỌNG ---
- Mỗi dòng phải có đúng 21 dấu | → 22 cột.
- Không dùng | trong nội dung.
- Chỉ xuất dữ liệu dạng text thô.
    `;

    // Gọi Gemini API
    const response = await fetch(
      "https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash-latest:generateContent?key=" +
        env.GOOGLE_API_KEY,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          contents: [{ parts: [{ text: prompt }] }]
        })
      }
    );

    const result = await response.json();

    let text = "";
    try {
      text = result.candidates[0].content.parts[0].text;
    } catch {
      return new Response("AI không trả về nội dung", { status: 500 });
    }

    let lines = text.replace(/```/g, "").trim().split("\n");
    lines = lines.slice(1); // bỏ header AI trả về

    const cleaned = [];

    for (let line of lines) {
      let parts = line.split("|");
      if (parts.length > 22) parts = parts.slice(0, 22);
      while (parts.length < 22) parts.push("");
      cleaned.push(parts);
    }

    const header = header_str.split("|");
    const sheetRows = [header, ...cleaned];

    const ws = XLSX.utils.aoa_to_sheet(sheetRows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Sheet1");

    const buf = XLSX.write(wb, { type: "buffer", bookType: "xlsx" });

    return new Response(buf, {
      headers: {
        "Content-Type":
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "Content-Disposition": "attachment; filename=questions.xlsx"
      }
    });
  } catch (err) {
    return new Response("Lỗi server: " + err.message, { status: 500 });
  }
}
