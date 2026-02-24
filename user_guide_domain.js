/** User Guide domain (P2 phase 4 split) */

function setupGuide_() {
  buildUserGuideSheet_(false, false);
}

function uiBuildUserGuide() {
  buildUserGuideSheet_(true, true);
}

function apiBuildUserGuide() {
  enforceAdminApiAccess_();
  buildUserGuideSheet_(false, false);
  return { ok: true };
}

function styleGuideSheetPro_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(APP.SHEETS.GUIDE);
  if (!sh) return;
  buildUserGuideSheet_(false, false);
}

function buildUserGuideSheet_(activateAfterBuild, showAlert) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(APP.SHEETS.GUIDE);
  if (!sh) sh = ss.insertSheet(APP.SHEETS.GUIDE);

  sh.clear();
  sh.clearConditionalFormatRules();
  sh.setHiddenGridlines(true);
  sh.setTabColor("#2563EB");

  // Canvas (dashboard-like with gutters)
  sh.setColumnWidths(1, 1, 28);   // A padding
  sh.setColumnWidths(2, 1, 260);  // B
  sh.setColumnWidths(3, 1, 260);  // C
  sh.setColumnWidths(4, 1, 260);  // D
  sh.setColumnWidths(5, 1, 260);  // E
  sh.setColumnWidths(6, 1, 18);   // F gutter
  sh.setColumnWidths(7, 1, 260);  // G
  sh.setColumnWidths(8, 1, 260);  // H
  sh.setColumnWidths(9, 1, 260);  // I
  sh.setColumnWidths(10, 1, 260); // J
  sh.setColumnWidths(11, 1, 28);  // K padding

  sh.getRange("A1:K260")
    .setBackground("#0B1220")
    .setFontFamily("Inter")
    .setFontSize(10)
    .setFontColor("#E5E7EB")
    .setVerticalAlignment("TOP")
    .setWrap(true);

  // Hero
  sh.getRange("B2:J3")
    .merge()
    .setValue("Growth OS — User Guide (Dark Studio + Sidebar)")
    .setBackground("#0F172A")
    .setFontColor("#F9FAFB")
    .setFontWeight("bold")
    .setFontSize(18)
    .setHorizontalAlignment("LEFT")
    .setVerticalAlignment("MIDDLE")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  sh.getRange("B4:H4")
    .merge()
    .setValue("Tài liệu hướng dẫn toàn bộ flow sử dụng hiện tại: setup → daily loop → weekly review → dashboard.")
    .setFontColor("#94A3B8")
    .setFontSize(10);

  sh.getRange("I4:J4")
    .merge()
    .setValue(`Updated: ${fmt_(new Date())}`)
    .setHorizontalAlignment("RIGHT")
    .setFontColor("#93C5FD")
    .setFontWeight("bold");

  // Quick cards (2-column)
  guideCard_(sh, "B6:E11", "Quick Start (3 bước)",
    "1. 🎬 Growth OS → Setup / Reset\n" +
    "2. (Khuyến nghị) Apply UI Theme (Pro)\n" +
    "3. Mở sidebar và bắt đầu log\n\n" +
    "Flow đúng: Video Log trước → Daily KPI autofill sau.", "#2563EB");

  guideCard_(sh, "G6:J11", "Bạn làm việc ở đâu?",
    "Sidebar (log nhanh): Quick Add, Video Log, Daily KPI, Weekly Review\n\n" +
    "Sheets (database/review): Ideas, Videos, KPI_Daily, Weekly_Review, Dashboard", "#14B8A6");

  // TOC
  sh.getRange("B13:J13")
    .merge()
    .setValue("Mục lục")
    .setBackground("#111827")
    .setFontColor("#F9FAFB")
    .setFontWeight("bold")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange("B14:J16")
    .merge()
    .setValue(
      "0) Setup lần đầu  •  1) Tổng quan UI  •  2) Daily loop  •  3) Weekly loop  •  " +
      "4) Idea → Video pipeline  •  5) Dashboard  •  6) Best practices  •  7) Lịch dùng tối ưu"
    )
    .setBackground("#0F172A")
    .setFontColor("#CBD5E1")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  let row = 18;
  row = guideSection_(sh, row, "0) Cài đặt / Setup lần đầu",
    "1. Mở Google Sheet\n" +
    "2. Menu 🎬 Growth OS → Setup / Reset\n" +
    "   • Tạo đủ sheets: Ideas, Videos, KPI_Daily, Weekly_Review, Deals, Tasks, Settings, Dashboard (build khi cần) + User_Guide\n" +
    "   • Tạo nền tảng dữ liệu và UI cơ bản\n" +
    "3. (Khuyến nghị) Menu 🎬 Growth OS → Apply UI Theme (Pro)\n" +
    "4. Menu 🎬 Growth OS → Upgrade KPI_Daily (Studio UI) (nếu bạn đã chạy patch KPI sheet)\n\n" +
    "Khi xong, mở sidebar bằng menu custom 🎬 Growth OS → Open Dashboard (sidebar).", "#2563EB", 118);

  row = guideSection_(sh, row, "1) Tổng quan UI: bạn làm việc ở đâu?",
    "A) Sidebar (Growth OS) — nơi log nhanh\n" +
    "• Quick Add (Idea)\n" +
    "• Video Log\n" +
    "• Daily KPI (Presets + Autofill + Stats)\n" +
    "• Weekly Review (Build/Update)\n" +
    "• Settings (mở sheet settings)\n\n" +
    "B) Sheets — nơi review / database\n" +
    "• Ideas: kho ý tưởng\n" +
    "• Videos: database video đã đăng\n" +
    "• KPI_Daily: nhật ký daily KPI (console + append-only)\n" +
    "• Weekly_Review: tổng hợp tuần + viết wins/problems/next_actions\n" +
    "• Dashboard: overview tuần", "#14B8A6", 160);

  row = guideSection_(sh, row, "2) Quy trình dùng hằng ngày (Daily loop)",
    "Bước 1 — Log video (nếu hôm nay có đăng)\n" +
    "• Vào tab Video Log (sidebar)\n" +
    "• Nhập Date Posted, Channel, Platform, Hook style, Title, Duration, Link (tuỳ), Metrics (views/watch/retention/rpm/revenue)\n" +
    "• Bấm Add Video\n" +
    "Kết quả: thêm 1 dòng vào sheet Videos + có week_key để tổng hợp tuần.\n\n" +
    "Bước 2 — Log Daily KPI (mỗi ngày 1 lần)\n" +
    "A. Chọn ngày: mặc định hôm nay; đổi date sẽ autofill metrics từ Videos trong ngày đó.\n" +
    "B. Presets (nhanh): Rest / Production / Sprint / Breach.\n" +
    "C. Nhập effort fields: videos_posted, deep_work_hours, podcast_posts, empathy_posts, dopamine_breach, notes.\n" +
    "D. Bấm Log KPI → thêm 1 dòng vào KPI_Daily và cập nhật stats (streak / this week).\n\n" +
    "Quy tắc: KPI tối giản, chỉ 30–60 giây mỗi ngày.", "#8B5CF6", 228);

  row = guideSection_(sh, row, "3) Quy trình dùng theo tuần (Weekly loop)",
    "Bước 1 — Update Weekly Review (tự động tổng hợp)\n" +
    "• Vào tab Weekly Review (sidebar)\n" +
    "• Week Key để trống để lấy tuần hiện tại (hoặc nhập dạng 2026-W09)\n" +
    "• Bấm Build / Update\n" +
    "Kết quả: Weekly_Review được upsert với videos posted, podcast posts, empathy posts, total views, avg watch/retention, revenue.\n\n" +
    "Bước 2 — Viết review text thủ công trong sheet Weekly_Review\n" +
    "• wins: cái gì hiệu quả\n" +
    "• problems: vướng ở đâu (dopamine, kỷ luật, workflow, content...)\n" +
    "• next_actions: tuần sau làm gì cụ thể (3–7 bullet)\n\n" +
    "Đây là bước biến data thành quyết định.", "#F59E0B", 190);

  row = guideSection_(sh, row, "4) Quy trình “Idea → Video” (Content pipeline)",
    "A) Bỏ idea vào kho (tab Quick Add)\n" +
    "• Channel\n" +
    "• Topic / Hook\n" +
    "• Priority 1–5\n" +
    "• Tags\n" +
    "• Notes\n" +
    "• Add Idea\n\n" +
    "B) Lọc & chọn idea để sản xuất (sheet Ideas)\n" +
    "• Filter theo priority\n" +
    "• Chuyển trạng thái: backlog → scripted → produced → posted\n" +
    "• Khi posted: nhớ log sang Videos", "#EC4899", 168);

  row = guideSection_(sh, row, "5) Dashboard dùng để làm gì?",
    "Sheet Dashboard là “màn hình tổng chỉ huy”:\n" +
    "• KPI tuần (posts, views, revenue, deep work, breaches)\n" +
    "• Top videos tuần\n" +
    "• Weekly trend (Mon–Sun)\n\n" +
    "Cách dùng:\n" +
    "• Menu 🎬 Growth OS → Build Dashboard\n" +
    "• Mỗi lần weekly review, chạy 1 lần để refresh.", "#06B6D4", 132);

  row = guideSection_(sh, row, "6) Best practices để không lệch hệ thống",
    "• Video Log trước → KPI autofill sau (đúng flow)\n" +
    "• KPI_Daily: 1 ngày 1 dòng (tránh trùng)\n" +
    "• Nếu lỡ log 2 lần/ngày: ghi note “duplicate”; có thể patch auto-upsert theo date sau\n" +
    "• Header fields trong sheet phải đúng (đặc biệt: avg_watch_sec, retention_1_3, revenue_usd, date_posted)", "#22C55E", 122);

  row = guideSection_(sh, row, "7) Lịch dùng tối ưu (gợi ý)",
    "Mỗi ngày (3 phút)\n" +
    "• Log video (nếu có)\n" +
    "• Log KPI (presets + note 1 câu)\n\n" +
    "Mỗi thứ 6 (20 phút)\n" +
    "• Build Weekly Review\n" +
    "• Viết wins / problems / next_actions\n" +
    "• Build Dashboard", "#EF4444", 124);

  row = guideSection_(sh, row, "Gợi ý nâng cấp tiếp theo",
    "Bạn có thể thêm một “Operating Manual v1.0” dạng checklist (Daily / Weekly / Monthly) để pin ngay trong sheet này hoặc tạo sheet riêng.", "#64748B", 76);

  // Footer
  sh.getRange(row, 2, 1, 9)
    .merge()
    .setValue("Tip: Sheet này là tài liệu hướng dẫn. Dữ liệu vận hành chính vẫn nằm ở Ideas / Videos / KPI_Daily / Weekly_Review.")
    .setBackground("#0F172A")
    .setFontColor("#94A3B8")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(row, 34);

  // Global borders for content canvas for a cleaner frame
  sh.getRange(1, 2, Math.max(row, 30), 9)
    .setBorder(false, false, false, false, false, false);

  if (activateAfterBuild) ss.setActiveSheet(sh);
  if (showAlert) SpreadsheetApp.getUi().alert("User Guide sheet built ✅");
  return sh;
}

function guideCard_(sh, a1, title, body, accent) {
  const r = sh.getRange(a1);
  r.setBackground("#0F172A")
    .setBorder(true, true, true, true, true, true, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  const row = r.getRow();
  const col = r.getColumn();

  sh.getRange(row, col, 1, r.getNumColumns())
    .merge()
    .setValue(title)
    .setFontWeight("bold")
    .setFontColor("#F9FAFB")
    .setBackground(accent)
    .setHorizontalAlignment("LEFT")
    .setVerticalAlignment("MIDDLE");

  sh.getRange(row + 1, col, r.getNumRows() - 1, r.getNumColumns())
    .merge()
    .setValue(body)
    .setBackground("#0F172A")
    .setFontColor("#CBD5E1")
    .setVerticalAlignment("TOP");

  sh.setRowHeight(row, 28);
  for (let rr = row + 1; rr <= row + r.getNumRows() - 1; rr++) sh.setRowHeight(rr, 26);
}

function guideSection_(sh, startRow, title, body, accent, bodyHeight) {
  sh.getRange(startRow, 2, 1, 9)
    .merge()
    .setValue(title)
    .setBackground(accent)
    .setFontColor("#FFFFFF")
    .setFontWeight("bold")
    .setFontSize(11)
    .setBorder(true, true, false, true, false, false, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID);

  sh.getRange(startRow + 1, 2, 1, 9)
    .merge()
    .setValue(body)
    .setBackground("#0F172A")
    .setFontColor("#E2E8F0")
    .setBorder(false, true, true, true, true, false, "#1F2A44", SpreadsheetApp.BorderStyle.SOLID)
    .setVerticalAlignment("TOP");

  sh.setRowHeight(startRow, 30);
  sh.setRowHeight(startRow + 1, bodyHeight || 120);

  // Spacer row (breathing room)
  sh.getRange(startRow + 2, 2, 1, 9).merge().setBackground("#0B1220");
  sh.setRowHeight(startRow + 2, 10);

  return startRow + 3;
}
