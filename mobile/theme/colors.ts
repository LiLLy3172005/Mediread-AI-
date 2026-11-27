/**
 * ============================================================================
 * [UI/UX DESIGN - HỆ THỐNG MÀU SẮC]
 * Định nghĩa bảng màu chủ đạo cho toàn bộ ứng dụng MediRead AI.
 * Thiết kế theo chuẩn y tế, độ tương phản cao, dịu mắt và dễ đọc cho người lớn tuổi.
 * ============================================================================
 */
export const Colors = {
  // --- 1. Nhóm màu thương hiệu Y tế (Medical Teal) ---
  primary: '#0B6B73',        // Màu xanh ngọc y tế chủ đạo (dùng cho nút bấm, viền nổi bật)
  primaryDark: '#073F46',    // Màu xanh đậm (dùng cho tiêu đề lớn, thanh điều hướng)
  primaryLight: '#DDEEEB',   // Màu xanh nhạt (dùng làm nền cho badge, icon box)
  primaryPale: '#F2F8F7',    // Màu nền phụ siêu nhạt (tạo cảm giác dịu mắt)
  accent: '#159B91',         // Màu xanh ngọc sáng (tạo điểm nhấn khi tương tác)

  // --- 2. Nhóm màu nền & Bề mặt (Canvas & Surfaces) ---
  background: '#F8FAFA',     // Màu nền toàn màn hình (trắng ngà chống chói mắt)
  card: '#FFFFFF',           // Màu nền thẻ nội dung (trắng tinh giúp nổi bật chữ)
  surface: '#F4F8F7',        // Màu nền khối nội dung phụ
  border: '#DDEEEB',         // Màu đường viền khung thẻ (nhẹ nhàng, không gây rối mắt)
  line: '#E4EAE8',           // Màu đường kẻ phân cách

  // --- 3. Nhóm màu chữ (Typography) ---
  textMain: '#14283A',       // Chữ chính (xanh đen đậm, tương phản cao đạt chuẩn WCAG AAA)
  textMuted: '#5B6B77',      // Chữ phụ (mô tả, ngày giờ, thông tin bổ sung)
  textSubtle: '#8C9A9E',     // Chữ gợi ý mờ (placeholder, ghi chú nhỏ)
  white: '#FFFFFF',          // Màu trắng thuần

  // --- 4. Nhóm màu cờ lâm sàng (Clinical Flags - Kết quả xét nghiệm) ---
  // Cờ báo chỉ số CAO (Cảnh báo màu đỏ)
  highBg: '#FEE2E2',         // Nền đỏ nhạt
  highText: '#DC2626',       // Chữ đỏ đậm cảnh báo
  highBorder: 'rgba(220, 38, 38, 0.3)',

  // Cờ báo chỉ số THẤP (Màu xanh dương)
  lowBg: '#EFF6FF',          // Nền xanh dương nhạt
  lowText: '#1D4ED8',        // Chữ xanh dương đậm
  lowBorder: 'rgba(29, 78, 216, 0.3)',

  // Cờ báo chỉ số BÌNH THƯỜNG (Màu xanh lá)
  normalBg: '#DCFCE7',       // Nền xanh lá nhạt
  normalText: '#15803D',     // Chữ xanh lá an toàn
  normalBorder: 'rgba(21, 128, 61, 0.2)',

  // Cờ cảnh báo lưu ý / Tương tác thuốc (Màu cam)
  warningBg: '#FDF1DC',      // Nền cam nhạt
  warningText: '#C2410C',    // Chữ cam cảnh báo
  warningBorder: 'rgba(194, 65, 12, 0.3)',

  // Cờ trạng thái chưa xác định
  unknownBg: '#F3F4F6',      // Nền xám nhạt
  unknownText: '#4B5563',    // Chữ xám
};
