/**
 * ============================================================================
 * [UI/UX DESIGN - HỆ THỐNG PHÔNG CHỮ & TRỢ NĂNG CO GIÃN KÍCH THƯỚC]
 * Định nghĩa kích thước, độ đậm và chiều cao dòng cho các cấp độ chữ trong app.
 * Có hỗ trợ tham số `fontScale` giúp người cao tuổi có thể phóng to chữ toàn hệ thống.
 * ============================================================================
 */
export const getTypography = (fontScale: number = 1.0) => ({
  // Tiêu đề cực lớn ở trang chính (Home Hero title)
  titleHero: {
    fontSize: Math.round(26 * fontScale),
    fontWeight: '800' as const,
    color: '#073F46',
    lineHeight: Math.round(34 * fontScale),
  },
  // Tiêu đề lớn đầu các trang con (Header Bar)
  titleLarge: {
    fontSize: Math.round(22 * fontScale),
    fontWeight: '800' as const,
    color: '#073F46',
    lineHeight: Math.round(28 * fontScale),
  },
  // Tiêu đề các khối/thẻ nội dung (Card Title)
  titleMedium: {
    fontSize: Math.round(18 * fontScale),
    fontWeight: '700' as const,
    color: '#073F46',
    lineHeight: Math.round(24 * fontScale),
  },
  // Chữ nội dung nhấn mạnh / Tên thuốc / Tên xét nghiệm
  bodyLarge: {
    fontSize: Math.round(16 * fontScale),
    fontWeight: '600' as const,
    color: '#14283A',
    lineHeight: Math.round(24 * fontScale),
  },
  // Chữ nội dung thông thường (Đoạn văn, hướng dẫn)
  bodyRegular: {
    fontSize: Math.round(15 * fontScale),
    fontWeight: '400' as const,
    color: '#14283A',
    lineHeight: Math.round(22 * fontScale),
  },
  // Chữ phụ / Ghi chú ngày tháng, cữ uống thuốc
  bodyMuted: {
    fontSize: Math.round(14 * fontScale),
    fontWeight: '500' as const,
    color: '#5B6B77',
    lineHeight: Math.round(20 * fontScale),
  },
  // Chữ chú thích nhỏ dưới ảnh / Bảng chỉ số
  caption: {
    fontSize: Math.round(12 * fontScale),
    fontWeight: '500' as const,
    color: '#5B6B77',
    lineHeight: Math.round(16 * fontScale),
  },
  // Chữ trên các nút bấm (Button text to rõ, dễ đọc)
  buttonText: {
    fontSize: Math.round(16 * fontScale),
    fontWeight: '700' as const,
    color: '#FFFFFF',
  },
});
