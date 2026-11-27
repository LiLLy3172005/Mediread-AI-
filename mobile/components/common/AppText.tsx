/**
 * ============================================================================
 * [PRESENTATION & UI COMPONENT - APP TEXT TỰ ĐỘNG CO GIÃN CỠ CHỮ]
 * Thành phần hiển thị chữ thông minh thay thế cho thẻ `<Text>` mặc định của React Native:
 *  - Tự động kết nối với State Management (`usePreferences().fs()`).
 *  - Phóng to kích thước chữ (`fontSize`) và khoảng cách dòng (`lineHeight`) theo thiết lập
 *    của người cao tuổi mà không làm vỡ giao diện.
 *  - Hỗ trợ cờ `fixedSize` nếu có những vị trí icon/ký hiệu cần giữ cố định kích thước.
 * ============================================================================
 */

import React from 'react';
import { Text as RNText, TextProps, StyleSheet } from 'react-native';
import { usePreferences } from '../../contexts/PreferencesContext';

export interface AppTextProps extends TextProps {
  fixedSize?: boolean; // Nếu true: Giữ nguyên cỡ chữ gốc, không tự động nhân tỉ lệ phóng to
}

export const AppText: React.FC<AppTextProps> = ({
  style,
  allowFontScaling = false,
  fixedSize = false,
  children,
  ...props
}) => {
  // 1. Lấy hàm tính toán cỡ chữ phóng to `fs` từ State Management Context
  const { fs } = usePreferences();

  // 2. Nếu component yêu cầu giữ kích thước cố định (ví dụ: nhãn nhỏ, icon badge)
  if (fixedSize) {
    return (
      <RNText {...props} style={style} allowFontScaling={allowFontScaling}>
        {children}
      </RNText>
    );
  }

  // 3. Phân tích style được truyền vào (lấy ra fontSize và lineHeight)
  const flat = StyleSheet.flatten(style);
  if (!flat || typeof flat !== 'object') {
    return (
      <RNText {...props} style={style} allowFontScaling={allowFontScaling}>
        {children}
      </RNText>
    );
  }

  // 4. Nếu style có khai báo fontSize -> Tự động nhân tỉ lệ phóng to theo cài đặt người già
  if (flat.fontSize) {
    const scaledFontSize = fs(flat.fontSize);
    const scaledLineHeight = flat.lineHeight ? Math.round(fs(flat.lineHeight)) : undefined;

    return (
      <RNText
        {...props}
        style={[
          style,
          {
            fontSize: scaledFontSize,
            ...(scaledLineHeight ? { lineHeight: scaledLineHeight } : {}),
          },
        ]}
        allowFontScaling={allowFontScaling}
      >
        {children}
      </RNText>
    );
  }

  // Mặc định nếu không có fontSize cụ thể
  return (
    <RNText {...props} style={style} allowFontScaling={allowFontScaling}>
      {children}
    </RNText>
  );
};

export { AppText as Text };
export default AppText;
