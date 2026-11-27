/**
 * ============================================================================
 * [PRESENTATION & UI COMPONENT - STATUS BADGE CỜ LÂM SÀNG XÉT NGHIỆM]
 * Thành phần hiển thị huy hiệu trạng thái của từng chỉ số xét nghiệm y tế:
 *  - Bình thường (✓ Normal): Màu xanh lá, biểu thị chỉ số an toàn.
 *  - CAO (▲ High): Màu đỏ cảnh báo, biểu thị chỉ số vượt ngưỡng trên.
 *  - THẤP (▼ Low): Màu xanh dương, biểu thị chỉ số dưới ngưỡng dưới.
 *  - Sát ngưỡng (~ Borderline): Màu cam nhạt, chỉ số chênh lệch rất nhỏ (dao động sinh lý).
 * ============================================================================
 */

import React from 'react';
import { View, StyleSheet } from 'react-native';
import { AppText as Text } from './AppText';
import { Colors } from '../../theme/colors';

interface StatusBadgeProps {
  flag?: string | null; // Cờ y tế: 'HIGH', 'LOW', 'NORMAL', 'BORDERLINE'
  label?: string;       // Nhãn chữ hiển thị tùy chỉnh (nếu muốn ghi đè)
}

export const StatusBadge: React.FC<StatusBadgeProps> = ({ flag, label }) => {
  const flagUpper = String(flag || '').toUpperCase();

  // 1. Phân loại trạng thái chỉ số
  const isBorderline = flagUpper === 'BORDERLINE' || flagUpper === 'B' || label === 'Sát ngưỡng';
  const isHigh = !isBorderline && (flagUpper === 'H' || flagUpper === 'HIGH');
  const isLow = !isBorderline && (flagUpper === 'L' || flagUpper === 'LOW');
  const isNormal = !isBorderline && (flagUpper === 'N' || flagUpper === 'NORMAL');

  // 2. Trường hợp sát ngưỡng (Cam - Không đáng lo ngại)
  if (isBorderline) {
    return (
      <View style={[styles.badge, styles.badgeBorderline]}>
        <Text style={[styles.text, styles.textBorderline]} numberOfLines={1} allowFontScaling={false}>
          ~ {label || 'Sát ngưỡng'}
        </Text>
      </View>
    );
  }

  // 3. Trường hợp chỉ số CAO (Đỏ cảnh báo)
  if (isHigh) {
    return (
      <View style={[styles.badge, styles.badgeHigh]}>
        <Text style={[styles.text, styles.textHigh]} numberOfLines={1} allowFontScaling={false}>
          ▲ {label || 'CAO (H)'}
        </Text>
      </View>
    );
  }

  // 4. Trường hợp chỉ số THẤP (Xanh dương)
  if (isLow) {
    return (
      <View style={[styles.badge, styles.badgeLow]}>
        <Text style={[styles.text, styles.textLow]} numberOfLines={1} allowFontScaling={false}>
          ▼ {label || 'THẤP (L)'}
        </Text>
      </View>
    );
  }

  // 5. Trường hợp chỉ số BÌNH THƯỜNG (Xanh lá an toàn)
  if (isNormal) {
    return (
      <View style={[styles.badge, styles.badgeNormal]}>
        <Text style={[styles.text, styles.textNormal]} numberOfLines={1} allowFontScaling={false}>
          ✓ {label || 'Bình thường'}
        </Text>
      </View>
    );
  }

  // 6. Trường hợp chưa xác định được cờ
  return (
    <View style={[styles.badge, styles.badgeUnknown]}>
      <Text style={[styles.text, styles.textUnknown]} numberOfLines={1} allowFontScaling={false}>
        {label || 'Chưa rõ'}
      </Text>
    </View>
  );
};

const styles = StyleSheet.create({
  badge: {
    paddingVertical: 3,
    paddingHorizontal: 8,
    borderRadius: 14,
    alignSelf: 'flex-start',
    borderWidth: 1,
    flexShrink: 0,
  },
  badgeHigh: {
    backgroundColor: Colors.highBg,
    borderColor: Colors.highBorder,
  },
  badgeLow: {
    backgroundColor: Colors.lowBg,
    borderColor: Colors.lowBorder,
  },
  badgeNormal: {
    backgroundColor: Colors.normalBg,
    borderColor: Colors.normalBorder,
  },
  badgeBorderline: {
    backgroundColor: '#FEF3C7',
    borderColor: '#FDE68A',
  },
  badgeUnknown: {
    backgroundColor: Colors.unknownBg,
    borderColor: '#E5E7EB',
  },
  text: {
    fontSize: 11,
    fontWeight: '800',
  },
  textBorderline: {
    color: '#B45309',
  },
  textHigh: {
    color: Colors.highText,
  },
  textLow: {
    color: Colors.lowText,
  },
  textNormal: {
    color: Colors.normalText,
  },
  textUnknown: {
    color: Colors.unknownText,
  },
});
