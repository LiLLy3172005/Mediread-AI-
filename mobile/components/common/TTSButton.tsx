/**
 * ============================================================================
 * [PRESENTATION & UI COMPONENT - NÚT ĐỌC TO GIỌNG NÓI TRỢ NĂNG (TTS BUTTON)]
 * Nút bấm tích hợp công nghệ Text-to-Speech (Chuyển văn bản thành giọng nói):
 *  - Giúp người cao tuổi mắt kém hoặc người không rành chữ bấm nghe đọc to nội dung.
 *  - Tự động lấy tốc độ đọc `ttsRate` từ State Management (`usePreferences`).
 *  - Hỗ trợ đổi trạng thái phát/dừng (Play/Stop) kèm icon sinh động.
 * ============================================================================
 */

import React, { useState } from 'react';
import { TouchableOpacity, StyleSheet } from 'react-native';
import { AppText as Text } from './AppText';
import { Volume2, VolumeX } from 'lucide-react-native';
import { speechService } from '../../services/speech';
import { usePreferences } from '../../contexts/PreferencesContext';
import { Colors } from '../../theme/colors';

interface TTSButtonProps {
  text: string;         // Đoạn văn bản cần đọc to
  label?: string;       // Nhãn chữ trên nút (mặc định là 'Nghe')
  compact?: boolean;    // Chế độ thu nhỏ (chỉ hiện icon loa, không hiện chữ)
}

export const TTSButton: React.FC<TTSButtonProps> = ({ text, label = 'Nghe', compact = false }) => {
  // Lấy tốc độ đọc từ State Management
  const { ttsRate } = usePreferences();
  // State cục bộ lưu trạng thái: Đang phát âm thanh hay đang dừng
  const [isPlaying, setIsPlaying] = useState(false);

  // Xử lý khi người dùng nhấn nút loa
  const handlePress = async () => {
    if (isPlaying) {
      // Nếu đang nói -> Dừng lại ngay
      await speechService.stop();
      setIsPlaying(false);
    } else {
      // Bắt đầu đọc văn bản với tốc độ ttsRate đã cài đặt
      setIsPlaying(true);
      await speechService.speak(text, ttsRate);
      setIsPlaying(false); // Kết thúc đọc
    }
  };

  return (
    <TouchableOpacity
      onPress={handlePress}
      activeOpacity={0.7}
      style={[styles.container, compact && styles.compact, isPlaying && styles.playing]}
    >
      {/* Icon Loa: Đang phát thì hiện VolumeX (để bấm dừng), đang tắt thì hiện Volume2 */}
      {isPlaying ? (
        <VolumeX size={compact ? 15 : 17} color={isPlaying ? '#FFFFFF' : Colors.primary} style={{ flexShrink: 0 }} />
      ) : (
        <Volume2 size={compact ? 15 : 17} color={isPlaying ? '#FFFFFF' : Colors.primary} style={{ flexShrink: 0 }} />
      )}
      {!compact && (
        <Text style={[styles.text, isPlaying && styles.textPlaying]} numberOfLines={1} allowFontScaling={false}>
          {isPlaying ? 'Dừng' : label}
        </Text>
      )}
    </TouchableOpacity>
  );
};

const styles = StyleSheet.create({
  container: {
    flexDirection: 'row',
    alignItems: 'center',
    justifyContent: 'center',
    gap: 6,
    paddingVertical: 7,
    paddingHorizontal: 12,
    borderRadius: 20,
    backgroundColor: '#E6F4F2',
    borderWidth: 1,
    borderColor: Colors.border,
    flexShrink: 0,
  },
  compact: {
    paddingVertical: 6,
    paddingHorizontal: 8,
  },
  playing: {
    backgroundColor: Colors.primary,
    borderColor: Colors.primary,
  },
  text: {
    color: Colors.primaryDark,
    fontSize: 13,
    fontWeight: '700',
  },
  textPlaying: {
    color: '#FFFFFF',
  },
});
