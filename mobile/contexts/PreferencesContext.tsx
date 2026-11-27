/**
 * ============================================================================
 * [STATE MANAGEMENT - QUẢN LÝ CẤU HÌNH TRỢ NĂNG & GIAO DIỆN NGƯỜI DÙNG]
 * Quản lý trạng thái toàn cục cho các tùy chọn trợ năng:
 *  1. `fontScale`: Mức phóng to cỡ chữ (100% - 130% - 145%) cho người lớn tuổi.
 *  2. `ttsRate`: Tốc độ giọng đọc trợ năng Text-to-Speech (chậm rãi, dễ nghe).
 *  3. Lưu và khôi phục tự động qua Expo SecureStore để giữ nguyên cài đặt khi mở lại app.
 * ============================================================================
 */

import React, { createContext, useContext, useState, useEffect, useCallback, ReactNode } from 'react';
import { Platform } from 'react-native';
import * as SecureStore from 'expo-secure-store';

// Khóa định danh để lưu vào bộ nhớ an toàn của thiết bị (SecureStore)
const FONT_SCALE_KEY = 'mediread_font_scale';
const TTS_RATE_KEY = 'mediread_tts_rate';

// Định nghĩa kiểu dữ liệu cho Context
interface PreferencesContextType {
  fontScale: number; // Mức phóng to: 1.0 (chuẩn - 100%), 1.30 (lớn - 130%), 1.45 (rất lớn - 145%)
  ttsRate: number;   // Tốc độ đọc: 0.75 (chậm), 0.85 (vừa), 1.0 (bình thường)
  setFontScale: (scale: number) => void; // Hàm cập nhật mức phóng to cỡ chữ
  setTtsRate: (rate: number) => void;   // Hàm cập nhật tốc độ giọng nói
  fs: (baseSize: number) => number;     // Hàm tiện ích: tính cỡ chữ đã phóng to từ cỡ chữ gốc
}

/**
 * Hàm tính toán kích thước chữ thực tế theo tỉ lệ người dùng chọn
 * - Giúp chữ to rõ ràng, không bị tràn màn hình đối với người cao tuổi
 */
const computeScaledSize = (baseSize: number, scale: number): number => {
  let multiplier = 1.25;
  if (scale >= 1.40) {
    multiplier = 1.65; // Mức rất lớn (145%)
  } else if (scale >= 1.20) {
    multiplier = 1.45; // Mức lớn (130%)
  } else {
    multiplier = 1.25; // Mức chuẩn (100%) - đã được tăng sẵn 25% cho người già
  }
  return Math.round(baseSize * multiplier * 10) / 10;
};

// Khởi tạo Context với giá trị mặc định ban đầu
const PreferencesContext = createContext<PreferencesContextType>({
  fontScale: 1.0,
  ttsRate: 0.85,
  setFontScale: () => {},
  setTtsRate: () => {},
  fs: (size: number) => size,
});

/**
 * Provider bao bọc toàn bộ ứng dụng, chia sẻ state tùy chọn trợ năng cho tất cả màn hình
 */
export const PreferencesProvider = ({ children }: { children: ReactNode }) => {
  // State lưu mức cỡ chữ và tốc độ đọc trong bộ nhớ ứng dụng
  const [fontScale, setFontScaleState] = useState<number>(1.0);
  const [ttsRate, setTtsRateState] = useState<number>(0.85);

  // Khi app khởi động: Đọc lại cài đặt người dùng đã lưu trước đó trong SecureStore
  useEffect(() => {
    (async () => {
      try {
        if (Platform.OS !== 'web') {
          const [savedScale, savedRate] = await Promise.all([
            SecureStore.getItemAsync(FONT_SCALE_KEY),
            SecureStore.getItemAsync(TTS_RATE_KEY),
          ]);
          // Khôi phục cỡ chữ đã lưu
          if (savedScale) {
            const parsed = parseFloat(savedScale);
            if ([1.0, 1.25, 1.3, 1.30, 1.45].includes(parsed)) {
              setFontScaleState(parsed === 1.25 ? 1.30 : parsed);
            }
          }
          // Khôi phục tốc độ đọc đã lưu
          if (savedRate) {
            const parsedRate = parseFloat(savedRate);
            if (!isNaN(parsedRate) && parsedRate >= 0.5 && parsedRate <= 1.5) {
              setTtsRateState(parsedRate);
            }
          }
        }
      } catch {
        // Bỏ qua nếu có lỗi đọc bộ nhớ máy
      }
    })();
  }, []);

  // Hàm thay đổi cỡ chữ: vừa đổi state giao diện, vừa lưu vào bộ nhớ máy
  const setFontScale = useCallback((scale: number) => {
    setFontScaleState(scale);
    try {
      if (Platform.OS !== 'web') {
        SecureStore.setItemAsync(FONT_SCALE_KEY, String(scale));
      }
    } catch {}
  }, []);

  // Hàm thay đổi tốc độ đọc TTS: lưu vào bộ nhớ máy
  const setTtsRate = useCallback((rate: number) => {
    setTtsRateState(rate);
    try {
      if (Platform.OS !== 'web') {
        SecureStore.setItemAsync(TTS_RATE_KEY, String(rate));
      }
    } catch {}
  }, []);

  // Hàm fs: chuyển đổi kích thước chữ gốc sang kích thước đã co giãn
  const fs = useCallback(
    (baseSize: number) => computeScaledSize(baseSize, fontScale),
    [fontScale]
  );

  return (
    <PreferencesContext.Provider value={{ fontScale, ttsRate, setFontScale, setTtsRate, fs }}>
      {children}
    </PreferencesContext.Provider>
  );
};

// Custom Hook tiện ích để gọi nhanh trong bất kỳ component nào: const { fontScale, fs } = usePreferences();
export const usePreferences = () => useContext(PreferencesContext);
