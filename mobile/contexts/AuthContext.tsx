/**
 * ============================================================================
 * [STATE MANAGEMENT - QUẢN LÝ TRẠNG THÁI XÁC THỰC & PHIÊN ĐĂNG NHẬP (AUTH)]
 * Quản lý trạng thái tài khoản người dùng trên toàn bộ ứng dụng di động:
 *  1. `user`: Thông tin cá nhân của người bệnh hoặc người chăm sóc (Họ tên, SĐT, role).
 *  2. `token`: Chuỗi mã JWT xác thực dùng để gửi kèm trong các yêu cầu gọi API.
 *  3. `login`, `register`, `logout`: Các hành động thay đổi trạng thái đăng nhập.
 *  4. `refreshProfile`: Đồng bộ lại thông tin mới nhất từ cơ sở dữ liệu về app.
 * ============================================================================
 */

import React, { createContext, useContext, useState, useEffect, ReactNode } from 'react';
import { api } from '../services/api';
import { Profile } from '../types';

// Định nghĩa cấu trúc kiểu dữ liệu cho AuthContext
interface AuthContextType {
  user: Profile | null;       // Dữ liệu người dùng hiện tại (null nếu chưa đăng nhập)
  token: string | null;       // Mã JWT xác thực API
  loading: boolean;           // Cờ báo hiệu đang tải (để hiển thị màn hình chờ Splash/Loading)
  login: (payload: { user_id?: string; phone?: string; password?: string }) => Promise<void>;
  register: (payload: { full_name: string; phone?: string; password: string; birth_year?: number; sex?: string; role?: string }) => Promise<void>;
  logout: () => Promise<void>;
  refreshProfile: () => Promise<void>;
}

// Khởi tạo Context với các giá trị mặc định ban đầu
const AuthContext = createContext<AuthContextType>({
  user: null,
  token: null,
  loading: true,
  login: async () => {},
  register: async () => {},
  logout: async () => {},
  refreshProfile: async () => {},
});

/**
 * AuthProvider: Component bọc toàn bộ App để cung cấp trạng thái đăng nhập cho mọi màn hình
 */
export const AuthProvider = ({ children }: { children: ReactNode }) => {
  // 1. Khai báo các State cốt lõi
  const [user, setUser] = useState<Profile | null>(null);
  const [token, setToken] = useState<string | null>(null);
  const [loading, setLoading] = useState<boolean>(true);

  // 2. Khởi tạo phiên đăng nhập khi mở app: Kiểm tra xem trước đó đã lưu Token trong máy chưa
  const initAuth = async () => {
    try {
      const savedToken = await api.initToken();
      if (savedToken) {
        setToken(savedToken);
        // Nếu có token hợp lệ -> Gọi API lấy thông tin người dùng (/api/v1/auth/me)
        const me = await api.getMe();
        setUser(me);
      } else {
        setToken(null);
        setUser(null);
      }
    } catch (e) {
      console.warn('Init auth failed:', e);
      await api.clearToken();
      setToken(null);
      setUser(null);
    } finally {
      // Kết thúc quá trình kiểm tra phiên ban đầu
      setLoading(false);
    }
  };

  // Tự động chạy hàm kiểm tra phiên ngay khi App được bật lên
  useEffect(() => {
    initAuth();
  }, []);

  // 3. Hàm Đăng Nhập: Gửi thông tin đăng nhập lên server -> Nhận token và profile -> Cập nhật State
  const login = async (payload: { user_id?: string; phone?: string; password?: string }) => {
    setLoading(true);
    try {
      const res = await api.login(payload);
      setToken(res.access_token);
      setUser(res.profile);
    } finally {
      setLoading(false);
    }
  };

  // 4. Hàm Đăng Ký: Tạo tài khoản mới -> Tự động đăng nhập và cập nhật State người dùng
  const register = async (payload: { full_name: string; phone?: string; password: string; birth_year?: number; sex?: string; role?: string }) => {
    setLoading(true);
    try {
      const res = await api.register(payload);
      setToken(res.access_token);
      setUser(res.profile);
    } finally {
      setLoading(false);
    }
  };

  // 5. Hàm Đăng Xuất: Xóa sạch token khỏi bộ nhớ thiết bị và reset State về trạng thái chưa đăng nhập
  const logout = async () => {
    await api.clearToken();
    setToken(null);
    setUser(null);
  };

  // 6. Hàm Làm Mới Hồ Sơ: Tải lại thông tin mới nhất từ máy chủ (ví dụ khi vừa cập nhật SĐT, họ tên)
  const refreshProfile = async () => {
    try {
      const me = await api.getMe();
      setUser(me);
    } catch {}
  };

  // Truyền toàn bộ State và các hàm xử lý xuống cho các màn hình con sử dụng
  return (
    <AuthContext.Provider value={{ user, token, loading, login, register, logout, refreshProfile }}>
      {children}
    </AuthContext.Provider>
  );
};

// Custom Hook tiện ích: Dùng `const { user, logout } = useAuth();` ở bất kỳ component nào
export const useAuth = () => useContext(AuthContext);
