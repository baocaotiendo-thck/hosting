/* Cấu hình lúc chạy cho bản dist (esbuild). Đổi project Supabase chỉ cần sửa file này, không build lại.
   Bản Vite đọc .env (VITE_SUPABASE_URL / VITE_SUPABASE_ANON_KEY) trước, file này chỉ là dự phòng.
   Chỉ đặt khóa anon/publishable — quyền thật nằm ở RLS và các hàm security definer. */
window.APP_CONFIG = {
  SUPABASE_URL: 'https://szhkmtikrmrzjgllxzmx.supabase.co',
  SUPABASE_ANON_KEY: 'sb_publishable_I_mN0vu27vTxDE1bi_K-Bw_JrJkXrUj',
  EMAIL_DOMAIN: '@nhanvien.vn'
};
