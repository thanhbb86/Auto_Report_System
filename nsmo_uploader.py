import os
import sys
import time
import json
import socket
from datetime import datetime, timedelta
from playwright.sync_api import sync_playwright

from app_paths import get_data_dir, resolve_credentials_path
from nsmo_data_checker import NSMODataChecker


class NSMOUploader:
    """
    Module tự động hóa trình duyệt với Playwright cho Công việc 2 (NSMO):
    - Tự động đăng nhập https://portal.nsmo.vn/Account/Login
    - Chuyển sang https://cbtt.nsmo.vn/
    - Thực hiện 3 nghiệp vụ:
      1. CÔNG BỐ VẬN HÀNH 30 PHÚT -> Thông tin thủy văn (/thongtinthuyvan/index)
         - Đơn vị: Nhà máy thủy điện Bắc Bình
      2. BÁO CÁO SẢN XUẤT -> Nhà máy điện (/BaoCaoSanXuatNhaMayDien)
         - Đơn vị: Nhà máy thủy điện Bắc Bình
         - File: BaoCaoSanXuatNhaMayDien-yyyy-mm-dd.xlsx
      3. BÁO CÁO SẢN XUẤT -> Trạm điện (/BaoCaoSanXuatTram)
         - Đơn vị: Phía 110KV NMĐ Bắc Bình
         - File: BaoCaoSanXuatTram-yyyy-mm-dd.xlsx
    """

    DEFAULT_TARGET_URLS = {
        "thuy_van": "https://cbtt.nsmo.vn/thongtinthuyvan/index",
        "nha_may_dien": "https://cbtt.nsmo.vn/BaoCaoSanXuatNhaMayDien",
        "tram_dien": "https://cbtt.nsmo.vn/BaoCaoSanXuatTram",
    }

    def __init__(self, config: dict, base_dir: str = None):
        self.config = config
        self.nsmo_cfg = config.get("nsmo_config", {})
        self.base_dir = base_dir or str(get_data_dir())
        self.profile_dir = os.path.join(self.base_dir, "browser_profile")
        self.screenshot_dir = os.path.join(self.base_dir, "logs", "screenshots")
        os.makedirs(self.profile_dir, exist_ok=True)
        os.makedirs(self.screenshot_dir, exist_ok=True)
        creds_file = str(resolve_credentials_path(self.nsmo_cfg.get("credentials_file", "")))
        self.checker = NSMODataChecker(self.base_dir, creds_file)

    def _save_screenshot(self, page, prefix: str):
        try:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            path = os.path.join(self.screenshot_dir, f"{prefix}_{ts}.png")
            page.screenshot(path=path, full_page=True)
            print(f" -> Đã lưu ảnh chụp màn hình: {path}")
        except Exception:
            pass

    # @FIXED [09-11-2026]: Khắc phục net::ERR_NAME_NOT_RESOLVED bằng cơ chế tự động Fallback IP 113.20.126.82 qua --host-resolver-rules - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
    def _get_browser_args(self) -> list:
        """
        Khởi tạo các tham số dòng lệnh cho Chromium:
        - Tự động kiểm tra khả năng phân giải DNS của máy tính cho các tên miền NSMO.
        - Nếu DNS máy tính gặp sự cố (net::ERR_NAME_NOT_RESOLVED), tự động kích hoạt
          cơ chế dự phòng ánh xạ IP trực tiếp (113.20.126.82) qua --host-resolver-rules,
          giúp ứng dụng chạy thông suốt trên mọi máy tính ngay cả khi DNS mạng nội bộ bị lỗi.
        """
        args = ["--start-maximized"]
        dns_mappings = [
            ("portal.nsmo.vn", "113.20.126.82"),
            ("cbtt.nsmo.vn", "113.20.126.82"),
            ("nsmo.vn", "113.20.126.81")
        ]
        
        dns_ok = True
        for host, _ in dns_mappings[:2]:
            try:
                socket.gethostbyname(host)
            except Exception:
                dns_ok = False
                break
        
        rules = ", ".join([f"MAP {h} {ip}" for h, ip in dns_mappings])
        if not dns_ok:
            print("[!] CẢNH BÁO: DNS máy tính không phân giải được tên miền NSMO (net::ERR_NAME_NOT_RESOLVED).")
            print("[*] Đang tự động kích hoạt cơ chế dự phòng định tuyến IP trực tiếp cho Chromium: 113.20.126.82...")
            args.append(f"--host-resolver-rules={rules}")
        else:
            if self.nsmo_cfg.get("force_direct_ip", False):
                args.append(f"--host-resolver-rules={rules}")

        return args

    def _ensure_logged_in(self, page, username: str, password: str):
        """
        Kiểm tra trạng thái đăng nhập tại portal.nsmo.vn và tự động điền User/Pass nếu chưa đăng nhập
        hoặc phiên làm việc đã hết hạn.
        """
        login_url = self.nsmo_cfg.get("login_url", "https://portal.nsmo.vn/Account/Login")
        print(f"[*] Đang truy cập trang đăng nhập: {login_url}")
        try:
            page.goto(login_url, wait_until="domcontentloaded", timeout=60000)
        except Exception as e:
            err_str = str(e)
            if "ERR_NAME_NOT_RESOLVED" in err_str:
                raise RuntimeError(
                    f"Lỗi phân giải DNS (net::ERR_NAME_NOT_RESOLVED) khi truy cập: {login_url}.\n"
                    f"-> Nguyên nhân: DNS mạng của máy tính không phân giải được tên miền portal.nsmo.vn.\n"
                    f"-> Khắc phục: 1) Đổi DNS sang Google (8.8.8.8 và 8.8.4.4); hoặc 2) Thêm IP 113.20.126.82 vào file hosts."
                )
            elif "ERR_INTERNET_DISCONNECTED" in err_str:
                raise RuntimeError(
                    f"Lỗi mất kết nối (net::ERR_INTERNET_DISCONNECTED) khi truy cập: {login_url}.\n"
                    f"-> Máy tính hiện không có kết nối Internet. Vui lòng kiểm tra lại cáp mạng hoặc kết nối Wi-Fi."
                )
            raise
        time.sleep(2)

        user_input = page.locator("#sso_username, input[name='username']")
        if user_input.count() > 0 and user_input.first.is_visible():
            print(f"[*] Phát hiện màn hình đăng nhập. Đang đăng nhập với tài khoản: {username}...")
            user_input.first.click()
            user_input.first.fill(username)

            pass_input = page.locator("#ssopassword, input[name='password']")
            pass_input.first.click()
            pass_input.first.fill(password)

            sign_in_btn = page.locator("#signin_button, input[value='ĐĂNG NHẬP'], button:has-text('ĐĂNG NHẬP')")
            sign_in_btn.first.click()

            self._wait_page_ready(page, timeout=15)
            time.sleep(2)

            if "Account/Login" in page.url and user_input.first.is_visible():
                self._save_screenshot(page, "login_failed")
                raise RuntimeError(
                    "Đăng nhập không thành công! Vui lòng kiểm tra lại Username / Password trong Form cấu hình."
                )
            print("[✓] Đăng nhập thành công vào Portal NSMO!")
        else:
            print("[✓] Tài khoản đã ở trạng thái đăng nhập sẵn.")

    # @FIXED [09-11-2026]: Khắc phục Timeout 30000ms do networkidle bị treo trên cbtt.nsmo.vn bằng wait_for_load_state('load') - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
    def _wait_page_ready(self, page, timeout: int = 15):
        """
        Chờ trang nạp xong DOM và tài nguyên cần thiết.
        Tuyệt đối không dùng wait_for_load_state('networkidle') vì website NSMO có các tiến trình
        kết nối ngầm / tải ảnh nền / SignalR / WebSocket chạy liên tục khiến networkidle bị treo và báo lỗi Timeout 30000ms.
        """
        try:
            page.wait_for_load_state("load", timeout=timeout * 1000)
        except Exception:
            pass
        time.sleep(1.5)

    # @FIXED [09-11-2026]: Điều hướng trực tiếp URL nghiệp vụ đích tránh kẹt trang chủ cbtt.nsmo.vn - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
    def _navigate_to_cbtt_module(
        self,
        page,
        task_key: str,
        username: str,
        password: str,
        menu_parent: str,
        menu_child: str,
        target_url: str = ""
    ):
        """
        Chuyển sang https://cbtt.nsmo.vn/ và mở đúng trang nghiệp vụ.
        Tự động ưu tiên điều hướng trực tiếp qua URL nghiệp vụ đích để vào thẳng form upload,
        tránh bị kẹt ở Trang chủ hoặc treo bởi kết nối mạng.
        """
        if "90 PHÚT" in menu_parent.upper():
            menu_parent = "CÔNG BỐ VẬN HÀNH 30 PHÚT"

        cbtt_url = self.nsmo_cfg.get("cbtt_url", "https://cbtt.nsmo.vn/")
        dest_url = target_url or self.DEFAULT_TARGET_URLS.get(task_key, cbtt_url)
        print(f"[*] Đang chuyển sang trang nghiệp vụ: {dest_url}")

        try:
            page.goto(dest_url, wait_until="domcontentloaded", timeout=60000)
        except Exception as e:
            err_str = str(e)
            if "ERR_NAME_NOT_RESOLVED" in err_str:
                raise RuntimeError(
                    f"Lỗi phân giải DNS (net::ERR_NAME_NOT_RESOLVED) khi truy cập: {dest_url}.\n"
                    f"-> Máy tính không thể phân giải tên miền cbtt.nsmo.vn.\n"
                    f"-> Khắc phục: Đổi DNS sang Google 8.8.8.8 hoặc thêm IP 113.20.126.82 vào file hosts."
                )
            raise

        self._wait_page_ready(page, timeout=10)

        # Nếu chưa đăng nhập hoặc bị chuyển về SSO Login
        if "Account/Login" in page.url or page.locator("#sso_username").count() > 0:
            print("[*] Phát hiện cần xác thực SSO tại portal.nsmo.vn...")
            self._ensure_logged_in(page, username, password)
            print(f"[*] Sau khi đăng nhập SSO, điều hướng lại vào: {dest_url}...")
            page.goto(dest_url, wait_until="domcontentloaded", timeout=60000)
            self._wait_page_ready(page, timeout=10)

        # Kiểm tra xem đã có nút tab #upload-btn hay chưa
        if page.locator("#upload-btn, a:has-text('Upload file')").count() > 0:
            print(f"[✓] Đã vào thẳng giao diện nghiệp vụ '{menu_child}' thành công!")
            return

        # Nếu vào trang chủ cbtt.nsmo.vn (chưa vào thẳng được trang con), thực hiện mở menu
        print(f"[*] Đang mở thẻ menu: [{menu_parent}] -> [{menu_child}]...")
        parent_locator = page.locator(
            f"a.kt-menu__toggle:has-text('{menu_parent}'), "
            f"a:has-text('{menu_parent}'), "
            f"li:has-text('{menu_parent}')"
        )
        for i in range(parent_locator.count()):
            el = parent_locator.nth(i)
            if el.is_visible():
                try:
                    el.hover()
                    time.sleep(0.6)
                    el.click()
                    break
                except Exception:
                    pass

        time.sleep(1.0)

        child_links = page.locator(f"a.kt-menu__link:has-text('{menu_child}'), a:has-text('{menu_child}')")
        navigated = False
        for i in range(child_links.count()):
            el = child_links.nth(i)
            if el.is_visible():
                try:
                    el.click()
                    self._wait_page_ready(page, timeout=10)
                    navigated = True
                    break
                except Exception:
                    pass

        # Nếu chưa click được menu thì goto trực tiếp lần nữa
        if not navigated or page.locator("#upload-btn, a:has-text('Upload file')").count() == 0:
            print(f"[*] Điều hướng dự phòng tới URL nghiệp vụ: {dest_url}")
            page.goto(dest_url, wait_until="domcontentloaded", timeout=60000)
            self._wait_page_ready(page, timeout=10)

        if "Account/Login" in page.url or page.locator("#sso_username").count() > 0:
            self._ensure_logged_in(page, username, password)
            page.goto(dest_url, wait_until="domcontentloaded", timeout=60000)
            self._wait_page_ready(page, timeout=10)

        if page.locator("#upload-btn, a:has-text('Upload file')").count() == 0:
            self._save_screenshot(page, "navigation_failed")
            raise RuntimeError(
                f"Không thể mở trang nghiệp vụ '{menu_child}' (URL hiện tại: {page.url})."
            )

        print(f"[✓] Đã vào giao diện '{menu_child}' (URL hiện tại: {page.url})")

    def _select_upload_tab_and_unit(self, page, unit_name: str, wait_seconds: int, date_offset_days: int = 0):
        """
        Click tab 'Upload file' (#upload-btn), chọn Nhà máy điện ('Nhà máy thủy điện Bắc Bình')
        hoặc Trạm điện ('Phía 110KV NMĐ Bắc Bình') tại #upload-s-nmd,
        và chờ trường Ngày công bố / Ngày vận hành (#upload-s-date) cùng ô chọn file khởi tạo hoàn tất.
        """
        print("[*] Đang chuyển sang tab 'Upload file'...")
        upload_tab = page.locator(
            "#upload-btn, a[href='#preview_tab'], a:has-text('Upload file'), button:has-text('Upload file')"
        )
        clicked_tab = False
        for i in range(upload_tab.count()):
            if upload_tab.nth(i).is_visible():
                upload_tab.nth(i).click()
                clicked_tab = True
                break
        if not clicked_tab and upload_tab.count() > 0:
            upload_tab.first.click()

        # Đợi khu vực Upload hiển thị (nút 'Chọn file' #upload-file-p-btn hiện ra)
        try:
            page.locator("#upload-file-p-btn, label:has-text('Chọn file')").first.wait_for(
                state="visible", timeout=15000
            )
        except Exception:
            time.sleep(2)

        print(f"[*] Đang chọn đơn vị: '{unit_name}'...")
        selected = False
        unit_select = page.locator("#upload-s-nmd")

        if unit_select.count() > 0:
            cls_attr = unit_select.first.get_attribute("class") or ""
            is_select2 = "select2-hidden-accessible" in cls_attr

            # Trường hợp 1: Dropdown bọc bởi Select2 (trang Nhà máy điện & Trạm điện)
            if is_select2:
                s2_trigger = page.locator("#upload-s-nmd + span.select2 .select2-selection")
                if s2_trigger.count() > 0 and s2_trigger.first.is_visible():
                    s2_trigger.first.click()
                    time.sleep(0.8)
                    opt = page.locator(
                        f"li.select2-results__option:has-text('{unit_name}')"
                    )
                    for j in range(opt.count()):
                        if opt.nth(j).is_visible():
                            opt.nth(j).click()
                            selected = True
                            break

                # Dự phòng kích hoạt trực tiếp qua jQuery Select2 nếu danh sách không kịp mở
                if not selected or not unit_select.first.input_value():
                    selected = page.evaluate(
                        """(targetName) => {
                            const sel = document.getElementById('upload-s-nmd');
                            if (!sel) return false;
                            const norm = targetName.trim().toLowerCase();
                            for (const opt of sel.options) {
                                if (opt.text.trim().toLowerCase().includes(norm)) {
                                    sel.value = opt.value;
                                    if (window.jQuery) {
                                        window.jQuery(sel).val(opt.value).trigger('change');
                                    } else {
                                        sel.dispatchEvent(new Event('change', { bubbles: true }));
                                    }
                                    return true;
                                }
                            }
                            return false;
                        }""",
                        unit_name
                    )

            # Trường hợp 2: Thẻ <select id="upload-s-nmd"> chuẩn hiển thị trực tiếp (trang Thông tin thủy văn)
            else:
                try:
                    unit_select.first.select_option(label=unit_name)
                    selected = True
                except Exception:
                    selected = page.evaluate(
                        """(targetName) => {
                            const sel = document.getElementById('upload-s-nmd');
                            if (!sel) return false;
                            const norm = targetName.trim().toLowerCase();
                            for (const opt of sel.options) {
                                if (opt.text.trim().toLowerCase().includes(norm)) {
                                    sel.value = opt.value;
                                    if (window.jQuery) {
                                        window.jQuery(sel).val(opt.value).trigger('change');
                                    } else {
                                        sel.dispatchEvent(new Event('change', { bubbles: true }));
                                    }
                                    return true;
                                }
                            }
                            return false;
                        }""",
                        unit_name
                    )

        if not selected:
            self._save_screenshot(page, "select_unit_failed")
            raise RuntimeError(f"Không thể chọn đơn vị '{unit_name}' trên tab Upload file.")

        print(f"[✓] Đã chọn đơn vị: '{unit_name}'.")
        max_wait = max(wait_seconds, 25)
        print(
            f"[*] Đang chờ trường 'Ngày công bố / Ngày vận hành' tự động nạp và khởi tạo ô tải file "
            f"(cấu hình chờ: {wait_seconds}s, tối đa: {max_wait}s)..."
        )

        loaded_date = ""
        file_input_ready = False
        for elapsed in range(1, max_wait + 1):
            time.sleep(1)
            try:
                if page.locator("#upload-s-date").count() > 0:
                    loaded_date = page.locator("#upload-s-date").first.input_value().strip()
                file_input_ready = (
                    page.locator("#upload-file-wrapper_input_control, input[type='file']").count() > 0
                )
            except Exception:
                pass

            if loaded_date and file_input_ready and elapsed >= wait_seconds:
                break

        target_date_str = (datetime.now() + timedelta(days=date_offset_days)).strftime("%d/%m/%Y")
        print(
            f"[✓] Trường Ngày trên web đã nạp: '{loaded_date or 'Đang mặc định'}' "
            f"(Ngày mục tiêu báo cáo: {target_date_str})."
        )

    def _upload_file_and_publish(self, page, file_path: str, auto_publish: bool = True):
        """
        Đưa file Excel vào hệ thống qua Uppy input (#upload-file-wrapper_input_control) hoặc nút 'Chọn file' (#upload-file-p-btn),
        chờ bảng dữ liệu xem trước + nút 'Công bố dữ liệu' (#upload-submit-btn) xuất hiện, rồi nhấn Công bố.
        """
        print(f"[*] Đang tải file lên hệ thống: {file_path}")
        uploaded = False

        # Phương pháp 1: Gán trực tiếp vào thẻ <input type="file" id="upload-file-wrapper_input_control">
        file_inputs = page.locator("#upload-file-wrapper_input_control, input[type='file']")
        if file_inputs.count() > 0:
            try:
                file_inputs.first.set_input_files(file_path)
                uploaded = True
                print("[✓] Đã nạp file vào hệ thống (#upload-file-wrapper_input_control).")
            except Exception as e:
                print(f"[!] Thử chuyển sang click nút 'Chọn file' do: {e}")

        # Phương pháp 2 (Dự phòng): Click label/button #upload-file-p-btn ('Chọn file') và bắt hộp thoại File Chooser
        if not uploaded:
            choose_file_btn = page.locator(
                "#upload-file-p-btn, label:has-text('Chọn file'), "
                "button:has-text('Chọn file'), a:has-text('Chọn file')"
            )
            for i in range(choose_file_btn.count()):
                btn = choose_file_btn.nth(i)
                if btn.is_visible():
                    try:
                        with page.expect_file_chooser(timeout=10000) as fc_info:
                            btn.click()
                        file_chooser = fc_info.value
                        file_chooser.set_files(file_path)
                        uploaded = True
                        print("[✓] Đã chọn file thành công qua hộp thoại 'Chọn file'.")
                        break
                    except Exception:
                        pass

        if not uploaded:
            self._save_screenshot(page, "upload_input_not_found")
            raise RuntimeError("Không tìm thấy nút 'Chọn file' trên giao diện web.")

        print("[*] Đang chờ bảng dữ liệu xem trước / hộp thoại xác nhận hiển thị...")
        submit_btn = page.locator(
            "#upload-submit-btn, button:has-text('Công bố dữ liệu'), button:has-text('Công bố số liệu')"
        )
        direct_confirm_btn = page.locator(
            "button.swal2-confirm:has-text('Đồng ý'), "
            ".modal.show button:has-text('Đồng ý'), "
            "button:has-text('Đồng ý')"
        )

        for _ in range(15):
            time.sleep(1)
            if self._check_error_notification(page):
                break
            if (submit_btn.count() > 0 and submit_btn.first.is_visible()) or (
                direct_confirm_btn.count() > 0 and direct_confirm_btn.first.is_visible()
            ):
                break

        time.sleep(1.5)
        self._save_screenshot(page, "after_file_selected")

        # Kiểm tra xem có thông báo lỗi định dạng file ngay khi vừa chọn file không
        early_err = self._check_error_notification(page)
        if early_err:
            self._save_screenshot(page, "file_preview_error")
            raise RuntimeError(f"Website NSMO báo lỗi khi đọc file mẫu: {early_err}")

        if not auto_publish:
            cancel_modal_btn = page.locator("button:has-text('Thoát'), button.swal2-cancel")
            for i in range(cancel_modal_btn.count()):
                if cancel_modal_btn.nth(i).is_visible():
                    cancel_modal_btn.nth(i).click()
                    time.sleep(1)
                    break
            print("[!] Chế độ chạy thử không bấm Công bố (auto_Click_publish=False) đang bật. Dừng tại bước Xem trước.")
            return

        print("[*] Đang thực hiện Công bố dữ liệu lên hệ thống...")
        published = False

        # Trường hợp 1: Trang Nhà máy điện / Trạm điện bật sẵn popup 'Xác nhận công bố số liệu? [Đồng ý]' ngay sau khi nạp file
        for i in range(direct_confirm_btn.count()):
            if direct_confirm_btn.nth(i).is_visible():
                if page.locator(".swal2-icon-error:visible").count() == 0:
                    direct_confirm_btn.nth(i).click()
                    published = True
                    print("[✓] Đã nhấn nút 'Đồng ý' trên hộp thoại 'Xác nhận công bố số liệu?'.")
                    break

        # Trường hợp 2: Trang Thông tin thủy văn hiện nút xanh 'Công bố dữ liệu' (#upload-submit-btn)
        if not published:
            clicked_publish = False
            for i in range(submit_btn.count()):
                btn = submit_btn.nth(i)
                if btn.is_visible():
                    btn.click()
                    clicked_publish = True
                    print("[✓] Đã nhấn nút 'Công bố dữ liệu'.")
                    break

            if not clicked_publish:
                page.get_by_text("Công bố", exact=False).first.click()

            time.sleep(2)

            # Nếu sau khi bấm 'Công bố dữ liệu' có thêm hộp thoại xác nhận (Đồng ý / Xác nhận / OK)
            confirm_btn = page.locator(
                "button.swal2-confirm, .bootbox-accept, button:has-text('Đồng ý'), "
                "button:has-text('Xác nhận'), button:has-text('OK')"
            )
            for i in range(confirm_btn.count()):
                if confirm_btn.nth(i).is_visible():
                    if page.locator(".swal2-icon-error:visible").count() > 0:
                        break
                    confirm_btn.nth(i).click()
                    print("[*] Đã bấm nút xác nhận hộp thoại.")
                    time.sleep(2)
                    break

        time.sleep(2)
        self._save_screenshot(page, "publish_completed")

        # Kiểm tra thông báo lỗi từ máy chủ NSMO (ví dụ: 'Giờ không hợp lệ', 'Ngày công bố không hợp lệ'...)
        server_err = self._check_error_notification(page)
        if server_err:
            raise RuntimeError(f"Website NSMO trả về cảnh báo/lỗi khi Công bố: {server_err}")

        print("[✓] HOÀN TẤT CÔNG BỐ SỐ LIỆU LÊN HỆ THỐNG NSMO!")

    @staticmethod
    def _check_error_notification(page) -> str:
        """Phát hiện thông báo lỗi màu đỏ (Toastr / SweetAlert2 / Alert) từ máy chủ NSMO nếu có."""
        try:
            err_loc = page.locator(
                "#toast-container .toast-error, "
                ".toast-error .toast-message, "
                ".swal2-popup.swal2-icon-error #swal2-content, "
                ".swal2-popup.swal2-icon-error .swal2-html-container, "
                ".alert-danger"
            )
            for i in range(err_loc.count()):
                el = err_loc.nth(i)
                if el.is_visible():
                    txt = el.inner_text().strip()
                    if txt:
                        return txt
        except Exception:
            pass
        return ""

    def run_task(self, task_key: str, override_auto_publish: bool = None):
        """
        Thực thi toàn bộ quy trình cho 1 phần việc ('thuy_van', 'nha_may_dien', hoặc 'tram_dien')
        """
        tasks_cfg = self.nsmo_cfg.get("tasks", {})
        if task_key not in tasks_cfg:
            raise ValueError(f"Không tìm thấy cấu hình cho phần việc: {task_key}")

        task_cfg = tasks_cfg[task_key]
        task_name = task_cfg.get("name", task_key)

        print("=" * 65)
        print(f"BẮT ĐẦU: {task_name.upper()}")
        print(f"Thời gian thực hiện: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
        print("=" * 65)

        print("\n[BƯỚC 1] Chuẩn bị file và kiểm tra tính đầy đủ của số liệu...")
        is_valid, file_path, summary, errors = self.checker.prepare_and_validate(task_key, task_cfg)

        print(" -> Thông tin tóm tắt dữ liệu:")
        for k, v in summary.items():
            if isinstance(v, dict):
                print(f"    + {k}:")
                for sub_k, sub_v in v.items():
                    bullet = "- " if (k == "Sản lượng giao nhận" or sub_k.startswith("- ")) else "* "
                    clean_k = sub_k.lstrip("- ")
                    print(f"       {bullet}{clean_k}: {sub_v}")
            else:
                print(f"    + {k}: {v}")

        if not is_valid:
            err_msg = "\n - ".join(errors)
            raise ValueError(f"Dữ liệu trong file Excel CHƯA ĐẦY ĐỦ hoặc BỊ LỖI:\n - {err_msg}")
        print("[✓] Kiểm tra dữ liệu hoàn tất: Số liệu hợp lệ và đầy đủ 100%!")

        username = self.nsmo_cfg.get("username", "").strip()
        password = self.nsmo_cfg.get("password", "").strip()
        if not username or not password:
            raise ValueError(
                "Chưa có thông tin đăng nhập (Username/Password) của trang portal.nsmo.vn!\n"
                "Vui lòng mở 'Mo_Bang_Dieu_Khien.bat' (Form cấu hình) để điền Username và Password."
            )

        channel = self.nsmo_cfg.get("browser_channel", "chrome")
        headless = bool(self.nsmo_cfg.get("headless", False))
        wait_seconds = int(self.nsmo_cfg.get("wait_after_select_seconds", 20))
        auto_publish = (
            bool(self.nsmo_cfg.get("auto_Click_publish", True))
            if override_auto_publish is None
            else bool(override_auto_publish)
        )

        browser_args = self._get_browser_args()
        print(f"\n[BƯỚC 2] Khởi động trình duyệt ({channel.upper()}, Headless={headless})...")
        with sync_playwright() as p:
            try:
                context = p.chromium.launch_persistent_context(
                    user_data_dir=self.profile_dir,
                    channel=channel,
                    headless=headless,
                    viewport={"width": 1366, "height": 768},
                    args=browser_args
                )
            except Exception:
                context = p.chromium.launch_persistent_context(
                    user_data_dir=self.profile_dir,
                    channel="msedge",
                    headless=headless,
                    viewport={"width": 1366, "height": 768},
                    args=browser_args
                )

            try:
                page = context.pages[0] if context.pages else context.new_page()

                self._ensure_logged_in(page, username, password)

                self._navigate_to_cbtt_module(
                    page=page,
                    task_key=task_key,
                    username=username,
                    password=password,
                    menu_parent=task_cfg.get("menu_parent", "CÔNG BỐ VẬN HÀNH 30 PHÚT"),
                    menu_child=task_cfg.get("menu_child", "Thông tin thủy văn"),
                    target_url=task_cfg.get("target_url", "")
                )

                self._select_upload_tab_and_unit(
                    page=page,
                    unit_name=task_cfg.get("unit_name", "Nhà máy thủy điện Bắc Bình"),
                    wait_seconds=wait_seconds,
                    date_offset_days=int(task_cfg.get("date_offset_days", 0))
                )

                self._upload_file_and_publish(
                    page=page,
                    file_path=file_path,
                    auto_publish=auto_publish
                )

                time.sleep(3)
            finally:
                context.close()

        return True


if __name__ == "__main__":
    if sys.stdout.encoding != "utf-8":
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except Exception:
            pass

    base_dir = os.path.dirname(os.path.abspath(__file__))
    config_path = os.path.join(base_dir, "config.json")
    with open(config_path, "r", encoding="utf-8-sig") as f:
        cfg = json.load(f)

    task_arg = sys.argv[1] if len(sys.argv) > 1 else "thuy_van"
    dry_run = "--dry-run" in sys.argv
    uploader = NSMOUploader(cfg, base_dir)
    uploader.run_task(task_arg, override_auto_publish=(False if dry_run else None))
