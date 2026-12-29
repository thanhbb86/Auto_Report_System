import os
import re
import sys
import time
import json
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from datetime import datetime

from app_paths import get_data_dir, resolve_credentials_path
from nsmo_data_checker import NSMODataChecker


class EmailSender:
    """
    Module gửi Email báo cáo tự động cho Công việc 1 (3 Báo cáo hằng ngày):
    - Hỗ trợ gửi qua Webmail nội bộ công ty (https://mail.vnpd.vn/owa/) trên Chrome theo tài khoản cấu hình trong config.json
    - Hỗ trợ tìm file tự động trong Thư mục Google Drive (https://drive.google.com/drive/u/0/folders/1zSuhFtBqcRfGE8yVybfT6k0fA1hLMO2f)
      hoặc Thư mục trên máy tính.
    - Hỗ trợ đính kèm 1 hoặc nhiều file Excel (như Báo cáo 3 gồm 2 file).
    """

    def __init__(self, config: dict, base_dir: str = None):
        self.config = config
        self.email_cfg = config.get("email_config", {})
        self.base_dir = base_dir or str(get_data_dir())
        self.screenshot_dir = os.path.join(self.base_dir, "logs", "screenshots")
        os.makedirs(self.screenshot_dir, exist_ok=True)
        creds_file = str(resolve_credentials_path(self.email_cfg.get("credentials_file", "")))
        self.checker = NSMODataChecker(self.base_dir, creds_file)

    # @FIXED [12-11-2026]: Mở rộng danh sách tên file ứng viên hỗ trợ viết tắt SL NAM <-> San Luong Nam - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
    @staticmethod
    def _expand_report_candidates(raw_candidates: list[str]) -> list[str]:
        """
        Mở rộng danh sách tên file ứng viên cho các báo cáo đặc thù ngành điện:
        - Đồng bộ viết tắt / viết đầy đủ: 'SL NAM' <-> 'San Luong Nam' / 'Sản Lượng Năm'
        - 'BCSX_NMD' <-> 'BCSX NMD', 'Bao Cao San Xuat Nha May Dien'
        - Chuẩn hóa dấu gạch dưới '_' và khoảng trắng ' '
        """
        expanded = []
        for c in raw_candidates:
            if not c or not str(c).strip():
                continue
            item = str(c).strip()
            if item not in expanded:
                expanded.append(item)

            # SL NAM <-> San Luong Nam / San_Luong_Nam
            sl_var = re.sub(r'(?i)\bsl[\s_]*nam\b', 'San Luong Nam', item)
            if sl_var != item and sl_var not in expanded:
                expanded.append(sl_var)
            sl_un = re.sub(r'(?i)\bsl[\s_]*nam\b', 'San_Luong_Nam', item)
            if sl_un not in expanded:
                expanded.append(sl_un)

            # San Luong Nam -> SL NAM
            rev_var = re.sub(r'(?i)\bsan[\s_]*luong[\s_]*nam\b', 'SL NAM', item)
            if rev_var != item and rev_var not in expanded:
                expanded.append(rev_var)

            # Dấu cách <-> Gạch dưới
            if ' ' in item:
                un_item = item.replace(' ', '_')
                if un_item not in expanded:
                    expanded.append(un_item)
            if '_' in item:
                sp_item = item.replace('_', ' ')
                if sp_item not in expanded:
                    expanded.append(sp_item)

        return expanded

    def prepare_email_task_files(self, task_key: str) -> tuple[bool, list[str], str, str, list[str], list[dict], list[str]]:
        """
        Chuẩn bị và kiểm tra toàn bộ các file đính kèm cho 1 báo cáo Email ('bao_cao_1', 'bao_cao_2', 'bao_cao_3').
        Trả về: (all_valid, file_paths, resolved_subject, resolved_body, recipients, summaries, errors)
        """
        tasks = self.email_cfg.get("tasks", {})
        if task_key not in tasks:
            raise ValueError(f"Không tìm thấy cấu hình báo cáo Email: {task_key}")

        t_cfg = tasks[task_key]
        now = datetime.now()
        subject = self.checker.format_dynamic_date_placeholders(t_cfg.get("subject_template", ""), now)
        body = self.checker.format_dynamic_date_placeholders(t_cfg.get("body_template", ""), now)
        recipients = t_cfg.get("recipients", [])
        source_mode = t_cfg.get("source_mode", "google_drive")
        folder_url = t_cfg.get("google_drive_folder_url", "").strip()
        local_folder = t_cfg.get("local_file_path", "").strip()
        files_spec = t_cfg.get("files", [])

        prepared_paths = []
        summaries = []
        all_errors = []

        for idx, f_spec in enumerate(files_spec, start=1):
            raw_pattern = f_spec.get("search_pattern", "")
            raw_fallback = f_spec.get("fallback_pattern", "")

            primary_name = self.checker.format_dynamic_date_placeholders(raw_pattern, now)
            fallback_name = self.checker.format_dynamic_date_placeholders(raw_fallback, now)

            # Tạo danh sách các phương án tên file cần tìm (từ chính xác nhất đến tên gốc)
            candidates = [primary_name]
            if "/" in primary_name:
                candidates.append(primary_name.replace("/", "_"))
                candidates.append(primary_name.replace("/", "-"))
            if fallback_name and fallback_name not in candidates:
                candidates.append(fallback_name)

            # Tự động mở rộng các biến thể viết tắt đặc thù (SL NAM <-> San Luong Nam)
            candidates = self._expand_report_candidates(candidates)

            try:
                if source_mode == "google_drive":
                    fpath = self.checker.find_and_download_from_drive_folder(
                        folder_url=folder_url,
                        search_candidates=candidates
                    )
                else:
                    fpath = self.checker.prepare_from_local_folder_or_file(
                        raw_local_path=local_folder,
                        search_candidates=candidates
                    )

                prepared_paths.append(fpath)
                valid, summary, errs = self.checker.validate_email_attachment_excel(fpath)
                summary["Thứ tự file"] = f"File {idx}/{len(files_spec)} (Tìm theo: {primary_name})"
                summaries.append(summary)
                if not valid:
                    all_errors.extend(errs)
            except Exception as e:
                all_errors.append(f"Không tìm thấy hoặc lỗi tải File {idx} ('{primary_name}'): {e}")

        is_all_valid = (len(all_errors) == 0) and (len(prepared_paths) == len(files_spec))
        return is_all_valid, prepared_paths, subject, body, recipients, summaries, all_errors

    def _create_plain_text_body(self, title: str, df=None, custom_notes: str = "") -> str:
        now_str = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        lines = [
            "Kính gửi Anh/Chị,",
            "",
            f"Hệ thống tự động xin gửi báo cáo: {title}",
            f"- Thời gian xuất báo cáo: {now_str}",
        ]
        if custom_notes:
            lines.append(f"- Ghi chú: {custom_notes}")
        if df is not None and not df.empty:
            lines.append("")
            lines.append("Tóm tắt dữ liệu:")
            lines.append(df.head(10).to_string(index=False))
        lines.extend([
            "",
            "Chi tiết số liệu đầy đủ được đính kèm trong file Excel của thư này.",
            "",
            "Trân trọng,",
            self.email_cfg.get("sender_name", "Nhà máy thủy điện Bắc Bình - VNPD")
        ])
        return "\n".join(lines)

    def _create_html_body(self, title: str, df=None, custom_notes: str = "") -> str:
        now_str = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        table_html = ""
        if df is not None and not df.empty:
            table_html = df.head(10).to_html(classes="report-table", index=False, border=0)
        return f"""
        <!DOCTYPE html>
        <html>
        <head><meta charset="utf-8"></head>
        <body style="font-family: Arial, sans-serif; color: #333;">
            <h2 style="color: #1a73e8;">{title}</h2>
            <p><strong>Thời gian xuất báo cáo:</strong> {now_str}</p>
            <p>Kính gửi Anh/Chị,</p>
            <p>Hệ thống tự động xin gửi bảng tổng hợp số liệu mới nhất. Chi tiết đầy đủ được đính kèm trong tệp bên dưới.</p>
            {table_html}
            {f"<p><strong>Ghi chú:</strong> {custom_notes}</p>" if custom_notes else ""}
        </body>
        </html>
        """

    def send_via_owa_chrome(
        self,
        subject: str,
        recipients: list,
        df=None,
        attachment_paths: list = None,
        custom_notes: str = "",
        body_text: str = None,
        cc_list: list = None,
        auto_send: bool = True
    ) -> bool:
        """
        Sử dụng Playwright trên Chrome để đăng nhập https://mail.vnpd.vn/owa/
        theo tài khoản cấu hình, đính kèm 1 hoặc nhiều file báo cáo và gửi thư.
        """
        from playwright.sync_api import sync_playwright

        owa_url = self.email_cfg.get(
            "owa_url",
            "https://mail.vnpd.vn/owa/auth/logon.aspx?replaceCurrent=1&url=https%3a%2f%2fmail.vnpd.vn%2fowa%2f"
        )
        owa_user = self.email_cfg.get("owa_username", "")
        owa_pass = self.email_cfg.get("owa_password", "")
        headless = bool(self.email_cfg.get("headless", False))
        final_cc = cc_list if cc_list is not None else self.config.get("recipients", {}).get("cc_list", [])

        if not owa_user or not owa_pass:
            raise ValueError("Chưa cấu hình tài khoản/mật khẩu mail nội bộ (owa_username / owa_password) trong config.json.")

        final_body = body_text or self._create_plain_text_body(subject, df, custom_notes)
        to_str = "; ".join(recipients)
        cc_str = "; ".join(final_cc) if final_cc else ""

        print(f"[*] Đang khởi động trình duyệt Chrome kết nối Webmail nội bộ: {owa_url}")
        with sync_playwright() as p:
            try:
                browser = p.chromium.launch(channel="chrome", headless=headless, args=["--start-maximized"])
            except Exception:
                browser = p.chromium.launch(channel="msedge", headless=headless)

            context = browser.new_context(ignore_https_errors=True, viewport={"width": 1366, "height": 768})
            page = context.new_page()

            try:
                page.goto(owa_url, wait_until="domcontentloaded", timeout=60000)
                time.sleep(1.5)

                if page.locator("#username").count() > 0 and page.locator("#username").is_visible():
                    print(f"[*] Đang đăng nhập OWA với tài khoản: {owa_user}...")
                    page.fill("#username", owa_user)
                    page.fill("#password", owa_pass)
                    page.press("#password", "Enter")
                    page.wait_for_load_state("domcontentloaded", timeout=30000)
                    time.sleep(3)

                if "logon.aspx" in page.url.lower() and page.locator("#username").count() > 0:
                    raise RuntimeError("Đăng nhập mail.vnpd.vn không thành công! Vui lòng kiểm tra lại Username / Password.")

                print(f"[✓] Đã đăng nhập thành công hộp thư nội bộ ({page.title()}).")

                # @FIXED [17-11-2026]: Tự động nhận diện OWA Modern (Rich UI) và OWA Classic (Light Mode), giải quyết triệt để lỗi timeout #lnkHdrattachfile - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
                is_classic_owa = page.locator("#lnkHdrnewmsg").count() > 0 or page.locator("#txtsbj").count() > 0
                valid_attachments = [fp for fp in (attachment_paths or []) if fp and os.path.exists(fp)]

                if is_classic_owa:
                    print("[*] Phát hiện giao diện OWA Classic (Light Mode)...")
                    if page.locator("#lnkHdrnewmsg").count() > 0:
                        page.click("#lnkHdrnewmsg")
                        page.wait_for_load_state("domcontentloaded", timeout=30000)
                        time.sleep(1.5)

                    if valid_attachments:
                        print(f"[*] Đang đính kèm {len(valid_attachments)} tệp báo cáo...")
                        if page.locator("#lnkHdrattachfile").count() > 0:
                            page.click("#lnkHdrattachfile")
                            page.wait_for_load_state("domcontentloaded", timeout=30000)
                            time.sleep(1.5)

                            for fp in valid_attachments:
                                abs_fp = os.path.abspath(fp)
                                print(f" -> Đính kèm file: {os.path.basename(abs_fp)}")
                                page.set_input_files("#attach", abs_fp)
                                time.sleep(0.5)
                                page.click("#attachbtn")
                                page.wait_for_load_state("domcontentloaded", timeout=60000)
                                time.sleep(1.5)

                            if page.locator("#lnkHdrdone").count() > 0:
                                page.click("#lnkHdrdone")
                                page.wait_for_load_state("domcontentloaded", timeout=30000)
                                time.sleep(1.5)
                            print("[✓] Đã đính kèm tệp hoàn tất.")

                    print(f"[*] Đang điền người nhận (Tới): {to_str}")
                    page.fill("#txtto", to_str)
                    if cc_str:
                        page.fill("#txtcc", cc_str)

                    print(f"[*] Đang điền tiêu đề thư: {subject}")
                    page.fill("#txtsbj", subject)

                    body_locator = page.locator("textarea[name='txtbdy'], #txtbdy")
                    if body_locator.count() > 0:
                        body_locator.first.fill(final_body)

                    time.sleep(1)

                    if not auto_send:
                        print("[!] Chế độ chờ xác nhận đang bật: Đã soạn sẵn thư và đính kèm file trên Chrome.")
                        time.sleep(15)
                        return True

                    print("[*] Đang nhấn nút 'Gửi' (#lnkHdrsend)...")
                    page.click("#lnkHdrsend")
                    page.wait_for_load_state("domcontentloaded", timeout=30000)
                    time.sleep(3)

                else:
                    print("[*] Phát hiện giao diện OWA Modern (Rich UI)...")
                    print("[*] Đang mở cửa sổ Soạn Thư Mới...")
                    new_btn = page.locator("button:has-text('Thư mới'), button:has-text('Mới'), div[role='button']:has-text('Mới'), a:has-text('Thư Mới')").first
                    if new_btn.count() > 0:
                        new_btn.click()
                    page.wait_for_load_state("domcontentloaded", timeout=30000)
                    time.sleep(2.5)

                    # 1. Đính kèm tệp
                    if valid_attachments:
                        print(f"[*] Đang đính kèm {len(valid_attachments)} tệp báo cáo...")
                        abs_fps = [os.path.abspath(fp) for fp in valid_attachments]
                        file_input = page.locator("input[type='file']").first
                        if file_input.count() > 0:
                            file_input.set_input_files(abs_fps)
                            time.sleep(2.5)
                        else:
                            attach_btn = page.locator("button[aria-label='Đính kèm'], button:has-text('Đính kèm')").first
                            if attach_btn.count() > 0:
                                attach_btn.click()
                                time.sleep(1)
                                if page.locator("input[type='file']").count() > 0:
                                    page.locator("input[type='file']").first.set_input_files(abs_fps)
                                    time.sleep(2.5)

                        for fp in abs_fps:
                            print(f" -> Đã đính kèm: {os.path.basename(fp)}")
                        print("[✓] Đã đính kèm tệp hoàn tất.")

                    # 2. Điền người nhận (To)
                    print(f"[*] Đang điền người nhận (Tới): {to_str}")
                    to_input = page.locator("input[aria-label='Đến'], input[aria-label='To'], input[aria-label*='Đến'], input[aria-label*='To']").first
                    if to_input.count() > 0:
                        to_input.click()
                        all_recipients = [x.strip() for r in recipients for x in str(r).replace(',', ';').split(';') if x.strip()]
                        for r in all_recipients:
                            to_input.fill(r)
                            time.sleep(0.3)
                            page.keyboard.press("Enter")
                            page.keyboard.press(";")
                            time.sleep(0.3)

                    # 3. Điền người nhận (Cc)
                    if final_cc:
                        print(f"[*] Đang điền người nhận (Cc): {cc_str}")
                        cc_input = page.locator("input[aria-label='Cc'], input[aria-label*='Cc']").first
                        if cc_input.count() > 0:
                            cc_input.click()
                            all_cc = [x.strip() for c in final_cc for x in str(c).replace(',', ';').split(';') if x.strip()]
                            for c in all_cc:
                                cc_input.fill(c)
                                time.sleep(0.3)
                                page.keyboard.press("Enter")
                                page.keyboard.press(";")
                                time.sleep(0.3)

                    # 4. Điền tiêu đề thư
                    print(f"[*] Đang điền tiêu đề thư: {subject}")
                    subj_input = page.locator("input[placeholder*='chủ đề' i], input[placeholder*='chủ đề' i], input[aria-label*='Chủ đề' i], input[aria-label*='Subject' i]").first
                    if subj_input.count() > 0:
                        subj_input.click()
                        subj_input.fill(subject)

                    # 5. Điền nội dung thư
                    body_input = page.locator("div[role='textbox'][aria-label='Nội dung thư'], div[role='textbox'][aria-label*='thư' i], div[role='textbox'][aria-label*='body' i], div.allowTextSelection[contenteditable='true']").first
                    if body_input.count() > 0:
                        try:
                            existing_sig = body_input.inner_text().strip()
                            if existing_sig and ("Phân xưởng" in existing_sig or "Kính gửi" in existing_sig) and existing_sig not in final_body:
                                body_input.fill(f"{final_body}\n\n{existing_sig}")
                            else:
                                body_input.fill(final_body)
                        except Exception:
                            body_input.click()
                            page.keyboard.press("Control+Home")
                            for line in final_body.split("\n"):
                                page.keyboard.type(line)
                                page.keyboard.press("Enter")

                    time.sleep(1)

                    if not auto_send:
                        print("[!] Chế độ chờ xác nhận đang bật: Đã soạn sẵn thư và đính kèm file trên Chrome.")
                        time.sleep(15)
                        return True

                    print("[*] Đang nhấn nút 'Gửi'...")
                    send_btn = page.locator("button[aria-label='Gửi'], button:has-text('Gửi')").first
                    if send_btn.count() > 0:
                        send_btn.click()
                        page.wait_for_load_state("domcontentloaded", timeout=30000)
                        time.sleep(3)

                ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                shot_path = os.path.join(self.screenshot_dir, f"owa_mail_sent_{ts}.png")
                page.screenshot(path=shot_path, full_page=True)
                print(f"[✓] Đã gửi báo cáo thành công từ [{owa_user}] tới: {to_str}")
                print(f" -> Ảnh chụp xác nhận: {shot_path}")
                return True

            finally:
                browser.close()

    def run_email_task(self, task_key: str) -> bool:
        """
        Thực thi trọn gói 1 báo cáo Email trong Công việc 1 ('bao_cao_1', 'bao_cao_2', 'bao_cao_3'):
        1. Tìm và tải file từ Thư mục Google Drive (1zSuhFtBqcRfGE8yVybfT6k0fA1hLMO2f) hoặc Thư mục máy tính
        2. Kiểm tra tính hợp lệ của file Excel
        3. Đăng nhập OWA (mail.vnpd.vn) theo tài khoản cấu hình, đính kèm file và gửi tới địa chỉ nhận
        """
        tasks = self.email_cfg.get("tasks", {})
        if task_key not in tasks:
            raise ValueError(f"Không tìm thấy cấu hình cho báo cáo: {task_key}")

        t_cfg = tasks[task_key]
        print("=" * 65)
        print(f"BẮT ĐẦU GỬI EMAIL: {t_cfg.get('name', task_key).upper()}")
        print(f"Thời gian thực hiện: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
        print("=" * 65)

        is_valid, file_paths, subject, body, recipients, summaries, errors = self.prepare_email_task_files(task_key)
        print(f" -> Người nhận (To): {', '.join(recipients)}")
        print(f" -> Tiêu đề thư: {subject}")
        for s in summaries:
            print(f" -> Đã kiểm tra: {s}")

        if not is_valid:
            err_msg = "\n - ".join(errors)
            raise ValueError(f"Chưa thể gửi Email do thiếu file hoặc dữ liệu lỗi:\n - {err_msg}")

        auto_send = bool(self.email_cfg.get("auto_Click_send", True))
        cc_list = t_cfg.get("cc_list", [])
        return self.send_report(
            subject=subject,
            recipients=recipients,
            attachment_paths=file_paths,
            body_text=body,
            cc_list=cc_list,
            auto_send=auto_send
        )

    def send_report(
        self,
        subject: str,
        recipients: list,
        df=None,
        attachment_paths: list = None,
        custom_notes: str = "",
        body_text: str = None,
        cc_list: list = None,
        auto_send: bool = True
    ):
        if not recipients:
            raise ValueError("Danh sách người nhận (recipients) đang trống.")

        send_method = self.email_cfg.get("send_method", "owa_chrome")
        if send_method == "owa_chrome":
            return self.send_via_owa_chrome(
                subject=subject,
                recipients=recipients,
                df=df,
                attachment_paths=attachment_paths,
                custom_notes=custom_notes,
                body_text=body_text,
                cc_list=cc_list,
                auto_send=auto_send
            )

        smtp_server = self.email_cfg.get("smtp_server", "smtp.gmail.com")
        smtp_port = self.email_cfg.get("smtp_port", 587)
        sender_email = self.email_cfg.get("sender_email")
        sender_password = self.email_cfg.get("sender_app_password")
        sender_name = self.email_cfg.get("sender_name", "Auto Report Bot")

        msg = MIMEMultipart()
        msg["From"] = f"{sender_name} <{sender_email}>"
        msg["To"] = ", ".join(recipients)
        msg["Subject"] = subject

        final_cc = cc_list if cc_list is not None else self.config.get("recipients", {}).get("cc_list", [])
        if final_cc:
            msg["Cc"] = ", ".join(final_cc)

        html_content = self._create_html_body(subject, df, custom_notes)
        msg.attach(MIMEText(html_content, "html", "utf-8"))

        if attachment_paths:
            for file_path in attachment_paths:
                if file_path and os.path.exists(file_path):
                    part = MIMEBase("application", "octet-stream")
                    with open(file_path, "rb") as f:
                        part.set_payload(f.read())
                    encoders.encode_base64(part)
                    file_name = os.path.basename(file_path)
                    part.add_header("Content-Disposition", f'attachment; filename="{file_name}"')
                    msg.attach(part)

        all_recipients = recipients + final_cc
        server = smtplib.SMTP(smtp_server, smtp_port, timeout=30)
        server.ehlo()
        server.starttls()
        server.ehlo()
        with server:
            if sender_password:
                server.login(sender_email, sender_password)
            server.sendmail(sender_email, all_recipients, msg.as_string())

        print(f"[✓] Đã gửi báo cáo qua SMTP tới: {', '.join(recipients)}")
        return True
