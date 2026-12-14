import requests
import urllib.parse
import os
import re
from datetime import datetime
from html import escape
from dotenv import load_dotenv

PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
load_dotenv(os.path.join(PROJECT_ROOT, "config", ".env"))

AZURE_TENANT_ID = os.getenv("AZURE_TENANT_ID", "").strip()
AZURE_CLIENT_ID = os.getenv("AZURE_CLIENT_ID", "").strip()
AZURE_CLIENT_SECRET = os.getenv("AZURE_CLIENT_SECRET", "")
SENDER_EMAIL = os.getenv("GROUP_SENDER_EMAIL", "").strip()
THAI_MONTHS = ["ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."]

def format_thai_short_date(value):
    try:
        parsed = datetime.strptime(str(value)[:10], "%Y-%m-%d")
        return f"{parsed.day} {THAI_MONTHS[parsed.month - 1]} {str(parsed.year)[-2:]}"
    except (TypeError, ValueError):
        return str(value or "")

def get_sharepoint_cookies():
    rtFa = os.getenv("SP_RTFA", "").strip()
    fed_auth = os.getenv("SP_FEDAUTH", "").strip()
    if rtFa and fed_auth:
        return {"rtFa": rtFa, "FedAuth": fed_auth}

    # ป้อน Cookie แบบ Manual หากยังไม่ได้ตั้งค่าใน .env
    print("\n" + "="*60)
    print(" >>> กรุณาคัดลอกค่า Cookie จาก Browser (Edge/Chrome) มาวาง")
    print("     (เปิด SharePoint ในเว็บ -> F12 -> Application -> Cookies)")
    print("="*60)
    
    rtFa = input("กรอกค่า rtFa: ").strip()
    FedAuth = input("กรอกค่า FedAuth: ").strip()

    return {
        "rtFa": rtFa,
        "FedAuth": FedAuth
    }

def derive_sharepoint_site_url(main_path_url):
    parsed_main = urllib.parse.urlparse(str(main_path_url).strip())
    path_decoded = urllib.parse.unquote(parsed_main.path)

    if "/sites/" in path_decoded:
        site_name = path_decoded.split("/sites/", 1)[1].split("/", 1)[0]
    else:
        sharing_match = urllib.parse.urlparse(str(main_path_url).strip())
        sharing_path = urllib.parse.unquote(sharing_match.path)
        site_match = None
        if "/:f:/s/" in sharing_path:
            site_match = sharing_path.split("/:f:/s/", 1)[1].split("/", 1)[0]
        elif "/:b:/r/sites/" in sharing_path:
            site_match = sharing_path.split("/:b:/r/sites/", 1)[1].split("/", 1)[0]
        if not site_match:
            return ""
        site_name = site_match

    return f"{parsed_main.scheme}://{parsed_main.netloc}/sites/{urllib.parse.quote(site_name, safe='')}"


def resolve_sharepoint_root(main_path_url, cookies):
    parsed = urllib.parse.urlparse(str(main_path_url).strip())
    if "/sites/" in urllib.parse.unquote(parsed.path):
        return urllib.parse.unquote(parsed.path).rstrip("/")

    try:
        response = requests.get(
            str(main_path_url).strip(),
            cookies=cookies,
            headers={
                "Accept": "text/html,application/xhtml+xml",
                "User-Agent": "SharePoint-Permission-Manager/1.0"
            },
            allow_redirects=True,
            timeout=30
        )
    except requests.RequestException as error:
        raise RuntimeError(f"ไม่สามารถ resolve ลิงก์ SharePoint จาก B2: {error}")

    candidates = []
    for candidate_url in [response.url, response.headers.get("Location", "")]:
        if not candidate_url:
            continue
        candidate_parsed = urllib.parse.urlparse(candidate_url)
        query = urllib.parse.parse_qs(candidate_parsed.query)
        for key in ("id", "RootFolder", "rootFolder"):
            value = query.get(key)
            if value:
                candidates.append(urllib.parse.unquote(value[0]))

    patterns = (
        r'["\\]?ServerRelativeUrl["\\]?\s*[:=]\s*["\\]([^"\\]+)',
        r'["\\]?serverRelativeUrl["\\]?\s*[:=]\s*["\\]([^"\\]+)',
    )
    for pattern in patterns:
        candidates.extend(urllib.parse.unquote(match) for match in re.findall(pattern, response.text or ""))

    final_path = urllib.parse.unquote(urllib.parse.urlparse(response.url).path)
    if "/_layouts/15/" not in final_path and "/forms/" not in final_path.lower():
        candidates.append(final_path)

    for candidate in candidates:
        normalized = candidate.replace("\\", "/").strip()
        if normalized.startswith("/") and "/sites/" in normalized:
            return normalized.rstrip("/")

    raise RuntimeError(
        "ไม่สามารถอ่าน server-relative folder path จากลิงก์ B2 ได้ "
        "กรุณาวาง canonical SharePoint URL เช่น https://tenant.sharepoint.com/sites/ชื่อ-site/Shared Documents/... ใน B2"
    )


def get_server_relative_path(main_path_url, sub_path, root_path=None):
    clean_sub = sub_path.replace("\\", "/").strip("/")

    if root_path:
        base_path = root_path.rstrip("/")
    else:
        parsed_main = urllib.parse.urlparse(main_path_url)
        path_decoded = urllib.parse.unquote(parsed_main.path)
        if "/sites/" in path_decoded:
            base_path = "/sites/" + path_decoded.split("/sites/")[1]
        else:
            raise ValueError("ต้อง resolve ลิงก์ sharing จาก B2 ก่อนสร้าง server-relative path")

    if clean_sub:
        sub_suffix = f"/{clean_sub.rstrip('/')}"
        if base_path.rstrip("/").endswith(sub_suffix):
            return base_path.rstrip("/")
        return f"{base_path}/{clean_sub}".rstrip("/")
    return base_path.rstrip("/")

def build_sharepoint_folder_url(site_url, folder_path):
    parsed = urllib.parse.urlparse(site_url)
    domain_url = f"{parsed.scheme}://{parsed.netloc}"
    encoded_path = urllib.parse.quote(folder_path.lstrip("/"), safe="/")
    return f"{domain_url}/{encoded_path}"

def get_graph_access_token():
    if not AZURE_TENANT_ID or not AZURE_CLIENT_ID or not AZURE_CLIENT_SECRET:
        raise ValueError("ยังไม่ได้ตั้งค่า AZURE_TENANT_ID, AZURE_CLIENT_ID หรือ AZURE_CLIENT_SECRET ในไฟล์ .env")

    token_url = f"https://login.microsoftonline.com/{urllib.parse.quote(AZURE_TENANT_ID, safe='')}/oauth2/v2.0/token"
    response = requests.post(
        token_url,
        data={
            "grant_type": "client_credentials",
            "client_id": AZURE_CLIENT_ID,
            "client_secret": AZURE_CLIENT_SECRET,
            "scope": "https://graph.microsoft.com/.default",
        },
        timeout=15,
    )
    if response.status_code != 200:
        try:
            error_data = response.json()
            error_detail = error_data.get("error_description") or error_data.get("error")
        except ValueError:
            error_detail = None
        detail = f": {error_detail}" if error_detail else ""
        raise RuntimeError(
            f"ขอ Microsoft Graph access token ไม่สำเร็จ (HTTP {response.status_code}){detail}"
        )

    access_token = response.json().get("access_token")
    if not access_token:
        raise RuntimeError("Microsoft Graph ไม่ได้ส่ง access token กลับมา")
    return access_token


def check_graph_connection():
    try:
        if not SENDER_EMAIL:
            return False, "ยังไม่ได้ตั้งค่า GROUP_SENDER_EMAIL ในไฟล์ .env"

        get_graph_access_token()
        return True, f"เชื่อมต่อ Microsoft Graph สำเร็จ: {SENDER_EMAIL}"
    except Exception as e:
        return False, f"เชื่อมต่อ Microsoft Graph ไม่ได้ ({type(e).__name__}): {e}"

def response_error_detail(response):
    try:
        data = response.json()
        error = data.get("error", {})
        message = error.get("message")
        if isinstance(message, dict):
            message = message.get("value")
        return message or data.get("odata.error", {}).get("message", {}).get("value")
    except (ValueError, AttributeError):
        return None


def sharepoint_auth_error_detail(response):
    location = response.headers.get("Location", "")
    if location:
        if "login" in location.lower() or "oauth" in location.lower():
            return "Cookie ถูกปฏิเสธหรือหมดอายุ และ SharePoint redirect ไปหน้า login"
        return "SharePoint redirect ไปยัง URL อื่น"

    detail = response_error_detail(response)
    if detail:
        return str(detail).strip().replace("\r", " ").replace("\n", " ")[:300]

    body = str(response.text or "").strip().replace("\r", " ").replace("\n", " ")
    return body[:300] if body else "ไม่มีรายละเอียดจาก SharePoint"

def process_sharepoint_permission(site_url, relative_folder_path, email, action_type, role_name, start_date="", end_date=""):
    graph_ready, graph_message = check_graph_connection()
    print(f"[Microsoft Graph] {graph_message}")
    if not graph_ready:
        return {
            "status": "Error",
            "email_status": "not_checked",
            "remark": graph_message
        }

    cookies = get_sharepoint_cookies()
    
    # ดึง Request Digest Token
    context_url = f"{site_url}/_api/contextinfo"
    headers_ctx = {
        "Accept": "application/json;odata=verbose",
        "User-Agent": "SharePoint-Permission-Manager/1.0",
        "X-FORMS_BASED_AUTH_ACCEPTED": "f"
    }
    
    try:
        res_ctx = requests.post(
            context_url,
            cookies=cookies,
            headers=headers_ctx,
            allow_redirects=False,
            timeout=20
        )
        if res_ctx.status_code != 200:
            detail = sharepoint_auth_error_detail(res_ctx)
            return {
                "status": "Error",
                "remark": f"SharePoint authentication/authorization failed (HTTP {res_ctx.status_code}): {detail}"
            }
            
        form_digest = res_ctx.json()['d']['GetContextWebInformation']['FormDigestValue']
    except Exception as e:
        # ลบบรรทัด os.remove(COOKIE_FILE) ออกแล้ว
        return {"status": "Error", "remark": f"Auth Failed: {str(e)}"}

    headers = {
        "Accept": "application/json;odata=verbose",
        "Content-Type": "application/json;odata=verbose",
        "User-Agent": "SharePoint-Permission-Manager/1.0",
        "X-FORMS_BASED_AUTH_ACCEPTED": "f",
        "X-RequestDigest": form_digest
    }

    encoded_path = urllib.parse.quote(relative_folder_path)
    folder_url = f"{site_url}/_api/web/GetFolderByServerRelativeUrl('{encoded_path}')/ListItemAllFields"

    # Break Inheritance
    break_url = f"{folder_url}/breakroleinheritance(copyRoleAssignments=true, clearSubscopes=true)"
    break_res = requests.post(break_url, cookies=cookies, headers=headers, timeout=20)
    if break_res.status_code not in [200, 204]:
        detail = response_error_detail(break_res)
        suffix = f": {detail}" if detail else ""
        return {"status": "Error", "remark": f"Break inheritance failed (Code: {break_res.status_code}){suffix}"}

    # Get Principal ID จาก Email
    ensure_url = f"{site_url}/_api/web/ensureuser"
    user_res = requests.post(ensure_url, cookies=cookies, headers=headers, json={"logonName": email}, timeout=20)
    if user_res.status_code not in [200, 201]:
        detail = response_error_detail(user_res)
        suffix = f": {detail}" if detail else ""
        return {"status": "Error", "remark": f"User not found: {email} (Code: {user_res.status_code}){suffix}"}
    
    principal_id = user_res.json()['d']['Id']

    if action_type == "GRANT":
        role_def_id = 1073741827 if "Edit" in role_name else 1073741826
        add_url = f"{folder_url}/roleassignments/addroleassignment(principalid={principal_id}, roledefid={role_def_id})"
        res = requests.post(add_url, cookies=cookies, headers=headers, timeout=20)
        
        if res.status_code in [200, 201, 204]:
            status_text = "Edit" if role_def_id == 1073741827 else "Read Only"
            folder_url = build_sharepoint_folder_url(site_url, relative_folder_path)
            email_result = send_graph_email(email, relative_folder_path, status_text, "GRANT", folder_url, start_date, end_date)
            return {
                "status": status_text,
                "email_status": email_result["status"],
                "remark": f"Granted successfully; {email_result['remark']}"
            }
        detail = response_error_detail(res)
        suffix = f": {detail}" if detail else ""
        return {"status": "Error", "remark": f"GRANT Failed (Code: {res.status_code}){suffix}"}
            
    elif action_type == "REVOKE":
        remove_url = f"{folder_url}/roleassignments/getbyprincipalid({principal_id})"
        delete_headers = headers.copy()
        delete_headers["IF-MATCH"] = "*"
        delete_headers["X-HTTP-Method"] = "DELETE"
        
        res = requests.post(remove_url, cookies=cookies, headers=delete_headers, timeout=20)
        
        # 200, 204 คือลบสำเร็จ | 404 คือไม่มีสิทธิ์เดิมอยู่แล้ว
        if res.status_code in [200, 204, 404, 500]:
            email_result = send_graph_email(email, relative_folder_path, "None", "REVOKE")
            return {
                "status": "ยกเลิก",
                "email_status": email_result["status"],
                "remark": f"Revoked successfully; {email_result['remark']}"
            }

        return {"status": "Error", "remark": f"REVOKE Failed (Code: {res.status_code})"}

    return {"status": "Error", "remark": "Unknown Action"}


def send_graph_email(email_to, folder_name, role_name, action_type, folder_url=None, start_date="", end_date=""):
    try:
        folder_subject = folder_name.rstrip("/").split("/")[-1]
        if action_type == "GRANT":
            status_title = "Access Granted"
            action_desc = "Access Granted"
            subject = f"[Budget Planning] Notification - Access Granted : {folder_subject}"
        else:
            status_title = "Access Revoked"
            action_desc = "Access Revoked"
            subject = f"[Budget Planning] Notification - Access Revoked : {folder_subject}"

        folder_display_name = escape(folder_name.rstrip("/").split("/")[-1])
        role_colors = {
            "Edit": ("#166534", "#dcfce7"),
            "Read Only": ("#0369a1", "#e0f2fe"),
            "None": ("#b91c1c", "#fee2e2"),
        }
        role_text = str(role_name or "")
        role_foreground, role_background = role_colors.get(role_text, ("#374151", "#f3f4f6"))
        role_display_html = (
            f'<strong style="color: {role_foreground}; background-color: {role_background}; '
            f'padding: 4px 10px; border-radius: 4px; display: inline-block;">'
            f'{escape(role_text)}</strong>'
        )
        folder_link_html = ""
        resource_name_html = folder_display_name
        period_html = ""
        if action_type == "GRANT" and folder_url:
            safe_folder_url = escape(folder_url, quote=True)
            resource_name_html = f'<a href="{safe_folder_url}" target="_blank" style="color: #0078d4; font-weight: bold; text-decoration: underline;">{folder_display_name}</a>'
            folder_link_html = f"""
                    <tr>
                        <td colspan="2" style="padding: 15px 8px 5px 8px;">
                            <a href="{safe_folder_url}" target="_blank" style="background-color: #0078d4; color: white; padding: 10px 18px; text-decoration: none; border-radius: 4px; display: inline-block; font-weight: bold;">Open Folder in SharePoint</a>
                        </td>
                    </tr>
            """

            period_html = f"""
                    <tr><td style="padding: 8px;"><b>ช่วงเวลาให้สิทธิ์:</b></td><td style="padding: 8px;">{escape(format_thai_short_date(start_date))} ถึง {escape(format_thai_short_date(end_date))}</td></tr>
            """

        html_body = f"""
        <html>
        <body style="font-family: Arial, sans-serif;">
                <div style="background-color: #0078d4; color: white; padding: 20px; font-size: 18px; font-weight: bold;">
                Budget Planning - Notification
            </div>
            <div style="padding: 20px; border: 1px solid #ddd;">
                <p>Dear User,</p>
                <h3>{status_title}</h3>
                <p>แจ้งสถานะการเข้าถึงโฟลเดอร์ <b>Budget Planning</b>.</p>
                <table style="width: 100%; border-collapse: collapse;">
                    <tr><td style="padding: 8px; width: 30%;"><b>Action:</b></td><td style="padding: 8px;">{action_desc}</td></tr>
                    <tr><td style="padding: 8px;"><b>ชื่อโฟลเดอร์:</b></td><td style="padding: 8px;">{resource_name_html}</td></tr>
                    <tr><td style="padding: 8px;"><b>สิทธิ์การเข้าถึง:</b></td><td style="padding: 8px;">{role_display_html}</td></tr>
                    {period_html}
                    {folder_link_html}
                </table>
                <br>
                <p style="color: #666; font-size: 12px;">This is an automated notification from Budget Planning.</p>
            </div>
        </body>
        </html>
        """
        
        token = get_graph_access_token()
        sender_path = urllib.parse.quote(SENDER_EMAIL, safe="")
        endpoint = f"https://graph.microsoft.com/v1.0/users/{sender_path}/sendMail"
        response = requests.post(
            endpoint,
            headers={
                "Authorization": f"Bearer {token}",
                "Content-Type": "application/json",
            },
            json={
                "message": {
                    "subject": subject,
                    "body": {"contentType": "HTML", "content": html_body},
                    "toRecipients": [{"emailAddress": {"address": email_to}}],
                },
                "saveToSentItems": True,
            },
            timeout=15,
        )
        if response.status_code != 202:
            raise RuntimeError(f"Microsoft Graph sendMail ล้มเหลว (HTTP {response.status_code})")

        print(f"[Email Success] ส่งอีเมลแจ้งเตือนไปยัง {email_to} เรียบร้อยแล้ว")
        return {"status": "sent", "remark": f"ส่งอีเมลสำเร็จไปยัง {email_to}"}
    except Exception as e:
        error_message = f"ส่งอีเมลไม่สำเร็จ ({type(e).__name__}): {e}"
        print(f"[Email Failed] {error_message}")
        return {"status": "failed", "remark": error_message}
