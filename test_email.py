"""测试发邮件：给富力达发送订单表"""
import smtplib
import socket
from base64 import b64encode, b64decode
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders
import os
import sys

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

def _load_env():
    env_path = os.path.join(SCRIPT_DIR, ".env")
    if os.path.exists(env_path):
        with open(env_path, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if line and not line.startswith("#") and "=" in line:
                    key, val = line.split("=", 1)
                    key, val = key.strip(), val.strip()
                    if key not in os.environ:
                        os.environ[key] = val

_load_env()

try:
    import spnego
    HAVE_SPNEGO = True
except ImportError:
    HAVE_SPNEGO = False

SMTP_SERVER = os.environ.get("EMAIL_SMTP_SERVER", "owa.sinotrans.com")
SMTP_PORT = int(os.environ.get("EMAIL_SMTP_PORT", "587"))
SENDER = os.environ["EMAIL_SENDER"]
AUTH_CODE = os.environ["EMAIL_PASSWORD"]
NTLM_USER = os.environ.get("EMAIL_USERNAME", SENDER)
RECEIVER = "auroraqjy@163.com"  # 富力达测试用
DATE_STR = "20260624"
TIMEOUT = 30
import logging
logging.basicConfig(level=logging.DEBUG)

ATTACHMENT = os.path.join(SCRIPT_DIR, "output", "20260616_第2次", "富力达.xlsx")

if not os.path.exists(ATTACHMENT):
    # 回退找最新目录
    output_dir = os.path.join(SCRIPT_DIR, "output")
    for d in sorted(os.listdir(output_dir), reverse=True):
        path = os.path.join(output_dir, d, "富力达.xlsx")
        if os.path.exists(path):
            ATTACHMENT = path
            break

print(f"发件: {SENDER}")
print(f"收件: {RECEIVER}")
print(f"附件: {ATTACHMENT}")
sys.stdout.flush()

# 构造邮件
msg = MIMEMultipart()
msg["From"] = SENDER
msg["To"] = RECEIVER
msg["Subject"] = f"壳牌订单调度表_{DATE_STR}"
msg.attach(MIMEText("请查收今日订单，附件为贵司配送明细。", "plain", "utf-8"))

with open(ATTACHMENT, "rb") as f:
    part = MIMEBase("application", "octet-stream")
    part.set_payload(f.read())
encoders.encode_base64(part)
part.add_header("Content-Disposition", "attachment", filename=os.path.basename(ATTACHMENT))
msg.attach(part)

def _ntlm_login(conn, username, password):
    conn.ehlo("test")
    auth = spnego.client(username, password,
                         hostname=conn.sock.getpeername()[0],
                         service="SMTP", protocol="ntlm")
    code, _ = conn.docmd("AUTH", "NTLM")
    assert code == 334, f"AUTH NTLM: {code}"
    out_token = auth.step(None)
    code, resp = conn.docmd(b64encode(out_token).decode())
    assert code == 334, f"NTLM Type1: {code}"
    challenge = b64decode(resp.decode().strip())
    out_token = auth.step(challenge)
    code, _ = conn.docmd(b64encode(out_token).decode())
    assert code == 235, f"NTLM Type3: {code}"

# 发送：优先 NTLM，回退到标准 TLS
if HAVE_SPNEGO:
    try:
        print(f"\nNTLM 连接 {SMTP_SERVER}:{SMTP_PORT} ...")
        server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT, timeout=TIMEOUT)
        _ntlm_login(server, NTLM_USER, AUTH_CODE)
        print("NTLM 认证成功，正在发送...")
        server.sendmail(SENDER, [RECEIVER], msg.as_string())
        server.quit()
        print(f"\n✅ 发送成功！（NTLM 端口 {SMTP_PORT}）请检查收件箱。")
        sys.exit(0)
    except Exception as e:
        print(f"NTLM 失败: {e}")
        try: server.quit()
        except: pass

# 回退：标准 TLS + LOGIN
ports_to_try = [(SMTP_PORT, SMTP_PORT == 465)]
if 465 not in [p for p, _ in ports_to_try]:
    ports_to_try.append((465, True))
if 587 not in [p for p, _ in ports_to_try]:
    ports_to_try.append((587, False))
for port, use_ssl in ports_to_try:
    try:
        print(f"\n尝试连接 {SMTP_SERVER}:{port} ...")
        sys.stdout.flush()
        if use_ssl:
            server = smtplib.SMTP_SSL(SMTP_SERVER, port, timeout=TIMEOUT)
        else:
            server = smtplib.SMTP(SMTP_SERVER, port, timeout=TIMEOUT)
            server.set_debuglevel(2)
            print("已连接，启用 TLS ...")
            sys.stdout.flush()
            server.starttls()
            server.ehlo_or_helo_if_needed()
        print("已连接，正在登录...")
        sys.stdout.flush()
        server.login(SENDER, AUTH_CODE)
        print("登录成功，正在发送...")
        sys.stdout.flush()
        server.sendmail(SENDER, [RECEIVER], msg.as_string())
        server.quit()
        print(f"\n✅ 发送成功！（端口 {port}）请检查收件箱。")
        sys.stdout.flush()
        break
    except (socket.timeout, TimeoutError) as e:
        print(f"端口 {port} 连接超时")
    except Exception as e:
        print(f"端口 {port} 失败: {e}")
else:
    print(f"\n❌ 所有端口均失败。请检查：1) 网络是否可访问 {SMTP_SERVER}  2) 用户名密码是否正确")
