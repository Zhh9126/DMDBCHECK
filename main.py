#!/usr/bin/env python3
# -*- coding:utf-8 -*-
import warnings
warnings.filterwarnings("ignore", category=DeprecationWarning)
warnings.filterwarnings("ignore", category=FutureWarning)
warnings.filterwarnings("ignore", category=UserWarning)

# 在导入其他模块之前设置环境变量
import os
os.environ['CRYPTGRAPHY_OPENSSL_NO_LEGACY'] = '1'

import sys
import logging

# 配置日志 - 减少控制台输出
logging.basicConfig(
    level=logging.WARNING,  # 改为WARNING级别，减少日志输出
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('/tmp/dm_checker.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

import subprocess
import argparse
import platform
from datetime import datetime
from pathlib import Path
import configparser
import json
import time
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
import re
import base64
from cryptography.fernet import Fernet
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC

# 字符串清理函数
def clean_string(text):
    """清理字符串，移除XML/Excel不兼容的字符"""
    if text is None:
        return ""
    
    # 转换为字符串
    text = str(text)
    
    # 移除NULL字节和控制字符（除了tab、换行、回车）
    cleaned = ""
    for char in text:
        if char == '\t' or char == '\n' or char == '\r':
            cleaned += char
        elif ord(char) >= 32 or char in '\t\n\r':
            cleaned += char
    
    # 移除其他可能的问题字符
    cleaned = re.sub(r'[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f]', '', cleaned)
    
    return cleaned.strip()

# 导入许可证管理器
try:
    from license_manager import LicenseValidator
    HAS_LICENSE = True
except ImportError:
    HAS_LICENSE = False

# 修复docx打包问题
def fix_docx_template_path():
    """修复docx库模板路径问题"""
    try:
        if getattr(sys, 'frozen', False):
            base_path = os.path.dirname(sys.executable)
        else:
            base_path = os.path.dirname(os.path.abspath(__file__))
        
        docx_template_dir = os.path.join(base_path, 'docx_templates')
        os.makedirs(docx_template_dir, exist_ok=True)
        
        return True
    except:
        return False

# 初始化修复
fix_docx_template_path()

try:
    import docx
    from docx.shared import Cm, Inches, Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    HAS_EXCEL = True
except ImportError:
    HAS_EXCEL = False

# 密码加密管理器
class PasswordEncryptor:
    """密码加密管理器"""
    
    def __init__(self, master_key=None):
        """初始化加密器"""
        self.master_key = master_key or self._get_default_master_key()
        self.fernet = self._create_fernet(self.master_key)
    
    def _get_default_master_key(self):
        """获取默认主密钥（基于机器特征）"""
        try:
            # 使用机器特征生成基础密钥
            machine_id = platform.node()  # 主机名
            system_info = platform.system() + platform.release()
            base_key = f"{machine_id}_{system_info}_dm_inspector_v1"
            
            # 使用PBKDF2派生密钥
            kdf = PBKDF2HMAC(
                algorithm=hashes.SHA256(),
                length=32,
                salt=b'dm_inspector_salt',
                iterations=100000,
            )
            key = base64.urlsafe_b64encode(kdf.derive(base_key.encode()))
            return key
        except:
            # 备用方案：固定密钥（安全性较低，但保证可用性）
            return Fernet.generate_key()
    
    def _create_fernet(self, key):
        """创建Fernet加密器"""
        try:
            return Fernet(key)
        except:
            # 如果密钥格式错误，生成新密钥
            new_key = Fernet.generate_key()
            return Fernet(new_key)
    
    def encrypt_password(self, password):
        """加密密码"""
        if not password:
            return ""
        try:
            password_str = str(password)
            password_bytes = password_str.encode('utf-8')
            encrypted = self.fernet.encrypt(password_bytes)
            encrypted_str = base64.urlsafe_b64encode(encrypted).decode('utf-8')
            return encrypted_str
            
        except Exception as e:
            print(f"加密密码时出错: {e}")
            return str(password)
    
    def decrypt_password(self, encrypted_password):
        """解密密码"""
        if not encrypted_password:
            return ""
        
        encrypted_str = str(encrypted_password)
        
        try:
            encrypted_bytes = base64.urlsafe_b64decode(encrypted_str.encode('utf-8'))
            decrypted = self.fernet.decrypt(encrypted_bytes)
            return decrypted.decode('utf-8')
        except Exception as e:
            return encrypted_str

# 控制台输出美化 - 简化版本
class ConsolePrinter:
    @staticmethod
    def print_separator():
        print("=" * 60)
    
    @staticmethod
    def print_title(title):
        ConsolePrinter.print_separator()
        print(f"🎯 {title}")
        ConsolePrinter.print_separator()
    
    @staticmethod
    def print_success(msg):
        print(f"✅ {msg}")
    
    @staticmethod
    def print_info(msg):
        print(f"ℹ️  {msg}")
    
    @staticmethod
    def print_warning(msg):
        print(f"⚠️  {msg}")
    
    @staticmethod
    def print_error(msg):
        print(f"❌ {msg}")
    
    @staticmethod
    def print_progress(current, total, prefix="", suffix="", length=30):
        """简化的进度条"""
        percent = 100 * (current / float(total))
        filled_length = int(length * current // total)
        bar = "█" * filled_length + "▒" * (length - filled_length)
        print(f"\r{prefix} |{bar}| {percent:.1f}% {suffix}", end="", flush=True)
        if current >= total:
            print()

# 许可证管理器包装类
class LicenseManager:
    def __init__(self):
        self.validator = None
        self.license_info = None
        self.license_checked = False
    
    def init_license(self):
        """初始化许可证系统"""
        if not HAS_LICENSE:
            self.license_info = {
                "is_valid": True,
                "message": "试用模式",
                "remaining_days": 999,
                "license_type": "TRIAL"
            }
            return True
        
        try:
            self.validator = LicenseValidator()
            self.license_info = self.validator.get_license_info()
            
            if not self.license_info["is_valid"]:
                ConsolePrinter.print_error("许可证验证失败")
                return False
            else:
                if not self.license_checked:
                    license_type = self.license_info.get('license_type', 'UNKNOWN')
                    if license_type == "PERMANENT":
                        ConsolePrinter.print_success("永久许可证验证成功")
                    else:
                        remaining_days = self.license_info.get('remaining_days', 0)
                        ConsolePrinter.print_success(f"试用许可证验证成功，剩余 {remaining_days} 天")
                    self.license_checked = True
                return True
                
        except Exception:
            ConsolePrinter.print_error("许可证初始化失败")
            return False
    
    def check_license(self):
        """检查许可证有效性"""
        if not HAS_LICENSE:
            return True
        
        if not self.validator:
            return False
        
        try:
            validation_result = self.validator.validate_license()
            
            if isinstance(validation_result, tuple) and len(validation_result) == 4:
                is_valid, message, remaining_days, license_type = validation_result
            elif isinstance(validation_result, tuple) and len(validation_result) == 3:
                is_valid, message, remaining_days = validation_result
                license_type = "UNKNOWN"
            else:
                return False
            
            if not is_valid:
                ConsolePrinter.print_error("许可证无效")
                return False
            return True
            
        except Exception:
            ConsolePrinter.print_error("许可证检查失败")
            return False
    
    def get_license_status(self):
        """获取许可证状态"""
        return self.license_info
    
    def show_license_info(self):
        """显示许可证信息"""
        if self.license_info:
            ConsolePrinter.print_title("许可证信息")
            print(f"📄 状态: {'✅ 有效' if self.license_info['is_valid'] else '❌ 无效'}")
            print(f"📝 信息: {self.license_info['message']}")
            print(f"📅 剩余天数: {self.license_info['remaining_days']}")
            print(f"🔐 许可证类型: {self.license_info.get('license_type', '未知')}")
        else:
            ConsolePrinter.print_warning("未找到许可证信息")

# SSH远程执行器 - 简化版本
class SSHExecutor:
    """SSH远程命令执行器 - 简化版本"""
    
    def __init__(self, host_info, encryptor):
        self.host_info = host_info
        self.encryptor = encryptor
        self.timeout = 120
        self.logger = logging.getLogger(f"SSHExecutor.{host_info.get('host', 'unknown')}")
    
    def execute_command(self, command, timeout=None):
        """执行远程命令 - 简化版本"""
        if timeout is None:
            timeout = self.timeout
            
        try:
            import paramiko
        except ImportError as e:
            error_msg = f"未安装paramiko: {e}"
            self.logger.error(error_msg)
            return None
        
        try:
            ssh = paramiko.SSHClient()
            ssh.set_missing_host_key_policy(paramiko.AutoAddPolicy())
            
            # 解密SSH密码
            ssh_password = self.host_info.get('ssh_password', '')
            if ssh_password and self._is_encrypted_format(ssh_password):
                ssh_password = self.encryptor.decrypt_password(ssh_password)
            
            host = self.host_info['host']
            port = self.host_info.get('ssh_port', 22)
            user = self.host_info.get('ssh_user')
            
            self.logger.info(f"正在连接SSH: {user}@{host}:{port}")
            
            # 连接参数
            connect_kwargs = {
                'hostname': host,
                'port': port,
                'username': user,
                'password': ssh_password,
                'timeout': timeout,
                'allow_agent': False,
                'look_for_keys': False,
                'banner_timeout': 30,
                'auth_timeout': 30
            }
            
            # 移除空值参数
            connect_kwargs = {k: v for k, v in connect_kwargs.items() if v is not None}
            
            ssh.connect(**connect_kwargs)
            
            self.logger.info(f"执行SSH命令: {command}")
            stdin, stdout, stderr = ssh.exec_command(command, timeout=timeout, get_pty=True)
            
            # 读取输出
            output = stdout.read().decode('utf-8', errors='ignore').strip()
            error = stderr.read().decode('utf-8', errors='ignore').strip()
            
            exit_status = stdout.channel.recv_exit_status()
            
            ssh.close()
            
            if exit_status != 0:
                self.logger.warning(f"命令退出状态非零: {exit_status}, 错误: {error}")
            
            if error and not output:
                return f"错误: {error} (退出码: {exit_status})"
            
            self.logger.info(f"命令执行成功，输出长度: {len(output)}")
            return output
            
        except paramiko.AuthenticationException as e:
            error_msg = f"SSH认证失败: {e}"
            self.logger.error(error_msg)
            return error_msg
        except paramiko.SSHException as e:
            error_msg = f"SSH连接异常: {e}"
            self.logger.error(error_msg)
            return error_msg
        except Exception as e:
            error_msg = f"SSH执行失败: {e}"
            self.logger.error(error_msg)
            return error_msg
    
    def _is_encrypted_format(self, password):
        """判断密码是否是加密格式"""
        password_str = str(password)
        try:
            if len(password_str) > 50 and re.match(r'^[A-Za-z0-9-_]*={0,2}$', password_str):
                return True
            return False
        except:
            return False

# 达梦数据库监视器检查类 - 简化输出版本
class DMMonitorChecker:
    """达梦数据库监视器检查器 - 简化输出版本"""
    
    def __init__(self, db_info, encryptor):
        self.db_info = db_info
        self.encryptor = encryptor
        self.results = {}
        self.ssh_executor = None
        self.logger = logging.getLogger(f"DMMonitorChecker.{db_info.get('name', 'unknown')}")
    
    def _initialize_ssh(self):
        """初始化SSH连接器"""
        if not self.ssh_executor:
            ssh_info = {
                'host': self.db_info['host'],
                'ssh_port': self.db_info.get('ssh_port', 22),
                'ssh_user': self.db_info.get('ssh_user'),
                'ssh_password': self.db_info.get('ssh_password')
            }
            self.ssh_executor = SSHExecutor(ssh_info, self.encryptor)
        return self.ssh_executor
    
    def get_memory_usage(self, ssh_executor):
        """计算内存利用率"""
        cmd = "free -m | awk '/Mem:/ {print $2, $3}'"
        mem_info = ssh_executor.execute_command(cmd)
        
        if not mem_info or "失败" in mem_info:
            return "0.00%"
        
        try:
            total = int(mem_info.split()[0])
            used = int(mem_info.split()[1])
            
            if total == 0:
                return "0.00%"
            
            usage_percent = (used / total) * 100
            return f"{usage_percent:.2f}%"
        except:
            return "0.00%"
    
    def clean_field_value(self, raw_value):
        """字段值清洗函数"""
        if not raw_value:
            return ""
        
        parts = raw_value.strip().split()
        for part in parts:
            if part and re.match(r'[A-Za-z0-9\.]', part):
                return part
        return ""
    
    def extract_show_info(self, monitor_output, target_instance):
        """提取show命令关键字段"""
        lines = monitor_output.split('\n')
        ep_info_found = False
        ep_info_lines = []
        
        for line in lines:
            if "EP INFO:" in line:
                ep_info_found = True
                continue
            if "<<DATABASE GLOBAL INFO:>>" in line or "#================================================================================#" in line:
                ep_info_found = False
                continue
            if ep_info_found and len(ep_info_lines) < 10:
                ep_info_lines.append(line)
                if target_instance in line:
                    break
        
        result_lines = []
        for line in ep_info_lines:
            if target_instance in line:
                parts = line.split()
                if len(parts) >= 6:
                    inst_ip = self.clean_field_value(parts[0])
                    inst_ok = self.clean_field_value(parts[2])
                    istatus = self.clean_field_value(parts[4])
                    imode = self.clean_field_value(parts[5])
                    
                    result_lines.append(f"  - INST_IP:    {inst_ip or '未获取到'}")
                    result_lines.append(f"  - INST_OK:    {inst_ok or '未获取到'}")
                    result_lines.append(f"  - ISTATUS:    {istatus or '未获取到'}")
                    result_lines.append(f"  - IMODE:      {imode or '未获取到'}")
                break
        
        return result_lines
    
    def run_all_checks(self):
        """运行所有达梦数据库检查 - 简化输出版本"""
        db_name = self.db_info.get('name', '未知')
        host = self.db_info.get('host', '未知')
        
        self.logger.info(f"开始健康检查: {db_name} ({host})")
        print(f"\n📊 开始检查数据库: {db_name} ({host})")
        
        try:
            # 初始化SSH执行器
            ssh_executor = self._initialize_ssh()
            if not ssh_executor:
                error_msg = "SSH执行器初始化失败"
                self._set_all_checks_failed(error_msg)
                return self.results
            
            # 测试SSH连接
            print("   🔌 测试SSH连接...", end="", flush=True)
            test_result = ssh_executor.execute_command("echo 'SSH_TEST_SUCCESS' && whoami", timeout=15)
            if not test_result or "SSH_TEST_SUCCESS" not in test_result:
                error_msg = f"SSH连接测试失败: {test_result}"
                print(" ❌")
                self.logger.error(error_msg)
                self._set_all_checks_failed(error_msg)
                return self.results
            print(" ✅")
            
            checks = [
                ("存储使用情况", self.check_storage_usage, ssh_executor),
                ("内存使用情况", self.check_memory_usage, ssh_executor),
                ("主机运行时长", self.check_host_uptime, ssh_executor),
                ("CPU使用情况", self.check_cpu_usage, ssh_executor),
                ("网络连接情况", self.check_network_connections, ssh_executor),
                ("监听端口状态", self.check_listening_ports, ssh_executor),
                ("进程状态", self.check_process_status, ssh_executor),
                ("异常日志检查", self.check_error_logs, ssh_executor),
                ("备份信息检查", self.check_backup_info, ssh_executor),
                ("监视器巡检", self.check_monitor_info, ssh_executor),
                ("SHOW OPEN INFO完整输出", self.check_open_info_complete, ssh_executor)
            ]
            
            total_checks = len(checks)
            successful_checks = 0
            
            print("   📋 执行检查项目...")
            for i, (name, check_func, executor) in enumerate(checks, 1):
                try:
                    self.logger.info(f"执行检查项: {name}")
                    
                    result = check_func(executor)
                    if result and result.get('data'):
                        # 验证数据是否有效
                        has_valid_data = False
                        for row in result['data']:
                            if any(cell and str(cell).strip() and 
                                   "错误" not in str(cell) and 
                                   "失败" not in str(cell) and
                                   "未找到" not in str(cell) for cell in row):
                                has_valid_data = True
                                break
                        
                        if has_valid_data:
                            self.results[name] = result
                            successful_checks += 1
                            self.logger.info(f"检查项 '{name}' 完成，数据有效")
                        else:
                            self.results[name] = {
                                "columns": ["状态"],
                                "data": [["检查完成但无有效数据"]]
                            }
                            self.logger.warning(f"检查项 '{name}' 无有效数据")
                    else:
                        self.results[name] = {
                            "columns": ["状态"],
                            "data": [["检查失败或无数据返回"]]
                        }
                        self.logger.warning(f"检查项 '{name}' 失败或无数据")
                        
                except Exception as e:
                    error_msg = f"检查项 '{name}' 执行异常: {e}"
                    self.logger.error(error_msg, exc_info=True)
                    self.results[name] = {
                        "columns": ["错误"],
                        "data": [[error_msg]]
                    }
            
            self.logger.info(f"检查完成: {successful_checks}/{total_checks} 项成功")
            if successful_checks > 0:
                print(f"   ✅ 检查完成: {successful_checks}/{total_checks} 项成功")
            else:
                print(f"   ❌ 所有检查项均失败")
                
            return self.results
            
        except Exception as e:
            error_msg = f"检查过程发生异常: {e}"
            self.logger.error(error_msg, exc_info=True)
            self._set_all_checks_failed(error_msg)
            return self.results
    
    def _set_all_checks_failed(self, error_msg):
        """设置所有检查项为失败状态"""
        check_names = [
            "存储使用情况", "内存使用情况", "主机运行时长", "CPU使用情况",
            "网络连接情况", "监听端口状态", "进程状态", "异常日志检查",
            "备份信息检查", "监视器巡检", "SHOW OPEN INFO完整输出"
        ]
        
        for name in check_names:
            self.results[name] = {
                "columns": ["错误"],
                "data": [[error_msg]]
            }

    def check_storage_usage(self, ssh_executor):
        """检查存储使用情况 - 使用自定义路径或默认目录"""
        try:
            # 获取自定义存储目录，如果未定义则使用默认列表
            custom_path = self.db_info.get('storage_path')
            if custom_path:
                directories = [custom_path]  # 单个目录
            else:
                # 默认尝试多个可能的目录
                directories = ["/dm", "/dm7", "/dm8", "/home/dmdba"]
            
            for directory in directories:
                cmd = f"df -h {directory} 2>/dev/null | tail -n 1"
                result = ssh_executor.execute_command(cmd)
                
                if result and "失败" not in result and "文件系统" not in result:
                    parts = result.split()
                    if len(parts) >= 6:
                        return {
                            "columns": ["目录", "总空间", "已用", "剩余", "使用率"],
                            "data": [[directory, parts[1], parts[2], parts[3], parts[4]]]
                        }
            
            return {
                "columns": ["状态"],
                "data": [["未找到达梦数据库相关目录"]]
            }
        except Exception as e:
            error_msg = f"存储检查异常: {e}"
            self.logger.error(error_msg)
            return {
                "columns": ["错误"],
                "data": [[error_msg]]
            }
    
    def check_memory_usage(self, ssh_executor):
        """检查内存使用情况"""
        usage = self.get_memory_usage(ssh_executor)
        return {
            "columns": ["内存利用率"],
            "data": [[usage]]
        }
    
    def check_host_uptime(self, ssh_executor):
        """检查主机运行时长"""
        cmd = "uptime -p 2>/dev/null || echo '未获取到（系统不支持uptime -p）'"
        result = ssh_executor.execute_command(cmd)
        return {
            "columns": ["主机运行时长"],
            "data": [[clean_string(result or "未获取到")]]
        }
    
    def check_cpu_usage(self, ssh_executor):
        """检查CPU使用情况"""
        cmd = "uptime"
        result = ssh_executor.execute_command(cmd)
        
        if result and "失败" not in result:
            parts = result.split()
            if len(parts) >= 10:
                current_time = clean_string(parts[0])
                user_count = clean_string(parts[3])
                load_avg = clean_string(f"{parts[-3]}, {parts[-2]}, {parts[-1]}")
                
                return {
                    "columns": ["当前时间", "登录用户数", "1/5/15分钟CPU负载"],
                    "data": [[current_time, user_count, load_avg]]
                }
        
        return {
            "columns": ["状态"],
            "data": [["CPU信息获取失败"]]
        }
    
    def check_network_connections(self, ssh_executor):
        """检查网络连接情况"""
        cmd = "ss -autnp 2>/dev/null | grep -w ESTAB | grep -w dmserver | tail -n 5 | wc -l"
        result = ssh_executor.execute_command(cmd)
        
        if result and result.isdigit():
            count = int(result)
            status = "正常" if count > 0 else "异常"
            return {
                "columns": ["网络连接状态", "检测到的连接数"],
                "data": [[status, count]]
            }
        
        return {
            "columns": ["网络连接状态"],
            "data": [["异常（未检测到符合条件的连接/连接失败）"]]
        }
    
    def check_listening_ports(self, ssh_executor):
        """检查监听端口状态"""
        cmd = "ss -tnlp 2>/dev/null | egrep -w 'dmserver|asm|css|:22' | wc -l"
        result = ssh_executor.execute_command(cmd)
        
        if result and result.isdigit():
            count = int(result)
            status = "正常" if count > 0 else "异常"
            return {
                "columns": ["监听端口状态", "监听端口数"],
                "data": [[status, count]]
            }
        
        return {
            "columns": ["监听端口状态"],
            "data": [["异常（未监听/连接失败）"]]
        }
    
    def check_process_status(self, ssh_executor):
        """检查进程状态"""
        cmd = "ps -ef 2>/dev/null | grep -w /dm | grep -v grep | wc -l"
        result = ssh_executor.execute_command(cmd)
        
        if result and result.isdigit():
            count = int(result)
            status = "正常" if count > 0 else "异常"
            return {
                "columns": ["进程状态", "进程数量"],
                "data": [[status, count]]
            }
        
        return {
            "columns": ["进程状态"],
            "data": [["异常（未找到进程/连接失败）"]]
        }
    
    def check_error_logs(self, ssh_executor):
        """检查异常日志 - 使用自定义日志目录"""
        log_path = self.db_info.get('log_path', '/dm/dbms/log')
        today_date = datetime.now().strftime('%Y-%m-%d')
        # 使用自定义路径
        cmd = f"find {log_path} -mtime -1 -type f -name 'dm_*' 2>/dev/null | while read log; do tail -200 \"$log\" | grep -w '{today_date}' | grep -w ERROR | head -n 5; done"
        result = ssh_executor.execute_command(cmd)
        
        if result and "失败" not in result and result.strip():
            errors = result.strip().split('\n')
            data = [[clean_string(error)] for error in errors[:5]]  # 最多显示5条错误
            return {
                "columns": ["ERROR日志"],
                "data": data
            }
        
        return {
            "columns": ["异常日志状态"],
            "data": [[f"未发现今日（{today_date}）的ERROR日志/无法获取日志"]]
        }
    
    def check_backup_info(self, ssh_executor):
        """检查备份信息 - 使用自定义备份目录"""
        backup_path = self.db_info.get('backup_path', '/dm/bak')
        # 获取今天的日期
        today_date = datetime.now().strftime('%Y%m%d')
        
        # 查找今天创建的备份文件
        cmd = f"find {backup_path} -type f -name '*{today_date}*' 2>/dev/null | head -n 5"
        result = ssh_executor.execute_command(cmd)
        
        if result and "失败" not in result and result.strip():
            backups = result.strip().split('\n')
            backup_count_cmd = f"find {backup_path} -type f -name '*{today_date}*' 2>/dev/null | wc -l"
            count_result = ssh_executor.execute_command(backup_count_cmd)
            count = count_result if count_result and count_result.isdigit() else len(backups)
            
            data = [["正常", f"{count}个", f"今天({today_date})有备份文件"]]
            for backup in backups[:3]:
                if backup.strip():
                    # 只显示文件名，不显示完整路径
                    backup_name = os.path.basename(backup.strip())
                    data.append(["", "", clean_string(backup_name)])
            
            return {
                "columns": ["备份状态", "备份数量", "备注"],
                "data": data
            }
        else:
            # 如果没有找到今天的备份，检查是否有其他日期的备份
            cmd_all = f"find {backup_path} -type f -mtime -7 2>/dev/null | head -n 3"
            result_all = ssh_executor.execute_command(cmd_all)
            
            if result_all and "失败" not in result_all and result_all.strip():
                # 有备份但不是今天的
                backups = result_all.strip().split('\n')
                backup_files = []
                for backup in backups:
                    if backup.strip():
                        backup_name = os.path.basename(backup.strip())
                        backup_files.append(clean_string(backup_name))
                
                return {
                    "columns": ["备份状态", "备份情况", "详细信息"],
                    "data": [
                        ["异常", f"今天({today_date})无备份", "有历史备份但非今天"],
                        ["", "最近备份文件:", ""]
                    ] + [["", "", file] for file in backup_files[:3]]
                }
            else:
                # 完全没有备份
                return {
                    "columns": ["备份状态"],
                    "data": [["异常", f"今天({today_date})无备份文件，且最近7天内无任何备份"]]
                }
    
    def check_monitor_info(self, ssh_executor):
        """检查监视器信息 - 简化版本"""
        try:
            monitor_ini = self.db_info.get('monitor_ini', '/dm/dbms/bin/monitor.ini')
            self.logger.info(f"检查监视器配置文件: {monitor_ini}")
            
            # 检查监视器文件是否存在
            check_cmd = f"ls -la {monitor_ini} 2>/dev/null || echo 'FILE_NOT_FOUND'"
            file_check = ssh_executor.execute_command(check_cmd)
            
            if "FILE_NOT_FOUND" in file_check:
                error_msg = f"监视器配置文件不存在: {monitor_ini}"
                self.logger.error(error_msg)
                return {
                    "columns": ["错误"],
                    "data": [[error_msg]]
                }
            
            self.logger.info(f"监视器配置文件存在: {monitor_ini}")
            
            # 检查dmmonitor二进制文件
            dmmonitor_check = ssh_executor.execute_command("which dmmonitor 2>/dev/null || echo 'DMONITOR_NOT_FOUND'")
            if "DMONITOR_NOT_FOUND" in dmmonitor_check:
                # 尝试在标准路径查找
                dmmonitor_check = ssh_executor.execute_command("ls -la /dm/dbms/bin/dmmonitor 2>/dev/null || echo 'DMONITOR_NOT_FOUND'")
            
            if "DMONITOR_NOT_FOUND" in dmmonitor_check:
                error_msg = "dmmonitor命令未找到"
                self.logger.error(error_msg)
                return {
                    "columns": ["错误"],
                    "data": [[error_msg]]
                }
            
            self.logger.info("dmmonitor命令可用")
            
            # 执行show和tip命令
            dm_cmd = f'''timeout 90 /dm/dbms/bin/dmmonitor "{monitor_ini}" <<'EOF'
show
tip
exit
EOF'''
            
            self.logger.info("执行监视器命令...")
            monitor_output = ssh_executor.execute_command(dm_cmd, timeout=120)
            
            if not monitor_output:
                error_msg = "监视器命令无输出"
                self.logger.error(error_msg)
                return {
                    "columns": ["监视器状态"],
                    "data": [[error_msg]]
                }
            
            if "失败" in monitor_output or "超时" in monitor_output or "错误" in monitor_output:
                self.logger.warning(f"监视器命令执行可能失败: {monitor_output[:200]}...")
                # 继续处理，可能仍有部分输出
            
            # 分析监视器输出
            results = []
            
            # 1. tip检查结果
            if "All groups' current active instances are OK!" in monitor_output:
                results.append(["tip状态", "✅ 正常"])
                self.logger.info("tip检查: 正常")
            else:
                results.append(["tip状态", "❌ 异常/未获取到"])
                self.logger.warning("tip检查: 异常或未获取到")
            
            # 2. show命令关键信息
            show_info_01 = self.extract_show_info(monitor_output, "PROD")
            show_info_02 = self.extract_show_info(monitor_output, "BACK")
            
            if show_info_01:
                for line in show_info_01:
                    results.append(["PROD", clean_string(line)])
                self.logger.info("PROD实例信息提取成功")
            else:
                results.append(["PROD", "未获取到信息"])
                self.logger.warning("PROD实例信息未获取到")
            
            if show_info_02:
                for line in show_info_02:
                    results.append(["BACK", clean_string(line)])
                self.logger.info("BACK实例信息提取成功")
            else:
                results.append(["BACK", "未获取到信息"])
                self.logger.warning("BACK实例信息未获取到")
            
            if len(results) <= 1:  # 只有tip状态
                results.append(["show信息", "未获取到有效信息"])
                self.logger.warning("show命令未返回有效信息")
            
            self.logger.info(f"监视器检查完成，共{len(results)}条结果")
            return {
                "columns": ["检查项", "结果"],
                "data": results
            }
            
        except Exception as e:
            error_msg = f"监视器检查异常: {e}"
            self.logger.error(error_msg, exc_info=True)
            return {
                "columns": ["错误"],
                "data": [[error_msg]]
            }
    
    def check_open_info_complete(self, ssh_executor):
        """检查SHOW OPEN INFO完整输出 - 简化版本"""
        try:
            monitor_ini = self.db_info.get('monitor_ini', '/dm/dbms/bin/monitor.ini')
            results = []
            
            commands = [
                ("PROD", "show open info prod"),
                ("BACK", "show open info back")
            ]
            
            for instance_name, command in commands:
                self.logger.info(f"执行SHOW OPEN INFO命令: {command}")
                
                # 单独执行每个命令
                dm_cmd = f'''timeout 120 /dm/dbms/bin/dmmonitor "{monitor_ini}" <<'EOF'
{command}
exit
EOF'''
                
                output = ssh_executor.execute_command(dm_cmd, timeout=150)
                results.append([f"{instance_name}实例 {command}", ""])
                
                if output and "失败" not in output and "超时" not in output:
                    lines = output.split('\n')
                    # 过滤有效输出
                    filtered_lines = []
                    for line in lines:
                        clean_line = clean_string(line.strip())
                        if (clean_line and 
                            command not in clean_line.lower() and 
                            "exit" not in clean_line.lower() and
                            "dmmonitor" not in clean_line.lower() and
                            len(clean_line) > 2):
                            filtered_lines.append(clean_line)
                    
                    if filtered_lines:
                        self.logger.info(f"{instance_name} SHOW OPEN INFO 获取到 {len(filtered_lines)} 行输出")
                        for i, line in enumerate(filtered_lines[:25], 1):  # 限制输出行数
                            results.append([f"{instance_name}行{i}", line])
                    else:
                        results.append([f"{instance_name}状态", "命令已执行但无有效输出"])
                        self.logger.warning(f"{instance_name} SHOW OPEN INFO 无有效输出")
                        # 显示部分原始输出用于调试
                        debug_lines = [clean_string(line.strip()) for line in lines[:3] if line.strip()]
                        for i, line in enumerate(debug_lines, 1):
                            results.append([f"{instance_name}原始行{i}", line])
                else:
                    error_msg = f"执行失败: {clean_string(output)}" if output else "执行失败: 无输出"
                    results.append([f"{instance_name}状态", error_msg])
                    self.logger.error(f"{instance_name} SHOW OPEN INFO 执行失败: {error_msg}")
                
                # 添加空行分隔
                results.append(["", ""])
            
            self.logger.info("SHOW OPEN INFO检查完成")
            return {
                "columns": ["项目", "输出内容"],
                "data": results
            }
            
        except Exception as e:
            error_msg = f"SHOW OPEN INFO检查异常: {e}"
            self.logger.error(error_msg, exc_info=True)
            return {
                "columns": ["错误"],
                "data": [[error_msg]]
            }

# 达梦数据库报告生成器 - 保持不变
class DMReportGenerator:
    def __init__(self, db_info, check_results, encryptor):
        self.db_info = db_info
        self.results = check_results
        self.encryptor = encryptor
        
        # 清理敏感信息
        self._sanitize_db_info()
    
    def _sanitize_db_info(self):
        """清理数据库信息中的敏感数据"""
        if 'ssh_password' in self.db_info:
            self.db_info['ssh_password'] = '***加密***'
    
    def _format_show_open_info(self, doc, data):
        """格式化SHOW OPEN INFO输出，使其更美观"""
        # 查找PROD和BACK部分的分隔点
        prod_start = None
        back_start = None
        
        for i, row in enumerate(data):
            if row[0] and "PROD实例" in row[0]:
                prod_start = i
            elif row[0] and "BACK实例" in row[0]:
                back_start = i
                break
        
        # 处理PROD部分
        if prod_start is not None:
            # 添加PROD标题
            prod_title = doc.add_paragraph()
            prod_title_run = prod_title.add_run("📊 PROD实例 SHOW OPEN INFO 输出")
            prod_title_run.font.name = '宋体'
            prod_title_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            prod_title_run.font.size = Pt(14)
            prod_title_run.font.bold = True
            prod_title_run.font.color.rgb = docx.shared.RGBColor(0, 100, 0)
            
            # 创建PROD表格
            prod_data = []
            end_index = back_start if back_start is not None else len(data)
            
            for i in range(prod_start, end_index):
                if data[i][0] and ("PROD行" in data[i][0] or "PROD原始行" in data[i][0]):
                    line_num = data[i][0].replace("PROD行", "").replace("PROD原始行", "").strip()
                    content = data[i][1] if len(data[i]) > 1 else ""
                    prod_data.append([line_num, clean_string(content)])
            
            if prod_data:
                prod_table = doc.add_table(rows=len(prod_data) + 1, cols=2)
                prod_table.style = 'Light Grid Accent 1'
                
                # 设置列宽比例为1:15
                for col_idx, width in enumerate([Cm(1), Cm(17)]):
                    for cell in prod_table.columns[col_idx].cells:
                        cell.width = width
                
                # 表头
                prod_table.cell(0, 0).text = "行号"
                prod_table.cell(0, 0).paragraphs[0].runs[0].font.bold = True
                prod_table.cell(0, 1).text = "内容"
                prod_table.cell(0, 1).paragraphs[0].runs[0].font.bold = True
                
                # 数据
                for i, (line_num, content) in enumerate(prod_data):
                    prod_table.cell(i + 1, 0).text = line_num
                    prod_table.cell(i + 1, 1).text = content
                    
                    # 设置等宽字体
                    for paragraph in prod_table.cell(i + 1, 1).paragraphs:
                        for run in paragraph.runs:
                            run.font.name = 'Courier New'
                            run.font.size = Pt(9)
            
            doc.add_paragraph()  # 添加空行
        
        # 处理BACK部分
        if back_start is not None:
            # 添加BACK标题
            back_title = doc.add_paragraph()
            back_title_run = back_title.add_run("📊 BACK实例 SHOW OPEN INFO 输出")
            back_title_run.font.name = '宋体'
            back_title_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            back_title_run.font.size = Pt(14)
            back_title_run.font.bold = True
            back_title_run.font.color.rgb = docx.shared.RGBColor(0, 0, 150)
            
            # 创建BACK表格
            back_data = []
            
            for i in range(back_start, len(data)):
                if data[i][0] and ("BACK行" in data[i][0] or "BACK原始行" in data[i][0]):
                    line_num = data[i][0].replace("BACK行", "").replace("BACK原始行", "").strip()
                    content = data[i][1] if len(data[i]) > 1 else ""
                    back_data.append([line_num, clean_string(content)])
            
            if back_data:
                back_table = doc.add_table(rows=len(back_data) + 1, cols=2)
                back_table.style = 'Light Grid Accent 1'
                
                # 设置列宽比例为1:15
                for col_idx, width in enumerate([Cm(1), Cm(15)]):
                    for cell in back_table.columns[col_idx].cells:
                        cell.width = width
                
                # 表头
                back_table.cell(0, 0).text = "行号"
                back_table.cell(0, 0).paragraphs[0].runs[0].font.bold = True
                back_table.cell(0, 1).text = "内容"
                back_table.cell(0, 1).paragraphs[0].runs[0].font.bold = True
                
                # 数据
                for i, (line_num, content) in enumerate(back_data):
                    back_table.cell(i + 1, 0).text = line_num
                    back_table.cell(i + 1, 1).text = content
                    
                    # 设置等宽字体
                    for paragraph in back_table.cell(i + 1, 1).paragraphs:
                        for run in paragraph.runs:
                            run.font.name = 'Courier New'
                            run.font.size = Pt(9)

    def _format_monitor_info(self, doc, data):
        """格式化监视器巡检信息"""
        if not data:
            return
        
        # 创建表格
        table = doc.add_table(rows=len(data), cols=2)
        table.style = 'Light Grid Accent 1'
        
        for row_idx, row_data in enumerate(data):
            for col_idx, cell_value in enumerate(row_data[:2]):  # 只取前两列
                cell = table.cell(row_idx, col_idx)
                cell.text = clean_string(str(cell_value)) if cell_value is not None else ""
                
                # 对于状态信息，添加颜色
                if col_idx == 1 and "正常" in str(cell_value):
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            run.font.color.rgb = docx.shared.RGBColor(0, 128, 0)
                elif col_idx == 1 and "异常" in str(cell_value):
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            run.font.color.rgb = docx.shared.RGBColor(255, 0, 0)
    
    def generate_word_report(self, output_path=None):
        """生成Word报告"""
        if not HAS_DOCX:
            ConsolePrinter.print_error("未安装python-docx，无法生成Word报告")
            return None
        
        try:
            doc = docx.Document()
            
            # 设置文档属性
            doc.core_properties.title = f"达梦数据库健康检查报告 - {self.db_info.get('name', '未知')}"
            doc.core_properties.author = "数据库管理员"
            doc.core_properties.subject = "达梦数据库健康检查"
            
            # 添加标题
            title = doc.add_heading('', 0)
            title_run = title.add_run("达梦数据库健康检查报告")
            title_run.font.name = '宋体'
            title_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            title_run.font.size = Pt(22)
            title_run.font.bold = True
            title_run.font.color.rgb = docx.shared.RGBColor(0, 0, 128)
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # 添加副标题
            subtitle = doc.add_paragraph()
            subtitle_run = subtitle.add_run(f"检查对象: {self.db_info.get('name', '未知数据库')}")
            subtitle_run.font.name = '宋体'
            subtitle_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            subtitle_run.font.size = Pt(14)
            subtitle_run.font.color.rgb = docx.shared.RGBColor(128, 0, 0)
            subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # 基本信息表格 - 添加运维单位和运维人员
            doc.add_heading('📋 一、基本信息', level=1)
            basic_info = [
                ('检查对象', self.db_info.get('name', '未知')),
                ('数据库地址', f"{self.db_info.get('host', '未知')}"),
                ('SSH端口', str(self.db_info.get('ssh_port', 22))),
                ('检查时间', datetime.now().strftime('%Y-%m-%d %H:%M:%S')),
                ('SSH用户', self.db_info.get('ssh_user', '未知')),
                ('监视器配置', self.db_info.get('monitor_ini', '未知')),
                ('运维单位', self.db_info.get('operation_unit', '中国移动')),
                ('运维人员', self.db_info.get('operator', '陈松坡')),
                ('描述信息', self.db_info.get('description', '无'))
            ]
            
            basic_table = doc.add_table(rows=len(basic_info), cols=2)
            basic_table.style = 'Light Grid Accent 1'
            
            for i, (label, value) in enumerate(basic_info):
                label_cell = basic_table.cell(i, 0)
                label_cell.text = clean_string(str(label))
                label_cell.paragraphs[0].runs[0].font.bold = True
                
                value_cell = basic_table.cell(i, 1)
                value_cell.text = clean_string(str(value))
            
            # 添加检查结果
            section_number = 2
            for check_name, result in self.results.items():
                doc.add_heading(f'🔍 {section_number}、{check_name}', level=1)
                section_number += 1
                
                columns = result.get('columns', [])
                data = result.get('data', [])
                
                if columns and data:
                    # 特殊处理SHOW OPEN INFO完整输出
                    if check_name == "SHOW OPEN INFO完整输出":
                        self._format_show_open_info(doc, data)
                    # 对于监视器巡检，也做特殊处理
                    elif check_name == "监视器巡检":
                        self._format_monitor_info(doc, data)
                    else:
                        # 创建标准表格
                        table = doc.add_table(rows=len(data) + 1, cols=len(columns))
                        table.style = 'Light Grid Accent 1'
                        
                        # 添加表头
                        for col_idx, column_name in enumerate(columns):
                            header_cell = table.cell(0, col_idx)
                            header_cell.text = clean_string(str(column_name))
                            header_cell.paragraphs[0].runs[0].font.bold = True
                        
                        # 添加数据行
                        for row_idx, row_data in enumerate(data):
                            for col_idx, cell_value in enumerate(row_data):
                                # 确保列索引不越界
                                if col_idx < len(columns):
                                    cell = table.cell(row_idx + 1, col_idx)
                                    cell.text = clean_string(str(cell_value)) if cell_value is not None else ""
                
                doc.add_paragraph()
            
            # 生成输出路径
            if not output_path:
                base_path = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(os.path.abspath(__file__))
                reports_dir = os.path.join(base_path, 'dm_reports')
                if not os.path.exists(reports_dir):
                    os.makedirs(reports_dir, exist_ok=True)
                timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                db_name = self.db_info.get('name', 'UnknownDB').replace(' ', '_')
                output_path = os.path.join(reports_dir, f"DM_健康检查报告_{db_name}_{timestamp}.docx")
            
            doc.save(output_path)
            ConsolePrinter.print_success(f"Word报告生成成功: {output_path}")
            return output_path
            
        except Exception as e:
            ConsolePrinter.print_error(f"生成Word报告失败: {e}")
            import traceback
            traceback.print_exc()
            return None
    
    def generate_excel_report(self, output_path=None):
        """生成Excel报告"""
        if not HAS_EXCEL:
            ConsolePrinter.print_error("未安装openpyxl，无法生成Excel报告")
            return None
        
        try:
            wb = Workbook()
            
            # 删除默认工作表
            wb.remove(wb.active)
            
            # 概览工作表
            overview_ws = wb.create_sheet("📊 检查概览", 0)
            overview_headers = ['检查项', '状态', '记录数']
            for col, header in enumerate(overview_headers, 1):
                overview_ws.cell(row=1, column=col, value=clean_string(header))
                overview_ws.cell(row=1, column=col).font = Font(bold=True)
            
            row_idx = 2
            for check_name, result in self.results.items():
                record_count = len(result.get('data', []))
                status = "✅ 成功" if record_count > 0 else "⚠️ 无数据"
                overview_ws.cell(row=row_idx, column=1, value=clean_string(check_name))
                overview_ws.cell(row=row_idx, column=2, value=clean_string(status))
                overview_ws.cell(row=row_idx, column=3, value=record_count)
                row_idx += 1
            
            # 基本信息工作表 - 添加运维单位和运维人员
            info_ws = wb.create_sheet("📋 基本信息", 1)
            basic_info = [
                ('检查对象', self.db_info.get('name', '未知')),
                ('数据库地址', self.db_info.get('host', '未知')),
                ('SSH端口', str(self.db_info.get('ssh_port', 22))),
                ('检查时间', datetime.now().strftime('%Y-%m-%d %H:%M:%S')),
                ('SSH用户', self.db_info.get('ssh_user', '未知')),
                ('监视器配置', self.db_info.get('monitor_ini', '未知')),
                ('运维单位', self.db_info.get('operation_unit', '中国移动')),
                ('运维人员', self.db_info.get('operator', '陈松坡')),
                ('描述信息', self.db_info.get('description', '无'))
            ]
            
            for i, (label, value) in enumerate(basic_info, 1):
                info_ws.cell(row=i, column=1, value=clean_string(label))
                info_ws.cell(row=i, column=2, value=clean_string(value))
                info_ws.cell(row=i, column=1).font = Font(bold=True)
            
            # 添加检查结果工作表
            for check_name, result in self.results.items():
                sheet_name = check_name[:31]  # Excel工作表名最大31字符
                ws = wb.create_sheet(sheet_name)
                
                columns = result.get('columns', [])
                data = result.get('data', [])
                
                if columns and data:
                    # 添加表头
                    for col_idx, column_name in enumerate(columns, 1):
                        ws.cell(row=1, column=col_idx, value=clean_string(str(column_name)))
                        ws.cell(row=1, column=col_idx).font = Font(bold=True)
                    
                    # 添加数据
                    for row_idx, row_data in enumerate(data, 2):
                        for col_idx, cell_value in enumerate(row_data):
                            # 确保列索引不越界
                            if col_idx < len(columns):
                                ws.cell(row=row_idx, column=col_idx + 1, value=clean_string(str(cell_value)) if cell_value is not None else "")
                    
                    # 对于监视器巡检和SHOW OPEN INFO，调整列宽和格式
                    if check_name == "SHOW OPEN INFO完整输出":
                        ws.column_dimensions['A'].width = 5  # 行号列更窄
                        ws.column_dimensions['B'].width = 120  # 内容列保持宽度
                        # 设置等宽字体
                        for row in range(2, ws.max_row + 1):
                            ws.cell(row=row, column=2).font = Font(name='Courier New', size=9)
                    elif check_name == "监视器巡检":
                        ws.column_dimensions['A'].width = 25
                        ws.column_dimensions['B'].width = 60
            
            # 生成输出路径
            if not output_path:
                base_path = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(os.path.abspath(__file__))
                reports_dir = os.path.join(base_path, 'dm_reports')
                if not os.path.exists(reports_dir):
                    os.makedirs(reports_dir, exist_ok=True)
                timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                db_name = self.db_info.get('name', 'UnknownDB').replace(' ', '_')
                output_path = os.path.join(reports_dir, f"DM_健康检查报告_{db_name}_{timestamp}.xlsx")
            
            wb.save(output_path)
            ConsolePrinter.print_success(f"Excel报告生成成功: {output_path}")
            return output_path
            
        except Exception as e:
            ConsolePrinter.print_error(f"生成Excel报告失败: {e}")
            import traceback
            traceback.print_exc()
            return None

# 交互式输入达梦数据库信息 - 保持不变
def input_dm_db_info(encryptor):
    """交互式输入达梦数据库连接信息"""
    print("\n🎯 请输入达梦数据库连接信息")
    
    host = input("📍 主机地址: ").strip()
    if not host:
        ConsolePrinter.print_error("主机地址不能为空")
        return None
    
    ssh_port_input = input("🔌 SSH端口 [22]: ").strip()
    ssh_port = int(ssh_port_input) if ssh_port_input and ssh_port_input.isdigit() else 22
    
    ssh_user = input("👤 SSH用户名 [root]: ").strip() or "root"
    
    import getpass
    ssh_password = getpass.getpass("🔑 SSH密码: ").strip()
    
    db_name = input("🏷️ 数据库标识名称 [DM_Server]: ").strip() or "DM_Server"
    
    monitor_ini = input("📁 监视器配置文件路径 [/dm/dbms/bin/monitor.ini]: ").strip() or "/dm/dbms/bin/monitor.ini"
    
    # 添加运维单位和运维人员输入
    operation_unit = input("🏢 运维单位 [中国移动]: ").strip() or "中国移动"
    operator = input("👨‍💼 运维人员 [陈松坡]: ").strip() or "陈松坡"
    
    description = input("📝 描述信息 [可选]: ").strip() or ""
    
    # 创建数据库信息
    db_info = {
        'name': db_name,
        'host': host,
        'ssh_port': ssh_port,
        'ssh_user': ssh_user,
        'ssh_password': ssh_password,
        'monitor_ini': monitor_ini,
        'operation_unit': operation_unit,
        'operator': operator,
        'description': description
    }
    
    # 测试SSH连接
    print("   🔌 验证SSH连接...", end="", flush=True)
    ssh_info = {
        'host': host,
        'ssh_port': ssh_port,
        'ssh_user': ssh_user,
        'ssh_password': ssh_password
    }
    
    ssh_executor = SSHExecutor(ssh_info, encryptor)
    test_result = ssh_executor.execute_command("echo 'SSH连接测试成功'", timeout=10)
    
    if test_result and "SSH连接测试成功" in test_result:
        print(" ✅")
        return db_info
    else:
        print(" ❌")
        ConsolePrinter.print_error("SSH连接验证失败")
        retry = input("🔄 是否重新输入? (y/n) [n]: ").strip().lower()
        if retry == 'y':
            return input_dm_db_info(encryptor)
        return None

# 批量巡检管理器 - 达梦数据库版本 - 简化输出
class DMBatchInspectionManager:
    def __init__(self, license_manager, encryptor):
        self.template_dir = self.get_template_dir()
        self.results = {}
        self.license_manager = license_manager
        self.encryptor = encryptor
    
    def get_template_dir(self):
        """获取模板目录"""
        if getattr(sys, 'frozen', False):
            base_path = os.path.dirname(sys.executable)
        else:
            base_path = os.path.dirname(os.path.abspath(__file__))
        
        template_dir = os.path.join(base_path, 'dm_inspection_templates')
        os.makedirs(template_dir, exist_ok=True)
        return template_dir
    
    def generate_excel_template(self, template_name=None):
        """生成达梦数据库Excel批量巡检模板"""
        if not HAS_EXCEL:
            ConsolePrinter.print_error("未安装openpyxl，无法生成Excel模板")
            return None
        
        if not template_name:
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            template_name = f"dm_batch_template_{timestamp}.xlsx"
        
        template_path = os.path.join(self.template_dir, template_name)
        
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "数据库列表"
            
            # 设置表头 - 添加存储目录、日志目录、备份目录字段
            headers = [
                "名称", "主机IP", "SSH端口", "SSH用户名", "SSH密码", 
                "监视器配置文件", "运维单位", "运维人员", "描述", "启用检查", "优先级",
                "存储目录", "日志目录", "备份目录"  # 新增三列
            ]
            
            for col, header in enumerate(headers, 1):
                ws.cell(1, col, header)
                ws.cell(1, col).font = Font(bold=True, color="FFFFFF")
                ws.cell(1, col).fill = PatternFill(start_color="2E5A62", end_color="2E5A62", fill_type="solid")
                ws.cell(1, col).alignment = Alignment(horizontal="center")
            
            # 添加示例数据 - 更新列数
            sample_data = [
                ["生产DM主库", "192.168.1.100", 22, "root", "password123", 
                 "/dm/dbms/bin/monitor.ini", "中国移动", "陈松坡", "生产环境达梦主数据库", "是", 1,
                 "/dm/data", "/dm/dbms/log", "/dm/bak"],  # 新增三列
                ["生产DM备库", "192.168.1.101", 22, "root", "password123", 
                 "/dm/dbms/bin/monitor.ini", "中国移动", "陈松坡", "生产环境达梦备数据库", "是", 2,
                 "/dm/data", "/dm/dbms/log", "/dm/bak"],
                ["测试DM数据库", "192.168.1.200", 22, "test", "test123", 
                 "/dm/dbms/bin/monitor.ini", "中国移动", "陈松坡", "测试环境达梦数据库", "是", 3,
                 "/dm/data", "/dm/dbms/log", "/dm/bak"]
            ]
            
            for row, data in enumerate(sample_data, 2):
                for col, value in enumerate(data, 1):
                    ws.cell(row, col, value)
            
            # 添加说明工作表
            ws_desc = wb.create_sheet("使用说明")
            instructions = [
                ["达梦数据库批量巡检模板使用说明"],
                [""],
                ["📋 模板说明"],
                ["1. 请在'数据库列表'工作表中填写要检查的达梦数据库信息"],
                ["2. 必填字段：名称、主机IP、SSH用户名、SSH密码、监视器配置文件"],
                ["3. SSH端口默认22，如使用其他端口请修改"],
                ["4. '启用检查'列：填写'是'或'否'，控制是否检查该数据库"],
                ["5. '优先级'列：数字越小优先级越高，用于控制检查顺序"],
                ["6. '运维单位'和'运维人员'：用于报告中的基本信息显示"],
                ["7. '存储目录'：数据库数据目录，用于检查存储使用情况（如不填则自动检测常见目录）"],
                ["8. '日志目录'：数据库日志目录，用于检查异常日志（如不填则使用默认/dm/dbms/log）"],
                ["9. '备份目录'：数据库备份目录，用于检查备份文件（如不填则使用默认/dm/bak）"],
                [""],
                ["🔧 检查项目"],
                ["1. 存储使用情况（指定目录）"],
                ["2. 内存使用情况"],
                ["3. 主机运行时长"],
                ["4. CPU使用情况"],
                ["5. 数据库网络连接情况"],
                ["6. 监听端口状态"],
                ["7. 数据库进程状态"],
                ["8. 异常日志检查"],
                ["9. 备份信息检查"],
                ["10. 监视器巡检（show, tip, show open info）"],
                [""],
                ["⚠️ 注意事项"],
                ["1. 请确保SSH连通性和权限"],
                ["2. 监视器配置文件路径需要正确"],
                ["3. 支持并发检查多个数据库"],
                ["4. 可生成Word和Excel格式报告"]
            ]
            
            for row, instruction in enumerate(instructions, 1):
                ws_desc.cell(row, 1, instruction[0])
                if row == 1:
                    ws_desc.cell(row, 1).font = Font(bold=True, size=14)
            
            # 设置列宽
            for col in range(1, 15):  # 增加到15列
                ws.column_dimensions[get_column_letter(col)].width = 15
            
            ws_desc.column_dimensions['A'].width = 80
            
            # 保存模板
            wb.save(template_path)
            
            ConsolePrinter.print_success(f"Excel批量巡检模板已生成: {template_path}")
            
            # 自动加密模板中的密码
            if self.encrypt_excel_passwords(template_path):
                ConsolePrinter.print_success("模板密码加密完成")
            else:
                ConsolePrinter.print_warning("模板密码加密失败")
            
            return template_path
            
        except Exception as e:
            ConsolePrinter.print_error(f"生成Excel模板失败: {e}")
            return None
    
    def encrypt_excel_passwords(self, template_path):
        """加密Excel模板中的密码字段"""
        if not HAS_EXCEL:
            return False
        
        try:
            wb = openpyxl.load_workbook(template_path)
            ws = wb["数据库列表"]
            
            headers = []
            # 读取表头
            for col in range(1, 15):  # 最多15列
                header = ws.cell(1, col).value
                if header:
                    headers.append(header)
                else:
                    break
            
            # 查找SSH密码列索引
            ssh_password_col = None
            
            for col, header in enumerate(headers, 1):
                if header == "SSH密码":
                    ssh_password_col = col
                    break
            
            # 加密密码字段
            encrypted_count = 0
            for row in range(2, ws.max_row + 1):
                # 加密SSH密码 - 只对非加密格式的密码进行加密
                if ssh_password_col:
                    password_cell = ws.cell(row, ssh_password_col)
                    password_value = str(password_cell.value) if password_cell.value is not None else ""
                    
                    # 如果密码不为空且不是加密格式，则加密
                    if password_value and password_value.strip():
                        if not self._is_encrypted_format(password_value):
                            encrypted = self.encryptor.encrypt_password(password_value)
                            password_cell.value = encrypted
                            encrypted_count += 1
            
            # 保存加密后的模板
            wb.save(template_path)
            
            if encrypted_count > 0:
                ConsolePrinter.print_success(f"已加密 {encrypted_count} 个密码字段")
            
            return True
            
        except Exception as e:
            ConsolePrinter.print_error(f"加密Excel密码失败: {e}")
            return False
    
    def _is_encrypted_format(self, password):
        """判断密码是否是加密格式"""
        password_str = str(password)
        # 检查是否是base64格式（加密后的特征）
        try:
            if len(password_str) > 50 and re.match(r'^[A-Za-z0-9-_]*={0,2}$', password_str):
                return True
            return False
        except:
            return False
    
    def load_excel_template(self, template_path):
        """加载Excel批量巡检模板"""
        if not HAS_EXCEL:
            ConsolePrinter.print_error("未安装openpyxl，无法加载Excel模板")
            return None
        
        try:
            wb = openpyxl.load_workbook(template_path)
            ws = wb["数据库列表"]
            
            databases = []
            headers = []
            
            # 读取表头
            for col in range(1, 15):  # 假设最多15列
                header = ws.cell(1, col).value
                if header:
                    headers.append(header)
                else:
                    break
            
            # 读取数据行
            for row in range(2, ws.max_row + 1):
                # 检查是否启用
                enabled_cell = ws.cell(row, 10).value if len(headers) >= 10 else "是"  # 启用检查在第10列
                enabled_value = str(enabled_cell).strip().lower() if enabled_cell is not None else "是"
                if enabled_value in ["否", "no", "false", "0"]:
                    continue
                
                db_info = {}
                for col, header in enumerate(headers, 1):
                    value = ws.cell(row, col).value
                    if value is not None:
                        if header == "名称":
                            db_info["name"] = str(value)
                        elif header == "主机IP":
                            db_info["host"] = str(value)
                        elif header == "SSH端口":
                            try:
                                db_info["ssh_port"] = int(value) if value else 22
                            except (ValueError, TypeError):
                                db_info["ssh_port"] = 22
                        elif header == "SSH用户名":
                            db_info["ssh_user"] = str(value)
                        elif header == "SSH密码":
                            db_info["ssh_password"] = str(value)
                        elif header == "监视器配置文件":
                            db_info["monitor_ini"] = str(value)
                        elif header == "运维单位":
                            db_info["operation_unit"] = str(value) if value else "中国移动"
                        elif header == "运维人员":
                            db_info["operator"] = str(value) if value else "陈松坡"
                        elif header == "描述":
                            db_info["description"] = str(value)
                        elif header == "启用检查":
                            db_info["enabled"] = str(value).strip().lower() in ["是", "yes", "true", "1"]
                        elif header == "优先级":
                            try:
                                db_info["priority"] = int(value) if value else 999
                            except (ValueError, TypeError):
                                db_info["priority"] = 999
                        # 新增三个目录字段
                        elif header == "存储目录":
                            db_info["storage_path"] = str(value) if value else None
                        elif header == "日志目录":
                            db_info["log_path"] = str(value) if value else None
                        elif header == "备份目录":
                            db_info["backup_path"] = str(value) if value else None
            
                # 验证必要字段
                required_fields = ["name", "host", "ssh_user", "ssh_password", "monitor_ini"]
                if all(field in db_info for field in required_fields):
                    databases.append(db_info)
            
            if not databases:
                ConsolePrinter.print_error("模板中未找到有效的数据库配置")
                return None
            
            template_info = {
                "template_name": f"Excel模板: {os.path.basename(template_path)}",
                "description": "从Excel文件加载的达梦数据库列表",
                "loaded_time": datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                "databases": databases
            }
            
            ConsolePrinter.print_success(f"Excel模板加载成功: {template_path}")
            ConsolePrinter.print_info(f"数据库数量: {len(databases)}")
            
            return template_info
            
        except Exception as e:
            ConsolePrinter.print_error(f"加载Excel模板失败: {e}")
            return None

    def generate_summary_report(self, template_info, success_count, failed_count, 
                              report_paths, failed_databases, report_dir):
        """生成批量巡检汇总报告 - 支持三种格式"""
        summary_reports = []
        
        # 1. 生成TXT格式汇总报告
        txt_report = self._generate_txt_summary(template_info, success_count, failed_count, 
                                               report_paths, failed_databases, report_dir)
        if txt_report:
            summary_reports.append(("TXT", txt_report))
        
        # 2. 生成Word格式汇总报告
        if HAS_DOCX:
            word_report = self._generate_word_summary(template_info, success_count, failed_count, 
                                                     report_paths, failed_databases, report_dir)
            if word_report:
                summary_reports.append(("Word", word_report))
        
        # 3. 生成Excel格式汇总报告
        if HAS_EXCEL:
            excel_report = self._generate_excel_summary(template_info, success_count, failed_count, 
                                                       report_paths, failed_databases, report_dir)
            if excel_report:
                summary_reports.append(("Excel", excel_report))
        
        return summary_reports
    
    def _generate_txt_summary(self, template_info, success_count, failed_count, 
                             report_paths, failed_databases, report_dir):
        """生成TXT格式汇总报告"""
        try:
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            summary_path = os.path.join(report_dir, f"批量巡检汇总报告_{timestamp}.txt")
            
            with open(summary_path, 'w', encoding='utf-8') as f:
                f.write("=" * 60 + "\n")
                f.write("达梦数据库批量巡检汇总报告\n")
                f.write("=" * 60 + "\n\n")
                
                f.write(f"📋 巡检模板: {template_info['template_name']}\n")
                f.write(f"📅 巡检时间: {template_info['loaded_time']}\n")
                f.write(f"📊 巡检描述: {template_info['description']}\n")
                f.write(f"🏷️  数据库总数: {len(template_info['databases'])}\n\n")
                
                f.write("📈 巡检结果统计:\n")
                f.write(f"   ✅ 成功: {success_count} 个数据库\n")
                f.write(f"   ❌ 失败: {failed_count} 个数据库\n")
                f.write(f"   📊 成功率: {success_count/len(template_info['databases'])*100:.1f}%\n\n")
                
                if report_paths:
                    f.write("📄 生成的报告列表:\n")
                    for report in report_paths:
                        f.write(f"   📍 {report['database']}: {report['path']}\n")
                    f.write("\n")
                
                if failed_databases:
                    f.write("⚠️  失败的数据库:\n")
                    for db_name in failed_databases:
                        f.write(f"   ❌ {db_name}\n")
                    f.write("\n")
                
                f.write("🔍 详细数据库列表:\n")
                for i, db in enumerate(template_info['databases'], 1):
                    status = "✅ 成功" if db['name'] not in failed_databases else "❌ 失败"
                    f.write(f"   {i}. {db['name']} ({db['host']}) - {status}\n")
            
            ConsolePrinter.print_success(f"TXT汇总报告已生成: {summary_path}")
            return summary_path
            
        except Exception as e:
            ConsolePrinter.print_error(f"生成TXT汇总报告失败: {e}")
            return None
    
    def _generate_word_summary(self, template_info, success_count, failed_count, 
                              report_paths, failed_databases, report_dir):
        """生成Word格式汇总报告"""
        try:
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            summary_path = os.path.join(report_dir, f"批量巡检汇总报告_{timestamp}.docx")
            
            doc = docx.Document()
            
            # 设置文档属性
            doc.core_properties.title = "达梦数据库批量巡检汇总报告"
            doc.core_properties.author = "数据库管理员"
            doc.core_properties.subject = "达梦数据库批量巡检"
            
            # 添加标题
            title = doc.add_heading('', 0)
            title_run = title.add_run("达梦数据库批量巡检汇总报告")
            title_run.font.name = '宋体'
            title_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            title_run.font.size = Pt(22)
            title_run.font.bold = True
            title_run.font.color.rgb = docx.shared.RGBColor(0, 0, 128)
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # 基本信息
            doc.add_heading('📋 基本信息', level=1)
            basic_info = [
                ('巡检模板', template_info['template_name']),
                ('巡检时间', template_info['loaded_time']),
                ('巡检描述', template_info['description']),
                ('数据库总数', str(len(template_info['databases'])))
            ]
            
            basic_table = doc.add_table(rows=len(basic_info), cols=2)
            basic_table.style = 'Light Grid Accent 1'
            
            for i, (label, value) in enumerate(basic_info):
                label_cell = basic_table.cell(i, 0)
                label_cell.text = clean_string(str(label))
                label_cell.paragraphs[0].runs[0].font.bold = True
                
                value_cell = basic_table.cell(i, 1)
                value_cell.text = clean_string(str(value))
            
            # 巡检结果统计
            doc.add_heading('📈 巡检结果统计', level=1)
            stats_info = [
                ('成功数据库', str(success_count)),
                ('失败数据库', str(failed_count)),
                ('成功率', f"{success_count/len(template_info['databases'])*100:.1f}%")
            ]
            
            stats_table = doc.add_table(rows=len(stats_info), cols=2)
            stats_table.style = 'Light Grid Accent 1'
            
            for i, (label, value) in enumerate(stats_info):
                label_cell = stats_table.cell(i, 0)
                label_cell.text = clean_string(str(label))
                label_cell.paragraphs[0].runs[0].font.bold = True
                
                value_cell = stats_table.cell(i, 1)
                value_cell.text = clean_string(str(value))
            
            # 数据库详情
            doc.add_heading('🔍 数据库检查详情', level=1)
            detail_table = doc.add_table(rows=len(template_info['databases']) + 1, cols=3)
            detail_table.style = 'Light Grid Accent 1'
            
            # 表头
            headers = ['序号', '数据库名称', '状态']
            for col_idx, header in enumerate(headers):
                header_cell = detail_table.cell(0, col_idx)
                header_cell.text = clean_string(header)
                header_cell.paragraphs[0].runs[0].font.bold = True
            
            # 数据行
            for i, db in enumerate(template_info['databases'], 1):
                status = "✅ 成功" if db['name'] not in failed_databases else "❌ 失败"
                detail_table.cell(i, 0).text = clean_string(str(i))
                detail_table.cell(i, 1).text = clean_string(f"{db['name']} ({db['host']})")
                detail_table.cell(i, 2).text = clean_string(status)
            
            doc.save(summary_path)
            ConsolePrinter.print_success(f"Word汇总报告已生成: {summary_path}")
            return summary_path
            
        except Exception as e:
            ConsolePrinter.print_error(f"生成Word汇总报告失败: {e}")
            return None
    
    def _generate_excel_summary(self, template_info, success_count, failed_count, 
                               report_paths, failed_databases, report_dir):
        """生成Excel格式汇总报告"""
        try:
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            summary_path = os.path.join(report_dir, f"批量巡检汇总报告_{timestamp}.xlsx")
            
            wb = Workbook()
            
            # 删除默认工作表
            wb.remove(wb.active)
            
            # 概览工作表
            overview_ws = wb.create_sheet("📊 巡检概览", 0)
            overview_data = [
                ['巡检模板', template_info['template_name']],
                ['巡检时间', template_info['loaded_time']],
                ['巡检描述', template_info['description']],
                ['数据库总数', len(template_info['databases'])],
                ['成功数据库', success_count],
                ['失败数据库', failed_count],
                ['成功率', f"{success_count/len(template_info['databases'])*100:.1f}%"]
            ]
            
            for i, (label, value) in enumerate(overview_data, 1):
                overview_ws.cell(i, 1, clean_string(label))
                overview_ws.cell(i, 2, clean_string(value))
                overview_ws.cell(i, 1).font = Font(bold=True)
            
            # 数据库详情工作表
            detail_ws = wb.create_sheet("🔍 数据库详情", 1)
            headers = ['序号', '数据库名称', '主机地址', '状态']
            
            for col, header in enumerate(headers, 1):
                detail_ws.cell(1, col, clean_string(header))
                detail_ws.cell(1, col).font = Font(bold=True)
            
            for i, db in enumerate(template_info['databases'], 2):
                status = "✅ 成功" if db['name'] not in failed_databases else "❌ 失败"
                detail_ws.cell(i, 1, i-1)
                detail_ws.cell(i, 2, clean_string(db['name']))
                detail_ws.cell(i, 3, clean_string(db['host']))
                detail_ws.cell(i, 4, clean_string(status))
            
            # 失败数据库工作表（如果有）
            if failed_databases:
                failed_ws = wb.create_sheet("⚠️ 失败数据库", 2)
                failed_ws.cell(1, 1, "失败数据库列表")
                failed_ws.cell(1, 1).font = Font(bold=True)
                
                for i, db_name in enumerate(failed_databases, 2):
                    failed_ws.cell(i, 1, clean_string(db_name))
            
            wb.save(summary_path)
            ConsolePrinter.print_success(f"Excel汇总报告已生成: {summary_path}")
            return summary_path
            
        except Exception as e:
            ConsolePrinter.print_error(f"生成Excel汇总报告失败: {e}")
            return None

# 批量巡检菜单 - 达梦数据库版本 - 简化输出
def dm_batch_inspection_menu(license_manager, encryptor):
    """达梦数据库批量巡检菜单"""
    manager = DMBatchInspectionManager(license_manager, encryptor)
    
    while True:
        ConsolePrinter.print_title("达梦数据库批量巡检管理")
        print("1. 🆕 生成Excel批量巡检模板")
        print("2. 📋 查看可用模板")
        print("3. 🔐 加密现有模板密码")
        print("4. 🚀 执行批量巡检")
        print("5. 📄 查看许可证信息")
        print("6. ↩️  返回主菜单")
        
        choice = input("\n请选择操作 [1-6]: ").strip()
        
        if choice == "1":
            template_name = input("📝 输入Excel模板文件名 [回车使用默认名称]: ").strip()
            template_path = manager.generate_excel_template(template_name if template_name else None)
            if template_path:
                ConsolePrinter.print_success("模板已生成")
            
        elif choice == "2":
            # 列出模板
            excel_templates = []
            for file in os.listdir(manager.template_dir):
                if file.endswith('.xlsx'):
                    excel_templates.append(file)
            
            if excel_templates:
                ConsolePrinter.print_info("可用模板列表:")
                for i, template in enumerate(excel_templates, 1):
                    print(f"  {i}. {template}")
            else:
                ConsolePrinter.print_warning("未找到任何模板文件")
                
        elif choice == "3":
            # 加密现有模板密码
            excel_templates = []
            for file in os.listdir(manager.template_dir):
                if file.endswith('.xlsx'):
                    excel_templates.append(file)
            
            if not excel_templates:
                ConsolePrinter.print_warning("未找到任何模板文件")
                continue
                
            ConsolePrinter.print_info("可用模板:")
            for i, template in enumerate(excel_templates, 1):
                print(f"  {i}. {template}")
            
            template_choice = input("🔐 选择要加密的模板文件 (输入序号): ").strip()
            try:
                template_index = int(template_choice) - 1
                if 0 <= template_index < len(excel_templates):
                    template_path = os.path.join(manager.template_dir, excel_templates[template_index])
                else:
                    ConsolePrinter.print_error("无效的序号")
                    continue
            except ValueError:
                ConsolePrinter.print_error("请输入有效数字")
                continue
            
            if manager.encrypt_excel_passwords(template_path):
                ConsolePrinter.print_success("模板密码加密完成")
            else:
                ConsolePrinter.print_error("模板密码加密失败")
                
        elif choice == "4":
            # 检查许可证
            if not license_manager.check_license():
                ConsolePrinter.print_error("许可证验证失败，无法执行批量巡检")
                continue
                
            # 列出模板
            excel_templates = []
            for file in os.listdir(manager.template_dir):
                if file.endswith('.xlsx'):
                    excel_templates.append(file)
            
            if not excel_templates:
                ConsolePrinter.print_error("未找到任何模板文件，请先生成模板")
                continue
                
            ConsolePrinter.print_info("可用模板:")
            for i, template in enumerate(excel_templates, 1):
                print(f"  {i}. {template}")
            
            template_choice = input("📁 选择模板文件 (输入序号): ").strip()
            try:
                template_index = int(template_choice) - 1
                if 0 <= template_index < len(excel_templates):
                    template_path = os.path.join(manager.template_dir, excel_templates[template_index])
                else:
                    ConsolePrinter.print_error("无效的序号")
                    continue
            except ValueError:
                ConsolePrinter.print_error("请输入有效数字")
                continue
            
            # 加载模板并执行检查
            template = manager.load_excel_template(template_path)
            if not template:
                continue
            
            databases = template.get('databases', [])
            if not databases:
                ConsolePrinter.print_error("模板中未找到有效的数据库配置")
                continue
            
            # 按优先级排序
            databases.sort(key=lambda x: x.get('priority', 999))
            
            output_format = input("📊 输出格式 (1=Word, 2=Excel, 3=两者) [3]: ").strip()
            if output_format == "1":
                output_format = "word"
            elif output_format == "2":
                output_format = "excel"
            else:
                output_format = "both"
            
            max_workers_input = input("⚡ 并发数量 [2]: ").strip()
            max_workers = int(max_workers_input) if max_workers_input and max_workers_input.isdigit() else 2
            
            ConsolePrinter.print_title(f"开始批量巡检 - 共{len(databases)}个数据库")
            
            success_count = 0
            failed_count = 0
            report_paths = []
            failed_databases = []
            
            # 获取报告目录
            if getattr(sys, 'frozen', False):
                base_path = os.path.dirname(sys.executable)
            else:
                base_path = os.path.dirname(os.path.abspath(__file__))
            
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            report_dir = os.path.join(base_path, 'dm_batch_reports', f"巡检报告_{timestamp}")
            os.makedirs(report_dir, exist_ok=True)
            
            # 使用线程池执行，减少并发数
            with ThreadPoolExecutor(max_workers=max_workers) as executor:
                future_to_db = {
                    executor.submit(inspect_single_dm_database, db, output_format, encryptor, report_dir): db 
                    for db in databases
                }
                
                total = len(future_to_db)
                completed = 0
                
                print(f"🔄 开始批量检查 {total} 个数据库...")
                
                for future in as_completed(future_to_db):
                    db = future_to_db[future]
                    completed += 1
                    
                    try:
                        result = future.result(timeout=300)  # 增加超时时间到300秒
                        if result:
                            success_count += 1
                            report_paths.append({
                                'database': db['name'],
                                'path': result,
                                'status': '成功'
                            })
                        else:
                            failed_count += 1
                            failed_databases.append(db['name'])
                    except Exception as e:
                        failed_count += 1
                        failed_databases.append(db['name'])
                    
                    # 简化进度显示
                    progress = (completed / total) * 100
                    print(f"\r进度: {completed}/{total} | 成功: {success_count} | 失败: {failed_count} | {progress:.1f}%", end="", flush=True)
                
                print()  # 换行
            
            # 生成汇总报告
            summary_reports = manager.generate_summary_report(
                template, success_count, failed_count, report_paths, failed_databases, report_dir
            )
            
            ConsolePrinter.print_title("批量巡检完成")
            ConsolePrinter.print_success(f"成功: {success_count} 个数据库")
            if failed_count > 0:
                ConsolePrinter.print_error(f"失败: {failed_count} 个数据库")
            
            if failed_databases:
                ConsolePrinter.print_warning("失败的数据库:")
                for db_name in failed_databases:
                    print(f"  - {db_name}")
            
            if summary_reports:
                ConsolePrinter.print_success("汇总报告已生成:")
                for format_name, report_path in summary_reports:
                    ConsolePrinter.print_success(f"  {format_name}格式: {report_path}")
                    
        elif choice == "5":
            license_manager.show_license_info()
                
        elif choice == "6":
            break
            
        else:
            ConsolePrinter.print_error("无效选择")

def inspect_single_dm_database(db_info, output_format, encryptor, report_dir=None):
    """检查单个达梦数据库 - 简化输出版本"""
    db_name = db_info.get('name', '未知')
    host = db_info.get('host', '未知')
    
    logger = logging.getLogger(f"BatchCheck.{db_name}")
    
    try:
        logger.info(f"开始检查数据库: {db_name} ({host})")
        
        # 创建检查器并执行检查
        checker = DMMonitorChecker(db_info, encryptor)
        results = checker.run_all_checks()
        
        # 检查是否有有效数据
        valid_results = 0
        for check_name, result in results.items():
            if result and result.get('data') and len(result['data']) > 0:
                # 检查数据是否包含有效内容
                has_valid_data = False
                for row in result['data']:
                    if any(cell and str(cell).strip() and 
                           "错误" not in str(cell) and 
                           "失败" not in str(cell) and 
                           "未找到" not in str(cell) and
                           "无数据" not in str(cell) for cell in row):
                        has_valid_data = True
                        break
                if has_valid_data:
                    valid_results += 1
        
        logger.info(f"数据库 {db_name} 检查完成: {valid_results} 项有效")
        
        if valid_results == 0:
            logger.error(f"数据库 {db_name} 所有检查项均无有效数据")
            # 仍然生成报告，但标记为失败
            for check_name in results.keys():
                results[check_name] = {
                    "columns": ["错误"],
                    "data": [["检查无有效数据，可能原因：SSH连接失败、权限不足、数据库未运行或配置错误"]]
                }
        
        # 生成报告
        generator = DMReportGenerator(db_info, results, encryptor)
        report_paths = []
        
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        db_name_safe = re.sub(r'[^\w\-_.]', '_', db_name)
        
        # 获取报告目录
        if not report_dir:
            if getattr(sys, 'frozen', False):
                base_path = os.path.dirname(sys.executable)
            else:
                base_path = os.path.dirname(os.path.abspath(__file__))
            
            report_dir = os.path.join(base_path, 'dm_batch_reports', f"巡检报告_{timestamp}")
            os.makedirs(report_dir, exist_ok=True)
        
        # 生成Word报告
        if output_format in ["word", "both"] and HAS_DOCX:
            try:
                word_path = os.path.join(report_dir, f"DM_检查_{db_name_safe}_{timestamp}.docx")
                actual_word_path = generator.generate_word_report(word_path)
                if actual_word_path and os.path.exists(actual_word_path):
                    report_paths.append(actual_word_path)
                    logger.info(f"Word报告生成成功: {actual_word_path}")
                else:
                    logger.error(f"Word报告生成失败: {db_name}")
            except Exception as e:
                logger.error(f"生成Word报告异常: {db_name} - {e}", exc_info=True)
        
        # 生成Excel报告
        if output_format in ["excel", "both"] and HAS_EXCEL:
            try:
                excel_path = os.path.join(report_dir, f"DM_检查_{db_name_safe}_{timestamp}.xlsx")
                actual_excel_path = generator.generate_excel_report(excel_path)
                if actual_excel_path and os.path.exists(actual_excel_path):
                    report_paths.append(actual_excel_path)
                    logger.info(f"Excel报告生成成功: {actual_excel_path}")
                else:
                    logger.error(f"Excel报告生成失败: {db_name}")
            except Exception as e:
                logger.error(f"生成Excel报告异常: {db_name} - {e}", exc_info=True)
        
        # 返回报告路径
        if report_paths:
            # 优先返回Word报告
            for report_path in report_paths:
                if report_path and report_path.endswith('.docx'):
                    return report_path
            # 其次返回Excel报告
            for report_path in report_paths:
                if report_path and report_path.endswith('.xlsx'):
                    return report_path
            # 返回第一个有效报告
            return report_paths[0]
        else:
            logger.error(f"数据库 {db_name} 未生成任何报告")
            return None
        
    except Exception as e:
        error_msg = f"检查数据库 {db_name} 时发生异常: {e}"
        logger.error(error_msg, exc_info=True)
        return None

# 主程序 - 简化输出
def main():
    """主程序"""
    # 初始化日志
    logger.info("达梦数据库健康检查工具启动")
    
    try:
        # 初始化许可证管理器
        license_manager = LicenseManager()
        if not license_manager.init_license():
            ConsolePrinter.print_error("许可证初始化失败，程序无法继续运行")
            sys.exit(1)
        
        # 初始化密码加密器
        encryptor = PasswordEncryptor()
        
        ConsolePrinter.print_title("达梦数据库健康检查工具 v1.0")
        ConsolePrinter.print_info("功能: 达梦数据库监视器检查 + SSH远程主机检查")
        ConsolePrinter.print_info(f"日志文件: /tmp/dm_checker.log")
        
        while True:
            print("\n🏠 主菜单:")
            print("1. 🔍 单数据库检查")
            print("2. 📊 批量巡检")
            print("3. 📄 许可证信息")
            print("4. 🔐 安全说明")
            print("5. ❌ 退出程序")
            
            main_choice = input("\n请选择操作 [1-5]: ").strip()
            
            if main_choice == "1":
                # 检查许可证
                if not license_manager.check_license():
                    ConsolePrinter.print_error("许可证验证失败，无法执行检查")
                    continue
                    
                # 单数据库检查
                db_info = input_dm_db_info(encryptor)
                if not db_info:
                    ConsolePrinter.print_error("数据库连接信息获取失败")
                    continue
                
                # 执行检查
                checker = DMMonitorChecker(db_info, encryptor)
                results = checker.run_all_checks()
                
                # 生成报告
                print("\n📄 生成检查报告中...")
                
                report_type = input("📊 生成报告类型 (1=Word报告, 2=Excel报告, 3=两者都生成) [1]: ").strip()
                
                generator = DMReportGenerator(db_info, results, encryptor)
                report_paths = []
                
                if report_type in ["1", "3", ""]:
                    word_path = generator.generate_word_report()
                    if word_path:
                        report_paths.append(word_path)
                
                if report_type in ["2", "3"]:
                    excel_path = generator.generate_excel_report()
                    if excel_path:
                        report_paths.append(excel_path)
                
                # 结果汇总
                print("\n" + "="*50)
                print("✅ 检查完成")
                if report_paths:
                    print("📁 生成的报告路径：")
                    for path in report_paths:
                        print(f"  📄 {path}")
                    
                    # 询问是否打开报告
                    open_report = input("\n🔓 是否立即打开报告？(y/n) [n]: ").strip().lower()
                    if open_report == 'y':
                        for path in report_paths:
                            try:
                                if platform.system() == 'Windows':
                                    os.startfile(path)
                                elif platform.system() == 'Darwin':
                                    subprocess.run(['open', path])
                                else:
                                    subprocess.run(['xdg-open', path])
                                print(f"  ✅ 正在打开: {path}")
                            except Exception as e:
                                print(f"  ⚠️  打开报告失败: {e}")
                else:
                    print("❌ 未生成任何报告")
                
                input("\n⏎ 按回车键继续...")
                
            elif main_choice == "2":
                # 批量巡检
                dm_batch_inspection_menu(license_manager, encryptor)
                
            elif main_choice == "3":
                # 显示许可证信息
                license_manager.show_license_info()
                input("\n⏎ 按回车键继续...")
                
            elif main_choice == "4":
                # 显示安全说明
                ConsolePrinter.print_title("安全说明")
                print("🔐 密码安全特性:")
                print("  ✅ 所有密码在存储时自动加密")
                print("  ✅ 加密密钥基于机器特征生成")
                print("  ✅ 模板文件不可跨机器使用")
                print("  ✅ 报告中隐藏敏感密码信息")
                print("\n⚠️  安全注意事项:")
                print("  📍 请妥善保管模板文件")
                print("  📍 建议定期更换SSH密码")
                print("  📍 不要将模板分享给未授权人员")
                input("\n⏎ 按回车键继续...")
                
            elif main_choice == "5":
                ConsolePrinter.print_success("感谢使用，再见！")
                break
                
            else:
                ConsolePrinter.print_error("无效选择")
        
    except KeyboardInterrupt:
        ConsolePrinter.print_error("\n程序被用户中断")
    except Exception as e:
        ConsolePrinter.print_error(f"\n程序运行异常：{str(e)}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    # 检查Python版本
    if sys.version_info < (3, 6):
        print("❌ 本程序需要Python 3.6及以上版本")
        sys.exit(1)
    
    # 检查必要库
    missing_libs = []
    try:
        from cryptography.fernet import Fernet
    except ImportError:
        missing_libs.append("cryptography")
    
    try:
        import paramiko
    except ImportError:
        missing_libs.append("paramiko")
    
    if missing_libs:
        ConsolePrinter.print_error(f"缺少必要的库: {', '.join(missing_libs)}")
        ConsolePrinter.print_info("请安装: pip install " + " ".join(missing_libs))
        sys.exit(1)
    
    # 启动主程序
    main()
