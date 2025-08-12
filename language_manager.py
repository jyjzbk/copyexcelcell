#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
语言管理器
处理多语言支持和语言切换功能
"""

import json
import os
import sys
from typing import Dict, Any, Optional
import logging

class LanguageManager:
    """语言管理器类"""
    
    def __init__(self, language_dir: str = "languages"):
        """
        初始化语言管理器
        
        Args:
            language_dir: 语言文件目录
        """
        self.language_dir = language_dir
        self.current_language = "zh_CN"  # 默认中文
        self.languages = {}
        self.load_languages()
        self.load_language_preference()
        
    def load_languages(self):
        """加载所有语言文件"""
        try:
            # 加载中文
            zh_file = os.path.join(self.language_dir, "zh_CN.json")
            if os.path.exists(zh_file):
                with open(zh_file, 'r', encoding='utf-8') as f:
                    self.languages["zh_CN"] = json.load(f)
            
            # 加载英文
            en_file = os.path.join(self.language_dir, "en_US.json")
            if os.path.exists(en_file):
                with open(en_file, 'r', encoding='utf-8') as f:
                    self.languages["en_US"] = json.load(f)
                    
        except Exception as e:
            logging.error(f"加载语言文件失败: {str(e)}")
            # 创建默认语言数据
            self.create_default_language_data()
    
    def create_default_language_data(self):
        """创建默认语言数据"""
        self.languages["zh_CN"] = {
            "app_title": "Excel数据批量复制工具",
            "error": "错误",
            "warning": "警告",
            "success": "成功"
        }
        self.languages["en_US"] = {
            "app_title": "Excel Data Batch Copy Tool",
            "error": "Error",
            "warning": "Warning", 
            "success": "Success"
        }
    
    def get_text(self, key: str, *args) -> str:
        """
        获取指定键的文本
        
        Args:
            key: 文本键
            *args: 格式化参数
            
        Returns:
            翻译后的文本
        """
        try:
            # 支持嵌套键，如 "messages.error"
            keys = key.split('.')
            text = self.languages.get(self.current_language, {})
            
            for k in keys:
                if isinstance(text, dict):
                    text = text.get(k, key)
                else:
                    text = key
                    break
            
            # 如果是字符串且包含格式化参数，进行格式化
            if isinstance(text, str) and args:
                try:
                    text = text.format(*args)
                except:
                    pass
                    
            return text if isinstance(text, str) else key
            
        except Exception as e:
            logging.error(f"获取文本失败 {key}: {str(e)}")
            return key
    
    def get_nested_text(self, *keys: str, default: str = "") -> str:
        """
        获取嵌套键的文本
        
        Args:
            *keys: 嵌套键路径
            default: 默认值
            
        Returns:
            翻译后的文本
        """
        try:
            text = self.languages.get(self.current_language, {})
            
            for key in keys:
                if isinstance(text, dict):
                    text = text.get(key, default)
                else:
                    text = default
                    break
                    
            return text if isinstance(text, str) else default
            
        except Exception as e:
            logging.error(f"获取嵌套文本失败 {keys}: {str(e)}")
            return default
    
    def set_language(self, language: str):
        """
        设置当前语言
        
        Args:
            language: 语言代码 (zh_CN, en_US)
        """
        if language in self.languages:
            self.current_language = language
            self.save_language_preference()
            logging.info(f"语言已切换到: {language}")
        else:
            logging.warning(f"不支持的语言: {language}")
    
    def get_available_languages(self) -> Dict[str, str]:
        """
        获取可用语言列表
        
        Returns:
            语言代码到语言名称的映射
        """
        return {
            "zh_CN": "中文 (简体)",
            "en_US": "English (US)"
        }
    
    def get_current_language(self) -> str:
        """
        获取当前语言
        
        Returns:
            当前语言代码
        """
        return self.current_language
    
    def save_language_preference(self):
        """保存语言偏好设置"""
        try:
            config_dir = os.path.expanduser("~/.excel_copy_tool")
            os.makedirs(config_dir, exist_ok=True)
            
            config_file = os.path.join(config_dir, "language_config.json")
            config = {
                "language": self.current_language,
                "last_updated": str(os.path.getmtime(__file__) if os.path.exists(__file__) else 0)
            }
            
            with open(config_file, 'w', encoding='utf-8') as f:
                json.dump(config, f, ensure_ascii=False, indent=2)
                
        except Exception as e:
            logging.error(f"保存语言偏好失败: {str(e)}")
    
    def load_language_preference(self):
        """加载语言偏好设置"""
        try:
            config_dir = os.path.expanduser("~/.excel_copy_tool")
            config_file = os.path.join(config_dir, "language_config.json")
            
            if os.path.exists(config_file):
                with open(config_file, 'r', encoding='utf-8') as f:
                    config = json.load(f)
                    language = config.get("language", "zh_CN")
                    if language in self.languages:
                        self.current_language = language
                        
        except Exception as e:
            logging.error(f"加载语言偏好失败: {str(e)}")
    
    def reload_languages(self):
        """重新加载语言文件"""
        self.load_languages()
        logging.info("语言文件已重新加载")
    
    def get_language_data(self, language: str = None) -> Dict[str, Any]:
        """
        获取指定语言的完整数据
        
        Args:
            language: 语言代码，如果为None则使用当前语言
            
        Returns:
            语言数据字典
        """
        lang = language or self.current_language
        return self.languages.get(lang, {})
    
    def validate_language_file(self, language: str) -> bool:
        """
        验证语言文件是否有效
        
        Args:
            language: 语言代码
            
        Returns:
            是否有效
        """
        try:
            lang_file = os.path.join(self.language_dir, f"{language}.json")
            if not os.path.exists(lang_file):
                return False
                
            with open(lang_file, 'r', encoding='utf-8') as f:
                data = json.load(f)
                
            # 检查必要的键是否存在
            required_keys = ["app_title", "messages", "errors"]
            for key in required_keys:
                if key not in data:
                    return False
                    
            return True
            
        except Exception:
            return False
    
    def export_language_template(self, language: str, output_file: str):
        """
        导出语言模板
        
        Args:
            language: 语言代码
            output_file: 输出文件路径
        """
        try:
            template = self.languages.get(language, {})
            
            with open(output_file, 'w', encoding='utf-8') as f:
                json.dump(template, f, ensure_ascii=False, indent=2)
                
            logging.info(f"语言模板已导出到: {output_file}")
            
        except Exception as e:
            logging.error(f"导出语言模板失败: {str(e)}")
    
    def import_language_file(self, language: str, file_path: str) -> bool:
        """
        导入语言文件
        
        Args:
            language: 语言代码
            file_path: 文件路径
            
        Returns:
            是否成功
        """
        try:
            with open(file_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
                
            # 验证数据格式
            if not isinstance(data, dict):
                return False
                
            # 保存到语言目录
            lang_file = os.path.join(self.language_dir, f"{language}.json")
            with open(lang_file, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
                
            # 重新加载语言
            self.load_languages()
            
            logging.info(f"语言文件已导入: {language}")
            return True
            
        except Exception as e:
            logging.error(f"导入语言文件失败: {str(e)}")
            return False

# 全局语言管理器实例
_language_manager = None

def get_language_manager() -> LanguageManager:
    """
    获取全局语言管理器实例
    
    Returns:
        语言管理器实例
    """
    global _language_manager
    if _language_manager is None:
        _language_manager = LanguageManager()
    return _language_manager

def get_text(key: str, *args) -> str:
    """
    获取文本的便捷函数
    
    Args:
        key: 文本键
        *args: 格式化参数
        
    Returns:
        翻译后的文本
    """
    return get_language_manager().get_text(key, *args)

def set_language(language: str):
    """
    设置语言的便捷函数
    
    Args:
        language: 语言代码
    """
    get_language_manager().set_language(language)
