#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
AI文字润色模块

本模块提供AI驱动的文字润色功能，支持：
- OpenAI GPT模型文字润色
- 本地大模型API调用
- 文字优化和语言流畅度提升
- 批量文字处理
"""

import logging
import time
from typing import Optional, Dict, List
import json
import requests

try:
    import openai
    OPENAI_AVAILABLE = True
except ImportError:
    OPENAI_AVAILABLE = False

class AITextPolisher:
    """AI文字润色器
    
    支持通过各种AI服务进行文字润色和优化
    """
    
    def __init__(self, 
                 api_type: str = "openai",
                 api_key: str = None,
                 api_base: str = None,
                 model_name: str = "gpt-3.5-turbo",
                 max_retries: int = 3,
                 retry_delay: float = 1.0):
        """初始化AI文字润色器
        
        Args:
            api_type: API类型 ("openai", "custom", "mock")
            api_key: API密钥
            api_base: API基础URL
            model_name: 模型名称
            max_retries: 最大重试次数
            retry_delay: 重试延迟（秒）
        """
        self.api_type = api_type
        self.api_key = api_key
        self.api_base = api_base
        self.model_name = model_name
        self.max_retries = max_retries
        self.retry_delay = retry_delay
        self.logger = logging.getLogger(__name__)
        
        # 初始化API客户端
        self._initialize_client()
        
    def _initialize_client(self):
        """初始化API客户端"""
        try:
            if self.api_type == "openai":
                if not OPENAI_AVAILABLE:
                    self.logger.error("OpenAI库未安装，请运行: pip install openai")
                    self.api_type = "mock"
                    return
                    
                if self.api_key:
                    openai.api_key = self.api_key
                if self.api_base:
                    openai.api_base = self.api_base
                    
                self.logger.info("OpenAI客户端初始化完成")
                
            elif self.api_type == "custom":
                if not self.api_base:
                    self.logger.error("自定义API需要提供api_base参数")
                    self.api_type = "mock"
                    return
                    
                self.logger.info(f"自定义API客户端初始化完成: {self.api_base}")
                
            elif self.api_type == "mock":
                self.logger.info("使用模拟模式（不进行实际润色）")
                
        except Exception as e:
            self.logger.error(f"初始化API客户端时出错: {e}")
            self.api_type = "mock"
    
    def polish_text(self, text: str, context: str = None) -> Optional[str]:
        """润色文字
        
        Args:
            text: 需要润色的文字
            context: 文字上下文（可选）
            
        Returns:
            str: 润色后的文字，失败时返回None
        """
        if not text or not text.strip():
            return text
            
        try:
            for attempt in range(self.max_retries):
                try:
                    if self.api_type == "openai":
                        return self._polish_with_openai(text, context)
                    elif self.api_type == "custom":
                        return self._polish_with_custom_api(text, context)
                    elif self.api_type == "mock":
                        return self._polish_with_mock(text, context)
                    else:
                        self.logger.error(f"不支持的API类型: {self.api_type}")
                        return text
                        
                except Exception as e:
                    self.logger.warning(f"文字润色尝试 {attempt + 1} 失败: {e}")
                    if attempt < self.max_retries - 1:
                        time.sleep(self.retry_delay)
                    else:
                        self.logger.error("文字润色最终失败，返回原文")
                        return text
                        
        except Exception as e:
            self.logger.error(f"文字润色过程出错: {e}")
            return text
    
    def _polish_with_openai(self, text: str, context: str = None) -> Optional[str]:
        """使用OpenAI API润色文字"""
        try:
            # 构建提示词
            prompt = self._build_polish_prompt(text, context)
            
            response = openai.ChatCompletion.create(
                model=self.model_name,
                messages=[
                    {"role": "system", "content": "你是一个专业的文字编辑，擅长润色和优化中文文档。"},
                    {"role": "user", "content": prompt}
                ],
                max_tokens=1000,
                temperature=0.3
            )
            
            polished_text = response.choices[0].message.content.strip()
            
            # 清理返回的文字（去除可能的引号等）
            polished_text = self._clean_polished_text(polished_text)
            
            self.logger.info("OpenAI文字润色完成")
            return polished_text
            
        except Exception as e:
            self.logger.error(f"OpenAI文字润色出错: {e}")
            raise
    
    def _polish_with_custom_api(self, text: str, context: str = None) -> Optional[str]:
        """使用自定义API润色文字"""
        try:
            # 构建提示词
            prompt = self._build_polish_prompt(text, context)
            
            # 构建请求数据
            request_data = {
                "model": self.model_name,
                "messages": [
                    {"role": "system", "content": "你是一个专业的文字编辑，擅长润色和优化中文文档。"},
                    {"role": "user", "content": prompt}
                ],
                "max_tokens": 1000,
                "temperature": 0.3
            }
            
            headers = {
                "Content-Type": "application/json"
            }
            
            if self.api_key:
                headers["Authorization"] = f"Bearer {self.api_key}"
            
            response = requests.post(
                f"{self.api_base}/chat/completions",
                json=request_data,
                headers=headers,
                timeout=30
            )
            
            response.raise_for_status()
            result = response.json()
            
            polished_text = result["choices"][0]["message"]["content"].strip()
            polished_text = self._clean_polished_text(polished_text)
            
            self.logger.info("自定义API文字润色完成")
            return polished_text
            
        except Exception as e:
            self.logger.error(f"自定义API文字润色出错: {e}")
            raise
    
    def _polish_with_mock(self, text: str, context: str = None) -> str:
        """模拟润色（用于测试）"""
        # 简单的模拟润色：添加一些语言优化
        polished = text
        
        # 简单的文字优化规则
        replacements = {
            "。。": "。",
            ",,": "，",
            "；；": "；",
            "  ": " "
        }
        
        for old, new in replacements.items():
            polished = polished.replace(old, new)
        
        # 确保句子结尾有标点
        if polished and not polished.endswith(('。', '！', '？', '；', '：')):
            polished += "。"
        
        self.logger.info("模拟文字润色完成")
        return polished
    
    def _build_polish_prompt(self, text: str, context: str = None) -> str:
        """构建润色提示词"""
        prompt = f"""请对以下文字进行润色和优化，要求：
1. 保持原意不变
2. 提高语言流畅度和专业性
3. 修正语法错误和标点符号
4. 使文字更加简洁明了
5. 适合在正式报告中使用

原文：
{text}"""
        
        if context:
            prompt += f"\n\n上下文：\n{context}"
        
        prompt += "\n\n请只返回润色后的文字，不要添加任何解释或说明。"
        
        return prompt
    
    def _clean_polished_text(self, text: str) -> str:
        """清理润色后的文字"""
        # 去除可能的引号包围
        text = text.strip()
        if text.startswith('"') and text.endswith('"'):
            text = text[1:-1]
        if text.startswith("'") and text.endswith("'"):
            text = text[1:-1]
        if text.startswith("「") and text.endswith("」"):
            text = text[1:-1]
        
        # 去除多余的空白字符
        text = ' '.join(text.split())
        
        return text
    
    def batch_polish_texts(self, texts: List[str], context: str = None) -> List[str]:
        """批量润色文字
        
        Args:
            texts: 文字列表
            context: 共同上下文
            
        Returns:
            List[str]: 润色后的文字列表
        """
        polished_texts = []
        
        for i, text in enumerate(texts):
            self.logger.info(f"正在润色第 {i+1}/{len(texts)} 个文字")
            polished = self.polish_text(text, context)
            polished_texts.append(polished if polished else text)
            
            # 避免API调用过于频繁
            if i < len(texts) - 1:
                time.sleep(0.5)
        
        return polished_texts
    
    def validate_api_connection(self) -> bool:
        """验证API连接"""
        try:
            test_text = "这是一个测试文本。"
            result = self.polish_text(test_text)
            
            if result and len(result) > 0:
                self.logger.info("API连接验证成功")
                return True
            else:
                self.logger.error("API连接验证失败：返回空结果")
                return False
                
        except Exception as e:
            self.logger.error(f"API连接验证失败: {e}")
            return False
    
    def get_api_status(self) -> Dict[str, any]:
        """获取API状态信息"""
        status = {
            "api_type": self.api_type,
            "model_name": self.model_name,
            "available": False,
            "error": None
        }
        
        try:
            if self.api_type == "mock":
                status["available"] = True
            else:
                status["available"] = self.validate_api_connection()
                
        except Exception as e:
            status["error"] = str(e)
        
        return status

class MockTextPolisher:
    """模拟文字润色器（用于没有AI API的情况）"""
    
    def __init__(self):
        self.logger = logging.getLogger(__name__)
    
    def polish_text(self, text: str, context: str = None) -> str:
        """模拟润色文字"""
        if not text:
            return text
            
        # 简单的文字清理
        polished = text.strip()
        
        # 基本的标点符号优化
        polished = polished.replace("。。", "。")
        polished = polished.replace(",,", "，")
        polished = polished.replace("  ", " ")
        
        # 确保句子结尾有标点
        if polished and not polished.endswith(('。', '！', '？', '；', '：')):
            polished += "。"
        
        self.logger.info("模拟文字润色完成")
        return polished
    
    def batch_polish_texts(self, texts: List[str], context: str = None) -> List[str]:
        """批量模拟润色"""
        return [self.polish_text(text, context) for text in texts]
    
    def validate_api_connection(self) -> bool:
        """总是返回True（模拟模式）"""
        return True
    
    def get_api_status(self) -> Dict[str, any]:
        """返回模拟模式状态"""
        return {
            "api_type": "mock",
            "model_name": "mock",
            "available": True,
            "error": None
        } 