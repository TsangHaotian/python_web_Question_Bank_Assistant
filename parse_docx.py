#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
题目解析器 - 解析Word文档中的各类题目
支持单选题、多选题、判断题、解答题
"""

import re
import json
import os
from typing import List, Dict, Any, Optional
from dataclasses import dataclass
from docx import Document
from docx.text.paragraph import Paragraph


@dataclass
class Question:
    """题目数据结构"""
    id: int
    type: str  # single_choice, multiple_choice, true_false, essay
    question: str
    options: List[Dict[str, str]]  # [{"label": "A", "text": "选项内容"}]
    answer: str
    explanation: str = ""
    difficulty: str = "medium"
    tags: List[str] = None

    def __post_init__(self):
        if self.tags is None:
            self.tags = []


class DocumentParser:
    """Word文档题目解析器"""
    
    def __init__(self):
        self.questions: List[Question] = []
        self.question_id_counter = 1
        
        # 题目类型关键词
        self.type_keywords = {
            'single_choice': ['单选题', '单项选择', '单选'],
            'multiple_choice': ['多选题', '多项选择', '多选'],
            'true_false': ['判断题', '判断', '是非题'],
            'essay': ['解答题', '简答题', '论述题', '分析题', '问答题']
        }
        
        # 选项格式模式
        self.option_patterns = [
            r'^([A-Z])[\.、]\s*(.+)$',  # A. 选项内容 或 A、选项内容
            r'^([A-Z])[)]\s*(.+)$',     # A) 选项内容
            r'^([A-Z])\s*[-－]\s*(.+)$', # A - 选项内容
            r'^([A-Z])\s*(.+)$',         # A 选项内容（直接跟空格）
            r'^(\d+)[\.、]\s*(.+)$',    # 1. 选项内容
        ]
    
    def parse_document(self, file_path: str) -> List[Question]:
        """解析Word文档，提取所有题目"""
        try:
            doc = Document(file_path)
            self.questions = []
            self.question_id_counter = 1
            
            # 读取所有段落
            paragraphs = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
            
            # 按题目分组解析
            self._parse_paragraphs(paragraphs)
            
            print(f"解析完成，共提取 {len(self.questions)} 道题目")
            return self.questions
            
        except Exception as e:
            print(f"解析文档失败: {str(e)}")
            return []
    
    def _parse_paragraphs(self, paragraphs: List[str]):
        """解析段落列表，提取题目"""
        current_question = None
        current_options = []
        question_type = None
        question_id = 0
        
        for i, paragraph in enumerate(paragraphs):
            # 跳过空行
            if not paragraph.strip():
                continue
            
            # 检测题目类型
            detected_type = self._identify_question_type(paragraph)
            if detected_type:
                question_type = detected_type
                print(f"检测到题目类型: {question_type}")
                continue
            
            # 检测题目开始（题号格式）
            question_match = re.match(r'^(\d+)[\.、]\s*(.+)$', paragraph)
            if question_match:
                # 根据题目类型处理
                if question_type == 'true_false':
                    # 判断题：生成判断选项
                    # 保存上一题
                    if current_question and current_options:
                        self._save_question(current_question, current_options, question_type, "", question_id)
                    
                    # 开始新题
                    question_id = int(question_match.group(1))
                    current_question = question_match.group(2).strip()
                    current_options = [
                        {"label": "A", "text": "正确"},
                        {"label": "B", "text": "错误"}
                    ]
                    print(f"解析判断题 {question_id}: {current_question[:50]}...")
                elif question_type == 'essay':
                    # 解答题：没有选项
                    # 保存上一题
                    if current_question:
                        self._save_question(current_question, current_options, question_type, "", question_id)
                    
                    # 开始新题
                    question_id = int(question_match.group(1))
                    current_question = question_match.group(2).strip()
                    current_options = []
                    print(f"解析解答题 {question_id}: {current_question[:50]}...")
                else:
                    # 单选题和多选题：正常处理
                    # 保存上一题
                    if current_question and current_options:
                        self._save_question(current_question, current_options, question_type, "", question_id)
                    
                    # 开始新题
                    question_id = int(question_match.group(1))
                    current_question = question_match.group(2).strip()
                    current_options = []
                    print(f"解析选择题 {question_id}: {current_question[:50]}...")
                    
                    # 检查下一行是否是多选题选项格式
                    if i + 1 < len(paragraphs):
                        next_paragraph = paragraphs[i + 1]
                        next_option = self._parse_option(next_paragraph)
                        if next_option and "_multi_options" in next_option:
                            # 直接使用解析出的多个选项
                            current_options = next_option["_multi_options"]
                            print(f"  解析到多选题选项: {len(current_options)} 个")
                            # 跳过下一行，因为已经处理了
                            continue
                continue
            
            # 解析选项（只在选择题类型下解析）
            if question_type in ['single_choice', 'multiple_choice'] and current_question:
                option = self._parse_option(paragraph)
                if option:
                    # 检查是否是多选项格式
                    if "_multi_options" in option:
                        # 直接使用解析出的多个选项
                        current_options = option["_multi_options"]
                        print(f"  解析到多选题选项: {len(current_options)} 个")
                    else:
                        # 单个选项，正常添加
                        current_options.append(option)
                        print(f"  添加选项: {option['label']}. {option['text'][:30]}...")
                    continue
            
            # 检测答案或解析
            if self._is_answer_start(paragraph) and current_question:
                # 保存当前题目
                if current_question:
                    self._save_question(current_question, current_options, question_type, paragraph, question_id)
                    print(f"  保存题目，答案: {paragraph[:50]}...")
                current_question = None
                current_options = []
                continue
        
        # 处理最后一个题目
        if current_question:
            self._save_question(current_question, current_options, question_type, "", question_id)
            print(f"保存最后题目: {question_id}")
    
    def _identify_question_type(self, text: str) -> Optional[str]:
        """识别题目类型"""
        text_lower = text.lower()
        for q_type, keywords in self.type_keywords.items():
            for keyword in keywords:
                if keyword in text:
                    return q_type
        return None
    
    def _clean_question_text(self, text: str, question_type: Optional[str]) -> str:
        """清理题目文本，去掉类型标识"""
        if question_type:
            for keywords in self.type_keywords.values():
                for keyword in keywords:
                    text = text.replace(keyword, '').strip()
        
        # 去掉题号（如：1. 2. 等）
        text = re.sub(r'^\d+[\.、]\s*', '', text).strip()
        
        return text
    
    def _is_question_content(self, text: str) -> bool:
        """判断是否为题目内容"""
        # 简单判断：包含问号、或者长度适中且不是选项格式
        if '？' in text or '?' in text:
            return True
        
        # 不是选项格式，且长度合理
        if not self._parse_option(text) and len(text) > 10:
            return True
        
        return False
    
    def _parse_option(self, text: str) -> Optional[Dict[str, str]]:
        """解析选项"""
        
        # 优先检查多选题格式
        # 特殊处理多选题格式：A、内容B、内容C、内容D
        # 匹配格式：A、内容B、内容C、内容D
        multi_option_pattern = r'^([A-Z])[\.、]\s*(.*?)B[\.、]\s*(.*?)C[\.、]\s*(.*?)D[\.、]\s*(.*)$'
        multi_option_match = re.match(multi_option_pattern, text)
        if multi_option_match:
            options = []
            labels = ['A', 'B', 'C', 'D']
            for i in range(4):
                content = multi_option_match.group(i + 2).strip()
                if content:
                    options.append({"label": labels[i], "text": content})
            
            # 返回第一个选项，标记这是多选项格式
            if options:
                return {"label": "A", "text": options[0]["text"], "_multi_options": options}
        
        # 更灵活的多选题格式处理
        # 查找是否有 A、 B、 C、 D、 的模式
        if re.search(r'[A-Z][\.、].*?[A-Z][\.、].*?[A-Z][\.、].*?[A-Z][\.、]', text):
            # 分割选项
            parts = re.split(r'([A-Z][\.、])', text)
            options = []
            
            for i in range(1, len(parts), 2):
                if i + 1 < len(parts):
                    label = parts[i].replace('.', '').replace('、', '').strip()
                    content = parts[i + 1].strip()
                    if label and content:
                        options.append({"label": label, "text": content})
            
            if options:
                return {"label": "A", "text": options[0]["text"], "_multi_options": options}
        
        # 然后检查标准选项格式
        for pattern in self.option_patterns:
            match = re.match(pattern, text)
            if match:
                label = match.group(1)
                option_text = match.group(2).strip()
                
                # 确保选项内容不为空
                if option_text:
                    return {"label": label, "text": option_text}
        
        # 特殊处理：如果文本包含逗号分隔的多个选项，可能是格式错误
        if '，' in text or ',' in text:
            # 尝试分割成多个选项
            parts = re.split(r'[，,]', text)
            if len(parts) >= 2 and len(parts) <= 4:  # 2-4个选项
                # 返回第一个选项，其他选项会在后续处理
                first_part = parts[0].strip()
                if len(first_part) > 0:
                    return {"label": "A", "text": first_part}
        
        return None
    
    def _is_answer_start(self, text: str) -> bool:
        """判断是否为答案开始"""
        answer_keywords = ['答案', '正确答案', '标准答案', '参考答案', '解析', '解答', '分析']
        text_lower = text.lower()
        return any(keyword in text for keyword in answer_keywords)
    
    def _save_question(self, question_text: str, options: List[Dict[str, str]], 
                      question_type: str, answer_text: str = "", question_id: int = None):
        """保存题目"""
        # 解析答案
        answer = self._parse_answer(answer_text, options, question_type)
        
        # 使用提供的题目ID或自动生成
        if question_id is None:
            question_id = self.question_id_counter
        else:
            # 更新计数器到最大值
            if question_id >= self.question_id_counter:
                self.question_id_counter = question_id + 1
        
        # 解答题没有选项，创建空选项列表
        if question_type == 'essay' and not options:
            options = []
        
        # 创建题目对象
        question = Question(
            id=question_id,
            type=question_type,
            question=question_text,
            options=options,
            answer=answer,
            explanation=self._extract_explanation(answer_text)
        )
        
        self.questions.append(question)
    
    def _parse_answer(self, answer_text: str, options: List[Dict[str, str]], 
                      question_type: str) -> str:
        """解析答案"""
        if not answer_text:
            return ""
        
        # 提取答案部分
        answer_match = re.search(r'答案[：:]\s*([A-Z\d、，,\s]+)', answer_text)
        if answer_match:
            answer_part = answer_match.group(1).strip()
            # 清理答案格式
            answer_part = re.sub(r'[、，,\s]+', '', answer_part)
            return answer_part
        
        # 如果没有明确答案，尝试从解析中提取
        if question_type == 'true_false':
            if '正确' in answer_text or '对' in answer_text:
                return '正确'
            elif '错误' in answer_text or '错' in answer_text:
                return '错误'
        
        return ""
    
    def _extract_explanation(self, answer_text: str) -> str:
        """提取解析内容"""
        # 查找解析部分
        explanation_match = re.search(r'解析[：:]\s*(.+)', answer_text, re.DOTALL)
        if explanation_match:
            return explanation_match.group(1).strip()
        
        # 如果没有明确的解析标识，返回整个文本作为解析
        if answer_text and not self._is_answer_start(answer_text):
            return answer_text
        
        return ""
    
    def questions_to_dict(self, questions: List[Question] = None) -> List[Dict[str, Any]]:
        """将题目列表转换为字典格式"""
        if questions is None:
            questions = self.questions
        
        result = []
        for q in questions:
            question_dict = {
                "id": q.id,
                "type": q.type,
                "question": q.question,
                "options": q.options,
                "answer": q.answer,
                "explanation": q.explanation,
                "difficulty": q.difficulty,
                "tags": q.tags
            }
            result.append(question_dict)
        
        return result
    
    def organize_by_type(self, questions: List[Question] = None) -> Dict[str, List[Dict[str, Any]]]:
        """按类型组织题目"""
        if questions is None:
            questions = self.questions
        
        organized = {
            'single_choice': [],
            'multiple_choice': [],
            'true_false': [],
            'essay': []
        }
        
        for question in questions:
            question_dict = {
                "id": question.id,
                "type": question.type,
                "question": question.question,
                "options": question.options,
                "answer": question.answer,
                "explanation": question.explanation,
                "difficulty": question.difficulty,
                "tags": question.tags
            }
            
            if question.type in organized:
                organized[question.type].append(question_dict)
        
        return organized
    
    def parse_question_directory(self, question_dir: str) -> List[Question]:
        """解析题目目录下的所有Word文档"""
        import os
        
        all_questions = []
        
        # 遍历题目类型目录
        for type_dir in os.listdir(question_dir):
            type_path = os.path.join(question_dir, type_dir)
            if os.path.isdir(type_path):
                # 确定题目类型
                question_type = self._map_directory_to_type(type_dir)
                
                # 解析该目录下的所有docx文件
                for filename in os.listdir(type_path):
                    if filename.endswith('.docx'):
                        file_path = os.path.join(type_path, filename)
                        print(f"正在解析: {file_path}")
                        
                        # 临时设置当前题目类型
                        original_questions = self.questions.copy()
                        self.questions = []
                        
                        # 解析文档
                        questions = self.parse_document(file_path)
                        
                        # 设置题目类型
                        for q in questions:
                            q.type = question_type
                        
                        all_questions.extend(questions)
                        
                        # 恢复原始题目列表
                        self.questions = original_questions
        
        return all_questions
    
    def _map_directory_to_type(self, directory_name: str) -> str:
        """将目录名映射到题目类型"""
        mapping = {
            'Single_choice': 'single_choice',
            'Multiple_choice': 'multiple_choice',
            'True_or_False': 'true_false',
            'Essay_Question': 'essay'
        }
        return mapping.get(directory_name, 'single_choice')


def main():
    """主函数，用于测试"""
    parser = DocumentParser()
    
    # 解析题目目录
    question_dir = "question"
    if os.path.exists(question_dir):
        print("开始解析题目目录...")
        questions = parser.parse_question_directory(question_dir)
        
        # 保存为JSON
        with open('questions.json', 'w', encoding='utf-8') as f:
            json.dump(parser.questions_to_dict(questions), f, ensure_ascii=False, indent=2)
        
        # 按类型保存
        organized = parser.organize_by_type(questions)
        for q_type, q_list in organized.items():
            if q_list:
                filename = f'questions_{q_type}.json'
                with open(filename, 'w', encoding='utf-8') as f:
                    json.dump(q_list, f, ensure_ascii=False, indent=2)
        
        print(f"解析完成！共解析 {len(questions)} 道题目")
        for q_type, q_list in organized.items():
            if q_list:
                print(f"  {q_type}: {len(q_list)} 道")
    else:
        print(f"题目目录 {question_dir} 不存在")


if __name__ == "__main__":
    main()
