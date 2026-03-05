#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
刷题网页应用 - Flask后端
"""
from flask import Flask, render_template, jsonify, request
from flask_cors import CORS
import json
import os
import requests
from parse_docx import DocumentParser

app = Flask(__name__)
CORS(app)  # 允许跨域请求

# DeepSeek API配置
DEEPSEEK_API_KEY = "sk-6c333dddef214392b72e2506b945c027"
DEEPSEEK_API_URL = "https://api.deepseek.com/v1/chat/completions"

# 加载题目数据
def load_questions():
    with open('questions.json', 'r', encoding='utf-8') as f:
        return json.load(f)

@app.route('/')
def index():
    """主页"""
    return render_template('index.html')

@app.route('/api/questions')
def get_questions():
    """获取所有题目"""
    try:
        questions = load_questions()
        return jsonify({
            'success': True,
            'data': questions
        })
    except Exception as e:
        return jsonify({
            'success': False,
            'error': str(e)
        }), 500

@app.route('/api/question/<int:question_id>')
def get_question(question_id):
    """获取指定题目"""
    questions = load_questions()
    question = next((q for q in questions if q['id'] == question_id), None)
    if question:
        # 返回题目但不包含答案（前端请求答案时单独处理）
        question_copy = question.copy()
        if not request.args.get('show_answer'):
            question_copy.pop('answer', None)
            question_copy.pop('explanation', None)
        return jsonify(question_copy)
    return jsonify({'error': '题目不存在'}), 404

@app.route('/api/analyze-answer', methods=['POST'])
def analyze_answer():
    """使用AI分析答案是否正确"""
    try:
        data = request.json
        question_text = data.get('question', '')
        selected_option = data.get('selected_option', '')
        selected_text = data.get('selected_text', '')
        correct_answer = data.get('correct_answer', '')
        all_options = data.get('all_options', [])
        
        # 构建选项文本
        options_text = '\n'.join([f"{opt['label']}. {opt['text']}" for opt in all_options])
        
        # 构建提示词
        prompt = f"""请分析以下题目的答案是否正确。

题目：{question_text}

选项：
{options_text}

用户选择的答案：{selected_option}. {selected_text}
正确答案：{correct_answer}

请分析：
1. 用户选择的答案是否正确？
2. 如果错误，请简要说明为什么错误，正确答案为什么正确。
3. 给出简洁的分析（不超过100字）。

请用JSON格式回复：
{{
    "is_correct": true/false,
    "analysis": "分析内容"
}}"""

        # 调用DeepSeek API
        headers = {
            "Content-Type": "application/json",
            "Authorization": f"Bearer {DEEPSEEK_API_KEY}"
        }
        
        payload = {
            "model": "deepseek-chat",
            "messages": [
                {"role": "system", "content": "你是一个专业的教学助手，擅长分析题目答案的正确性。请用JSON格式回复。"},
                {"role": "user", "content": prompt}
            ],
            "temperature": 0.3,
            "stream": False
        }
        
        api_response = requests.post(DEEPSEEK_API_URL, headers=headers, json=payload, timeout=30)
        api_response.raise_for_status()
        
        response_data = api_response.json()
        ai_response = response_data['choices'][0]['message']['content']
        
        # 尝试解析JSON响应
        try:
            import re
            # 尝试找到JSON代码块
            json_block_match = re.search(r'```(?:json)?\s*(\{.*?\})\s*```', ai_response, re.DOTALL)
            if json_block_match:
                analysis_data = json.loads(json_block_match.group(1))
            else:
                # 尝试找到第一个完整的JSON对象
                brace_count = 0
                start_idx = ai_response.find('{')
                if start_idx != -1:
                    for i in range(start_idx, len(ai_response)):
                        if ai_response[i] == '{':
                            brace_count += 1
                        elif ai_response[i] == '}':
                            brace_count -= 1
                            if brace_count == 0:
                                json_str = ai_response[start_idx:i+1]
                                analysis_data = json.loads(json_str)
                                break
                    else:
                        raise ValueError("未找到完整的JSON对象")
                else:
                    # 如果找不到JSON，尝试直接解析整个响应
                    analysis_data = json.loads(ai_response)
        except Exception as parse_error:
            # 如果解析失败，返回原始响应和基本判断
            analysis_data = {
                "is_correct": selected_option == correct_answer,
                "analysis": ai_response if ai_response else f"AI分析完成，答案{'正确' if selected_option == correct_answer else '错误'}"
            }
        
        return jsonify({
            "success": True,
            "data": analysis_data
        })
        
    except Exception as e:
        return jsonify({
            "success": False,
            "error": str(e)
        }), 500

@app.route('/api/organize-questions', methods=['POST'])
def organize_questions():
    """使用AI整理题目类型"""
    try:
        # 检查是否有上传的文件
        if 'file' not in request.files:
            return jsonify({
                'success': False,
                'error': '没有上传文件'
            }), 400
        
        file = request.files['file']
        if file.filename == '':
            return jsonify({
                'success': False,
                'error': '没有选择文件'
            }), 400
        
        # 检查文件类型
        if not file.filename.endswith('.docx'):
            return jsonify({
                'success': False,
                'error': '只支持.docx文件格式'
            }), 400
        
        # 保存上传的文件
        upload_path = os.path.join('uploads', file.filename)
        os.makedirs('uploads', exist_ok=True)
        file.save(upload_path)
        
        # 使用新的解析器解析题目
        parser = DocumentParser()
        print(f'正在使用新解析器处理 {upload_path}...')
        questions = parser.parse_document(upload_path)
        
        if not questions:
            return jsonify({
                'success': False,
                'error': '未能从文件中解析出题目'
            }), 400
        
        # 转换为字典格式
        questions_dict = parser.questions_to_dict(questions)
        
        # 按类型整理题目
        organized = parser.organize_by_type(questions)
        
        # 保存原始题目数据（新格式）
        with open('questions.json', 'w', encoding='utf-8') as f:
            json.dump(questions_dict, f, ensure_ascii=False, indent=2)
        
        # 保存整理后的题目
        saved_files = []
        type_names = {
            'single_choice': '单选题',
            'multiple_choice': '多选题', 
            'true_false': '判断题',
            'essay': '解答题'
        }
        
        for question_type, questions_list in organized.items():
            if questions_list:
                filename = f'questions_{question_type}.json'
                with open(filename, 'w', encoding='utf-8') as f:
                    json.dump(questions_list, f, ensure_ascii=False, indent=2)
                saved_files.append(filename)
        
        # 统计信息
        type_names = {
            'single_choice': '单选题',
            'multiple_choice': '多选题', 
            'true_false': '判断题',
            'essay': '解答题'
        }
        
        statistics = {}
        for question_type, questions_list in organized.items():
            if questions_list:
                statistics[question_type] = {
                    'name': type_names[question_type],
                    'count': len(questions_list),
                    'filename': f'questions_{question_type}.json'
                }
        
        return jsonify({
            'success': True,
            'data': {
                'total_questions': len(questions),
                'statistics': statistics,
                'saved_files': saved_files,
                'sample_questions': questions_dict[:3]  # 返回前3题作为示例
            }
        })
        
    except Exception as e:
        return jsonify({
            'success': False,
            'error': f'整理题目时出错: {str(e)}'
        }), 500

@app.route('/api/reparse-document', methods=['POST'])
def reparse_document():
    """使用新解析器重新解析现有文档"""
    try:
        data = request.json
        docx_filename = data.get('filename', '毛概1.docx')
        
        if not os.path.exists(docx_filename):
            return jsonify({
                'success': False,
                'error': f'文档文件 {docx_filename} 不存在'
            }), 404
        
        # 使用新的解析器解析题目
        parser = DocumentParser()
        print(f'正在使用新解析器重新处理 {docx_filename}...')
        questions = parser.parse_document(docx_filename)
        
        if not questions:
            return jsonify({
                'success': False,
                'error': '未能从文件中解析出题目'
            }), 400
        
        # 转换为字典格式
        questions_dict = parser.questions_to_dict(questions)
        
        # 按类型整理题目
        organized = parser.organize_by_type(questions)
        
        # 保存原始题目数据（新格式）
        with open('questions.json', 'w', encoding='utf-8') as f:
            json.dump(questions_dict, f, ensure_ascii=False, indent=2)
        
        # 保存整理后的题目
        saved_files = []
        type_names = {
            'single_choice': '单选题',
            'multiple_choice': '多选题', 
            'true_false': '判断题',
            'essay': '解答题'
        }
        
        for question_type, questions_list in organized.items():
            if questions_list:
                filename = f'questions_{question_type}.json'
                with open(filename, 'w', encoding='utf-8') as f:
                    json.dump(questions_list, f, ensure_ascii=False, indent=2)
                saved_files.append(filename)
        
        # 统计信息
        statistics = {}
        for question_type, questions_list in organized.items():
            if questions_list:
                statistics[question_type] = {
                    'name': type_names[question_type],
                    'count': len(questions_list),
                    'filename': f'questions_{question_type}.json'
                }
        
        return jsonify({
            'success': True,
            'data': {
                'total_questions': len(questions),
                'statistics': statistics,
                'saved_files': saved_files,
                'sample_questions': questions_dict[:3]  # 返回前3题作为示例
            }
        })
        
    except Exception as e:
        return jsonify({
            'success': False,
            'error': f'重新解析文档时出错: {str(e)}'
        }), 500

@app.route('/api/questions-by-type/<question_type>')
def get_questions_by_type(question_type):
    """根据题目类型获取题目"""
    try:
        # 尝试读取新格式的分类文件
        filename = f'questions_{question_type}.json'
        if os.path.exists(filename):
            with open(filename, 'r', encoding='utf-8') as f:
                questions = json.load(f)
            return jsonify({
                'success': True,
                'data': questions
            })
        else:
            return jsonify({
                'success': False,
                'error': '该类型的题目文件不存在'
            }), 404
    except Exception as e:
        return jsonify({
            'success': False,
            'error': str(e)
        }), 500

@app.route('/api/question-types')
def get_question_types():
    """获取所有题目类型及统计信息"""
    try:
        type_names = {
            'single_choice': '单选题',
            'multiple_choice': '多选题', 
            'true_false': '判断题',
            'essay': '解答题'
        }
        
        statistics = {}
        total_questions = 0
        
        for question_type, type_name in type_names.items():
            filename = f'questions_{question_type}.json'
            if os.path.exists(filename):
                with open(filename, 'r', encoding='utf-8') as f:
                    questions = json.load(f)
                    count = len(questions)
                    total_questions += count
                    statistics[question_type] = {
                        'name': type_name,
                        'count': count,
                        'filename': filename
                    }
            else:
                statistics[question_type] = {
                    'name': type_name,
                    'count': 0,
                    'filename': filename
                }
        
        return jsonify({
            'success': True,
            'data': {
                'types': statistics,
                'total': total_questions
            }
        })
        
    except Exception as e:
        return jsonify({
            'success': False,
            'error': str(e)
        }), 500

@app.route('/api/parse-all-questions', methods=['POST'])
def parse_all_questions():
    """解析题目目录下的所有题目文件"""
    try:
        parser = DocumentParser()
        
        # 解析题目目录
        question_dir = "question"
        if not os.path.exists(question_dir):
            return jsonify({
                'success': False,
                'error': '题目目录不存在'
            }), 404
        
        print("开始解析题目目录...")
        questions = parser.parse_question_directory(question_dir)
        
        if not questions:
            return jsonify({
                'success': False,
                'error': '未能解析出任何题目'
            }), 400
        
        # 保存为JSON
        with open('questions.json', 'w', encoding='utf-8') as f:
            json.dump(parser.questions_to_dict(questions), f, ensure_ascii=False, indent=2)
        
        # 按类型保存
        organized = parser.organize_by_type(questions)
        saved_files = ['questions.json']
        
        for q_type, q_list in organized.items():
            if q_list:
                filename = f'questions_{q_type}.json'
                with open(filename, 'w', encoding='utf-8') as f:
                    json.dump(q_list, f, ensure_ascii=False, indent=2)
                saved_files.append(filename)
        
        # 统计信息
        type_names = {
            'single_choice': '单选题',
            'multiple_choice': '多选题', 
            'true_false': '判断题',
            'essay': '解答题'
        }
        
        statistics = {}
        for question_type, questions_list in organized.items():
            statistics[question_type] = {
                'name': type_names[question_type],
                'count': len(questions_list),
                'filename': f'questions_{question_type}.json'
            }
        
        return jsonify({
            'success': True,
            'data': {
                'total_questions': len(questions),
                'statistics': statistics,
                'saved_files': saved_files,
                'sample_questions': parser.questions_to_dict(questions)[:3]  # 返回前3题作为示例
            }
        })
        
    except Exception as e:
        return jsonify({
            'success': False,
            'error': f'解析题目时出错: {str(e)}'
        }), 500

if __name__ == '__main__':
    app.run(debug=True, port=5000)

