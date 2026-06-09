#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Example usage of CSU Report Generator

This script demonstrates how to use the CSU Report Generator
to create various types of academic reports.
"""

import os
import sys

# Add the scripts directory to the path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from csu_report_generator import CSUReportGenerator


def create_experiment_report():
    """Create a sample experiment report."""
    generator = CSUReportGenerator()

    # Student information
    student_info = {
        "name": "张三",
        "student_id": "8208220101",
        "major": "计算机科学与技术2201班",
        "instructor": "李教授",
        "school": "计算机学院"
    }

    # Report content
    content = {
        "purpose": "掌握Python基本语法和面向对象编程",
        "principles": "面向对象编程的四大特性：封装、继承、多态、抽象",
        "equipment": "计算机、Python 3.9、PyCharm IDE",
        "procedure": "1. 安装Python环境\n2. 编写类定义\n3. 创建对象\n4. 测试方法",
        "results": "成功创建Student类并实现相关方法",
        "analysis": "程序运行正常，输出结果正确",
        "conclusion": "掌握了Python面向对象编程的基本方法"
    }

    # Generate report
    output_path = generator.generate(
        report_type="experiment",
        title="Python面向对象程序设计实验",
        student_info=student_info,
        content=content,
        output_file="experiment_report.docx",
        date="2026年6月"
    )

    print(f"Experiment report created: {output_path}")
    return output_path


def create_course_report():
    """Create a sample course report."""
    generator = CSUReportGenerator()

    # Student information
    student_info = {
        "name": "李四",
        "student_id": "8208220102",
        "major": "软件工程2201班",
        "instructor": "王教授",
        "school": "计算机学院"
    }

    # Report content
    content = {
        "abstract_cn": "本文探讨了人工智能在医疗诊断中的应用。",
        "abstract_en": "This paper explores the application of AI in medical diagnosis.",
        "keywords_cn": "人工智能；医疗诊断；深度学习",
        "keywords_en": "Artificial Intelligence; Medical Diagnosis; Deep Learning",
        "chapters": [
            {
                "title": "第一章 绪论",
                "sections": [
                    {"title": "1.1 研究背景", "content": "人工智能技术快速发展..."},
                    {"title": "1.2 研究意义", "content": "提高医疗诊断准确性..."}
                ]
            },
            {
                "title": "第二章 相关技术",
                "sections": [
                    {"title": "2.1 深度学习", "content": "深度学习是机器学习的一个分支..."},
                    {"title": "2.2 卷积神经网络", "content": "CNN是一种专门用于图像处理的网络..."}
                ]
            }
        ],
        "conclusion": "本研究成功应用深度学习于医疗诊断",
        "references": [
            "[1] 张三. 深度学习研究[J]. 计算机学报, 2024(1):1-10.",
            "[2] Li W. Deep Learning[J]. Nature, 2015(521):436-444."
        ],
        "acknowledgments": "感谢导师的悉心指导"
    }

    # Generate report
    output_path = generator.generate(
        report_type="course",
        title="人工智能在医疗诊断中的应用研究",
        title_en="Research on Application of AI in Medical Diagnosis",
        student_info=student_info,
        content=content,
        output_file="course_report.docx",
        date="2026年6月"
    )

    print(f"Course report created: {output_path}")
    return output_path


def create_practice_report():
    """Create a sample practice report."""
    generator = CSUReportGenerator()

    # Student information
    student_info = {
        "name": "王五",
        "student_id": "8208220103",
        "major": "信息安全2201班",
        "instructor": "赵教授",
        "school": "计算机学院"
    }

    # Report content
    content = {
        "overview": "本次实践在XX科技有限公司进行，为期两个月。",
        "content_detail": "参与了公司内部管理系统的开发工作。",
        "results": "独立完成了用户管理模块的开发。",
        "reflections": "理论与实践相结合非常重要。",
        "references": [
            "[1] 张三. 软件工程实践[M]. 北京: 清华大学出版社, 2024."
        ]
    }

    # Generate report
    output_path = generator.generate(
        report_type="practice",
        title="软件开发实践报告",
        student_info=student_info,
        content=content,
        output_file="practice_report.docx",
        date="2026年6月"
    )

    print(f"Practice report created: {output_path}")
    return output_path


def create_graduation_thesis():
    """Create a sample graduation thesis."""
    generator = CSUReportGenerator()

    # Student information
    student_info = {
        "name": "赵六",
        "student_id": "8208220104",
        "major": "计算机科学与技术2201班",
        "instructor": "钱教授",
        "school": "计算机学院"
    }

    # Report content
    content = {
        "abstract_cn": "本研究设计并实现了一个基于深度学习的智能图像识别系统。",
        "abstract_en": "This research designs and implements an intelligent image recognition system.",
        "keywords_cn": "深度学习；图像识别；卷积神经网络",
        "keywords_en": "Deep Learning; Image Recognition; CNN",
        "chapters": [
            {
                "title": "第一章 绪论",
                "sections": [
                    {"title": "1.1 研究背景", "content": "图像识别是计算机视觉领域的核心任务..."},
                    {"title": "1.2 研究目的", "content": "设计高效准确的图像识别系统..."}
                ]
            },
            {
                "title": "第二章 相关技术",
                "sections": [
                    {"title": "2.1 卷积神经网络", "content": "CNN的基本结构包括卷积层、池化层..."},
                    {"title": "2.2 注意力机制", "content": "注意力机制让模型关注重要信息..."}
                ]
            }
        ],
        "conclusion": "本研究成功设计并实现了基于深度学习的图像识别系统",
        "references": [
            "[1] LeCun Y, Bengio Y, Hinton G. Deep learning[J]. Nature, 2015(521):436-444.",
            "[2] He K, Zhang X, Ren S, et al. Deep residual learning[C]//CVPR, 2016:770-778."
        ],
        "acknowledgments": "感谢导师的悉心指导和帮助"
    }

    # Generate report
    output_path = generator.generate(
        report_type="graduation",
        title="基于深度学习的智能图像识别系统设计与实现",
        title_en="Design and Implementation of Intelligent Image Recognition System",
        student_info=student_info,
        content=content,
        output_file="graduation_thesis.docx",
        date="2026年6月"
    )

    print(f"Graduation thesis created: {output_path}")
    return output_path


def main():
    """Main function to demonstrate all report types."""
    print("=" * 60)
    print("CSU Report Generator - Usage Examples")
    print("=" * 60)
    print()

    try:
        # Create experiment report
        print("1. Creating experiment report...")
        create_experiment_report()
        print()

        # Create course report
        print("2. Creating course report...")
        create_course_report()
        print()

        # Create practice report
        print("3. Creating practice report...")
        create_practice_report()
        print()

        # Create graduation thesis
        print("4. Creating graduation thesis...")
        create_graduation_thesis()
        print()

        print("=" * 60)
        print("All reports created successfully!")
        print("=" * 60)
        print()
        print("Generated files:")
        print("  - experiment_report.docx")
        print("  - course_report.docx")
        print("  - practice_report.docx")
        print("  - graduation_thesis.docx")

    except Exception as e:
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()
        return 1

    return 0


if __name__ == '__main__':
    sys.exit(main())
