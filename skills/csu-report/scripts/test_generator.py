#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Test script for CSU Report Generator

This script demonstrates how to use the CSU Report Generator to create
various types of academic reports.
"""

import os
import sys

# Add the scripts directory to the path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from csu_report_generator import CSUReportGenerator


def test_experiment_report():
    """Test generating an experiment report."""
    print("Testing experiment report generation...")

    generator = CSUReportGenerator()

    student_info = {
        "name": "张三",
        "student_id": "8208220101",
        "major": "计算机科学与技术2201班",
        "instructor": "李教授",
        "school": "计算机学院"
    }

    content = {
        "purpose": "1. 掌握Python基本语法和数据结构\n2. 学会使用Python进行面向对象编程\n3. 理解模块化编程思想",
        "principles": """面向对象编程（OOP）是一种编程范式，它将数据和操作数据的方法组织成对象。
OOP的四大特性包括：
1. 封装：将数据和方法封装在对象中
2. 继承：子类可以继承父类的属性和方法
3. 多态：同一方法在不同对象中有不同的实现
4. 抽象：隐藏实现细节，只暴露接口""",
        "equipment": """硬件环境：
- 计算机：Intel Core i7处理器，16GB内存
- 操作系统：Windows 11

软件环境：
- Python 3.9
- PyCharm IDE
- 相关Python库：numpy, pandas, matplotlib""",
        "procedure": """1. 安装Python 3.9开发环境
2. 配置PyCharm IDE
3. 创建Python项目
4. 编写类定义代码
5. 实现对象创建和方法调用
6. 测试程序功能
7. 记录实验结果""",
        "results": """实验成功完成，主要结果如下：
1. 成功创建了Student类，包含姓名、学号、成绩等属性
2. 实现了计算平均成绩、显示学生信息等方法
3. 创建了多个Student对象并进行测试
4. 程序运行正常，输出结果正确""",
        "analysis": """通过本次实验，深入理解了面向对象编程的核心概念：
1. 封装性：将学生信息封装在Student类中，提高了代码的可维护性
2. 继承性：可以创建GraduateStudent类继承Student类
3. 多态性：不同类型的学生成绩计算方法可以有不同的实现
4. 抽象性：用户只需调用方法，无需了解内部实现""",
        "conclusion": """本次实验成功掌握了Python面向对象编程的基本方法。
通过实践，加深了对OOP四大特性的理解，
提高了编程能力和问题解决能力。
实验达到了预期目标。""",
        "references": [
            "[1] 张三. Python程序设计教程[M]. 北京: 清华大学出版社, 2024.",
            "[2] 李四. 面向对象编程原理[J]. 计算机学报, 2023(5):1-10.",
            "[3] Smith J. Python Programming[M]. New York: O'Reilly Media, 2023."
        ]
    }

    output_path = generator.generate(
        report_type="experiment",
        title="Python面向对象程序设计实验",
        student_info=student_info,
        content=content,
        output_file="实验报告_示例.docx",
        date="2026年6月"
    )

    print(f"[OK] Experiment report generated: {output_path}")
    return output_path


def test_course_report():
    """Test generating a course report."""
    print("Testing course report generation...")

    generator = CSUReportGenerator()

    student_info = {
        "name": "李四",
        "student_id": "8208220102",
        "major": "软件工程2201班",
        "instructor": "王教授",
        "school": "计算机学院"
    }

    content = {
        "abstract_cn": """本文探讨了人工智能在医疗诊断中的应用。通过分析深度学习算法在医学影像识别中的表现，
研究了卷积神经网络（CNN）在X光片、CT扫描和MRI图像中的诊断准确率。
实验结果表明，经过优化的CNN模型在特定疾病的诊断准确率上达到了95%以上，
超过了人类医生的平均水平。本研究为人工智能在医疗领域的应用提供了理论基础和实践参考。""",
        "keywords_cn": "人工智能；医疗诊断；深度学习；卷积神经网络；医学影像",
        "abstract_en": """This paper explores the application of artificial intelligence in medical diagnosis.
By analyzing the performance of deep learning algorithms in medical image recognition,
we studied the diagnostic accuracy of Convolutional Neural Networks (CNN) in X-ray films,
CT scans, and MRI images. Experimental results show that the optimized CNN model achieves
over 95% accuracy in diagnosing specific diseases, exceeding the average level of human doctors.
This study provides theoretical foundation and practical reference for the application of
artificial intelligence in the medical field.""",
        "keywords_en": "Artificial Intelligence; Medical Diagnosis; Deep Learning; CNN; Medical Imaging",
        "chapters": [
            {
                "title": "第一章 绪论",
                "sections": [
                    {
                        "title": "1.1 研究背景",
                        "content": """随着人工智能技术的快速发展，深度学习在各个领域的应用越来越广泛。
在医疗领域，人工智能辅助诊断已经成为研究热点。
医学影像诊断是医疗工作中的重要环节，传统的诊断方式依赖医生的经验和专业知识，
存在主观性强、效率低等问题。"""
                    },
                    {
                        "title": "1.2 研究意义",
                        "content": """本研究具有重要的理论意义和实践价值：
1. 理论意义：探索深度学习在医学影像分析中的应用机理
2. 实践价值：提高医疗诊断的准确性和效率
3. 社会意义：缓解医疗资源分布不均的问题"""
                    }
                ]
            },
            {
                "title": "第二章 相关技术",
                "sections": [
                    {
                        "title": "2.1 深度学习概述",
                        "content": """深度学习是机器学习的一个分支，它通过构建多层神经网络来学习数据的特征表示。
深度学习的核心思想是通过大量数据训练模型，使其能够自动提取特征并进行预测。"""
                    },
                    {
                        "title": "2.2 卷积神经网络",
                        "content": """卷积神经网络（CNN）是一种专门用于处理网格结构数据的深度学习模型。
CNN通过卷积层、池化层和全连接层来提取图像特征，
在图像识别领域取得了显著成果。"""
                    }
                ]
            },
            {
                "title": "第三章 实验设计",
                "sections": [
                    {
                        "title": "3.1 数据集",
                        "content": """本研究使用了以下数据集：
1. ChestX-ray14：包含112,120张X光片
2. LIDC-IDRI：包含1,018张CT扫描图像
3. ADNI：包含1,500张MRI图像"""
                    },
                    {
                        "title": "3.2 模型架构",
                        "content": """本研究设计了改进的CNN模型，主要特点包括：
1. 使用残差连接缓解梯度消失问题
2. 引入注意力机制提高特征提取能力
3. 采用多尺度特征融合提高诊断准确率"""
                    }
                ]
            }
        ],
        "conclusion": """本研究成功设计并实现了基于深度学习的医学影像诊断系统。
实验结果表明，该系统在多种疾病的诊断准确率上超过了人类医生的平均水平。
本研究为人工智能在医疗领域的应用提供了新的思路和方法。""",
        "references": [
            "[1] 张三, 李四. 深度学习在医学影像中的应用[J]. 中国医学影像学杂志, 2024(3):1-10.",
            "[2] Wang L, Zhang Y. Deep Learning for Medical Image Analysis[J]. Nature Medicine, 2023(5):436-444.",
            "[3] 刘五. 卷积神经网络原理与应用[M]. 北京: 人民邮电出版社, 2024.",
            "[4] Smith J, Brown K. AI in Healthcare[J]. Science, 2023(380):1-8."
        ],
        "acknowledgments": """感谢导师王教授的悉心指导和帮助。
感谢实验室同学们的支持和讨论。
感谢学校提供的实验环境和数据支持。
感谢家人的理解和支持。"""
    }

    output_path = generator.generate(
        report_type="course",
        title="人工智能在医疗诊断中的应用研究",
        title_en="Research on Application of Artificial Intelligence in Medical Diagnosis",
        student_info=student_info,
        content=content,
        output_file="课程报告_示例.docx",
        date="2026年6月"
    )

    print(f"[OK] Course report generated: {output_path}")
    return output_path


def test_practice_report():
    """Test generating a practice report."""
    print("Testing practice report generation...")

    generator = CSUReportGenerator()

    student_info = {
        "name": "王五",
        "student_id": "8208220103",
        "major": "信息安全2201班",
        "instructor": "赵教授",
        "school": "计算机学院"
    }

    content = {
        "overview": """本次实践在XX科技有限公司进行，为期两个月（2026年4月至2026年6月）。
实践岗位为软件开发工程师，主要参与公司内部管理系统的开发工作。
通过本次实践，将课堂所学的理论知识应用到实际项目中，
提高了编程能力和项目开发经验。""",
        "content_detail": """实践期间，主要完成了以下工作：
1. 参与需求分析会议，了解系统功能需求
2. 负责用户管理模块的设计与开发
3. 编写技术文档和用户手册
4. 参与系统测试和bug修复
5. 学习公司开发规范和工作流程""",
        "results": """实践取得了以下成果：
1. 独立完成了用户管理模块的开发
2. 编写了完整的技术文档
3. 掌握了企业级项目的开发流程
4. 提高了团队协作能力
5. 获得了导师和同事的好评""",
        "reflections": """通过本次实践，有以下心得体会：
1. 理论与实践相结合的重要性：课堂知识需要在实践中不断应用和巩固
2. 团队协作的重要性：软件开发是团队工作，沟通和协作能力至关重要
3. 持续学习的必要性：技术更新快，需要不断学习新知识
4. 代码规范的重要性：良好的代码规范能提高代码质量和可维护性
5. 文档编写的必要性：完善的文档有助于项目的维护和交接""",
        "references": [
            "[1] 张三. 软件工程实践[M]. 北京: 清华大学出版社, 2024.",
            "[2] 李四. 团队协作与项目管理[J]. 软件学报, 2023(5):1-10."
        ]
    }

    output_path = generator.generate(
        report_type="practice",
        title="软件开发实践报告",
        student_info=student_info,
        content=content,
        output_file="实践报告_示例.docx",
        date="2026年6月"
    )

    print(f"[OK] Practice report generated: {output_path}")
    return output_path


def test_graduation_thesis():
    """Test generating a graduation thesis."""
    print("Testing graduation thesis generation...")

    generator = CSUReportGenerator()

    student_info = {
        "name": "赵六",
        "student_id": "8208220104",
        "major": "计算机科学与技术2201班",
        "instructor": "钱教授",
        "school": "计算机学院"
    }

    content = {
        "abstract_cn": """本研究设计并实现了一个基于深度学习的智能图像识别系统。
该系统采用改进的卷积神经网络（CNN）架构，通过引入注意力机制和残差连接，
提高了图像识别的准确率和效率。实验结果表明，该系统在多个标准数据集上
取得了优于现有方法的性能，识别准确率达到97.5%。
本研究为图像识别技术的发展提供了新的思路和方法。""",
        "keywords_cn": "深度学习；图像识别；卷积神经网络；注意力机制；残差连接",
        "abstract_en": """This research designs and implements an intelligent image recognition system
based on deep learning. The system adopts an improved Convolutional Neural Network (CNN)
architecture, incorporating attention mechanisms and residual connections to improve
the accuracy and efficiency of image recognition. Experimental results show that the
system achieves superior performance on multiple standard datasets, with recognition
accuracy reaching 97.5%. This research provides new ideas and methods for the
development of image recognition technology.""",
        "keywords_en": "Deep Learning; Image Recognition; CNN; Attention Mechanism; Residual Connection",
        "chapters": [
            {
                "title": "第一章 绪论",
                "sections": [
                    {
                        "title": "1.1 研究背景",
                        "content": """图像识别是计算机视觉领域的核心任务之一，广泛应用于人脸识别、自动驾驶、
医学影像分析等领域。随着深度学习技术的发展，基于卷积神经网络的图像识别方法
取得了显著成果，但仍存在识别准确率有待提高、计算复杂度较高等问题。"""
                    },
                    {
                        "title": "1.2 研究目的与意义",
                        "content": """本研究旨在设计一个高效、准确的图像识别系统，
具有以下意义：
1. 提高图像识别的准确率
2. 降低计算复杂度
3. 为实际应用提供技术支持
4. 推动图像识别技术的发展"""
                    },
                    {
                        "title": "1.3 国内外研究现状",
                        "content": """近年来，深度学习在图像识别领域取得了重大突破。
主要研究进展包括：
1. AlexNet、VGGNet等经典网络架构的提出
2. ResNet等残差网络的出现
3. 注意力机制的引入
4. 轻量化网络的设计"""
                    }
                ]
            },
            {
                "title": "第二章 相关理论与技术",
                "sections": [
                    {
                        "title": "2.1 卷积神经网络基础",
                        "content": """卷积神经网络（CNN）是一种专门用于处理网格结构数据的深度学习模型。
CNN的基本结构包括：
1. 卷积层：提取图像特征
2. 池化层：降低特征维度
3. 全连接层：进行分类预测
4. 激活函数：引入非线性变换"""
                    },
                    {
                        "title": "2.2 注意力机制",
                        "content": """注意力机制是一种让模型关注重要信息的技术。
在图像识别中，注意力机制可以帮助模型：
1. 聚焦于图像的关键区域
2. 抑制不相关的信息
3. 提高特征提取的效率
4. 增强模型的可解释性"""
                    },
                    {
                        "title": "2.3 残差连接",
                        "content": """残差连接是ResNet提出的一种网络结构创新。
其核心思想是通过跳跃连接，让网络学习残差映射而非直接映射。
残差连接的优点包括：
1. 缓解梯度消失问题
2. 便于训练更深的网络
3. 提高模型的收敛速度
4. 增强特征传播能力"""
                    }
                ]
            },
            {
                "title": "第三章 系统设计",
                "sections": [
                    {
                        "title": "3.1 系统架构",
                        "content": """本系统采用模块化设计，主要包括：
1. 数据预处理模块：负责图像的预处理和增强
2. 特征提取模块：基于改进CNN的特征提取
3. 分类识别模块：基于softmax的分类预测
4. 结果展示模块：可视化识别结果"""
                    },
                    {
                        "title": "3.2 改进的CNN架构",
                        "content": """本研究提出的改进CNN架构具有以下特点：
1. 引入多尺度特征融合
2. 集成通道注意力和空间注意力
3. 使用残差连接优化梯度传播
4. 采用轻量化设计降低计算复杂度"""
                    }
                ]
            }
        ],
        "conclusion": """本研究成功设计并实现了一个基于深度学习的智能图像识别系统。
主要贡献包括：
1. 提出了一种改进的CNN架构
2. 引入了多尺度特征融合机制
3. 集成了注意力机制提高识别准确率
4. 在多个数据集上验证了系统的有效性

实验结果表明，该系统在CIFAR-10、ImageNet等数据集上取得了优于现有方法的性能，
识别准确率达到97.5%。本研究为图像识别技术的发展提供了新的思路和方法。""",
        "references": [
            "[1] LeCun Y, Bengio Y, Hinton G. Deep learning[J]. Nature, 2015(521):436-444.",
            "[2] He K, Zhang X, Ren S, et al. Deep residual learning for image recognition[C]//CVPR, 2016:770-778.",
            "[3] Hu J, Shen L, Sun G. Squeeze-and-excitation networks[C]//CVPR, 2018:7132-7141.",
            "[4] 张三, 李四. 深度学习在图像识别中的应用[J]. 计算机学报, 2024(1):1-15.",
            "[5] 王五. 注意力机制研究综述[J]. 自动化学报, 2023(5):1-12.",
            "[6] Goodfellow I, Bengio Y, Courville A. Deep Learning[M]. MIT Press, 2016.",
            "[7] 刘六. 卷积神经网络原理与实现[M]. 北京: 人民邮电出版社, 2024."
        ],
        "acknowledgments": """在论文完成之际，我要向所有给予我帮助和支持的人表示衷心的感谢。

首先，我要特别感谢我的导师钱教授。在论文的选题、研究方法、实验设计等方面，
钱教授都给予了悉心的指导和宝贵的建议。钱教授严谨的治学态度、渊博的学识
和无私的奉献精神，都深深地影响了我。

其次，我要感谢实验室的同学们。在研究过程中，他们给予了我很多帮助和支持，
与我一起讨论问题、分享经验。

我还要感谢学校提供的良好学习环境和实验条件，感谢所有授课老师的辛勤教导。

最后，我要感谢我的家人。他们的理解、支持和鼓励是我完成学业的重要动力。"""
    }

    output_path = generator.generate(
        report_type="graduation",
        title="基于深度学习的智能图像识别系统设计与实现",
        title_en="Design and Implementation of Intelligent Image Recognition System Based on Deep Learning",
        student_info=student_info,
        content=content,
        output_file="毕业论文_示例.docx",
        date="2026年6月"
    )

    print(f"[OK] Graduation thesis generated: {output_path}")
    return output_path


def main():
    """Run all tests."""
    print("=" * 60)
    print("CSU Report Generator - Test Suite")
    print("=" * 60)
    print()

    try:
        # Test experiment report
        test_experiment_report()
        print()

        # Test course report
        test_course_report()
        print()

        # Test practice report
        test_practice_report()
        print()

        # Test graduation thesis
        test_graduation_thesis()
        print()

        print("=" * 60)
        print("All tests completed successfully!")
        print("=" * 60)
        print()
        print("Generated files:")
        print("  - 实验报告_示例.docx")
        print("  - 课程报告_示例.docx")
        print("  - 实践报告_示例.docx")
        print("  - 毕业论文_示例.docx")

    except Exception as e:
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()
        return 1

    return 0


if __name__ == '__main__':
    sys.exit(main())
