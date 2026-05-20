# -*- coding: utf-8 -*-
"""
招聘数据分析工具
功能：采集招聘数据，分析薪资、技能、地区分布
作者：D
版本：1.0
"""

import requests
from bs4 import BeautifulSoup
import pandas as pd
import json
import re
import time
from datetime import datetime
import os

class JobAnalyzer:
    """招聘数据分析类"""
    
    def __init__(self, data_file="job_data.xlsx"):
        self.data_file = data_file
        self.headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        }
    
    def crawl_jobs(self, keyword, city="全国", pages=3):
        """
        采集招聘数据（演示用，实际使用需根据具体网站调整）
        
        参数：
        - keyword: 职位关键词
        - city: 城市
        - pages: 采集页数
        """
        jobs = []
        
        print(f"开始采集：{keyword} - {city}")
        print(f"计划采集 {pages} 页数据...")
        
        # 模拟数据（实际使用时替换为真实爬虫代码）
        # 这里展示数据结构
        demo_jobs = self._generate_demo_data(keyword, city, pages * 10)
        jobs.extend(demo_jobs)
        
        print(f"采集完成，共 {len(jobs)} 条数据")
        
        # 保存数据
        df = pd.DataFrame(jobs)
        if os.path.exists(self.data_file):
            existing_df = pd.read_excel(self.data_file)
            df = pd.concat([existing_df, df], ignore_index=True)
        df.to_excel(self.data_file, index=False)
        
        return jobs
    
    def _generate_demo_data(self, keyword, city, count):
        """生成演示数据"""
        import random
        
        jobs = []
        companies = ["阿里巴巴", "腾讯", "字节跳动", "美团", "京东", "小米", "华为", "百度", "网易", "滴滴"]
        educations = ["本科", "硕士", "大专", "本科及以上", "硕士及以上"]
        experiences = ["1-3年", "3-5年", "5-10年", "应届生", "不限"]
        
        salary_ranges = {
            "Python": [(15, 25), (20, 35), (25, 45), (30, 50)],
            "Java": [(15, 25), (18, 30), (25, 40), (30, 50)],
            "前端": [(12, 20), (15, 25), (20, 35), (25, 40)],
            "数据分析": [(10, 18), (15, 25), (20, 35), (25, 45)],
        }
        
        salary_range = salary_ranges.get(keyword, [(10, 20), (15, 25), (20, 35), (25, 40)])
        
        for i in range(count):
            min_sal, max_sal = random.choice(salary_range)
            job = {
                '职位名称': f"{keyword}工程师",
                '公司名称': random.choice(companies),
                '薪资范围': f"{min_sal}-{max_sal}K",
                '最低薪资': min_sal,
                '最高薪资': max_sal,
                '平均薪资': (min_sal + max_sal) / 2,
                '工作地点': city if city != "全国" else random.choice(["北京", "上海", "深圳", "杭州", "广州"]),
                '学历要求': random.choice(educations),
                '经验要求': random.choice(experiences),
                '职位标签': random.choice(["五险一金", "年终奖", "股票期权", "弹性工作", "远程办公"]),
                '采集时间': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                '关键词': keyword
            }
            jobs.append(job)
        
        return jobs
    
    def analyze_salary(self, keyword=None):
        """分析薪资分布"""
        if not os.path.exists(self.data_file):
            return None
        
        df = pd.read_excel(self.data_file)
        
        if keyword:
            df = df[df['关键词'] == keyword]
        
        if df.empty:
            return None
        
        analysis = {
            '平均薪资': df['平均薪资'].mean(),
            '最低薪资': df['最低薪资'].min(),
            '最高薪资': df['最高薪资'].max(),
            '中位数薪资': df['平均薪资'].median(),
            '薪资分布': {
                '10K以下': len(df[df['平均薪资'] < 10]),
                '10-20K': len(df[(df['平均薪资'] >= 10) & (df['平均薪资'] < 20)]),
                '20-30K': len(df[(df['平均薪资'] >= 20) & (df['平均薪资'] < 30)]),
                '30-50K': len(df[(df['平均薪资'] >= 30) & (df['平均薪资'] < 50)]),
                '50K以上': len(df[df['平均薪资'] >= 50])
            }
        }
        
        return analysis
    
    def analyze_location(self, keyword=None):
        """分析地区分布"""
        if not os.path.exists(self.data_file):
            return None
        
        df = pd.read_excel(self.data_file)
        
        if keyword:
            df = df[df['关键词'] == keyword]
        
        if df.empty:
            return None
        
        location_count = df['工作地点'].value_counts().to_dict()
        
        return location_count
    
    def analyze_education(self, keyword=None):
        """分析学历要求"""
        if not os.path.exists(self.data_file):
            return None
        
        df = pd.read_excel(self.data_file)
        
        if keyword:
            df = df[df['关键词'] == keyword]
        
        if df.empty:
            return None
        
        education_count = df['学历要求'].value_counts().to_dict()
        
        return education_count
    
    def analyze_experience(self, keyword=None):
        """分析经验要求"""
        if not os.path.exists(self.data_file):
            return None
        
        df = pd.read_excel(self.data_file)
        
        if keyword:
            df = df[df['关键词'] == keyword]
        
        if df.empty:
            return None
        
        experience_count = df['经验要求'].value_counts().to_dict()
        
        return experience_count
    
    def generate_report(self, keyword=None):
        """生成完整分析报告"""
        print("\n" + "=" * 60)
        print("招聘数据分析报告")
        print("=" * 60)
        
        # 薪资分析
        print("\n【薪资分析】")
        salary_analysis = self.analyze_salary(keyword)
        if salary_analysis:
            print(f"  平均薪资：{salary_analysis['平均薪资']:.1f}K")
            print(f"  最低薪资：{salary_analysis['最低薪资']}K")
            print(f"  最高薪资：{salary_analysis['最高薪资']}K")
            print(f"  中位数薪资：{salary_analysis['中位数薪资']:.1f}K")
            print("\n  薪资分布：")
            for range_name, count in salary_analysis['薪资分布'].items():
                print(f"    {range_name}: {count} 个职位")
        else:
            print("  暂无数据")
        
        # 地区分析
        print("\n【地区分布】")
        location_analysis = self.analyze_location(keyword)
        if location_analysis:
            sorted_locations = sorted(location_analysis.items(), key=lambda x: x[1], reverse=True)
            for location, count in sorted_locations[:5]:
                print(f"  {location}: {count} 个职位")
        else:
            print("  暂无数据")
        
        # 学历分析
        print("\n【学历要求】")
        education_analysis = self.analyze_education(keyword)
        if education_analysis:
            sorted_education = sorted(education_analysis.items(), key=lambda x: x[1], reverse=True)
            for education, count in sorted_education:
                print(f"  {education}: {count} 个职位")
        else:
            print("  暂无数据")
        
        # 经验分析
        print("\n【经验要求】")
        experience_analysis = self.analyze_experience(keyword)
        if experience_analysis:
            sorted_experience = sorted(experience_analysis.items(), key=lambda x: x[1], reverse=True)
            for experience, count in sorted_experience:
                print(f"  {experience}: {count} 个职位")
        else:
            print("  暂无数据")
        
        print("\n" + "=" * 60)


def main():
    """主函数"""
    print("=" * 60)
    print("招聘数据分析工具 v1.0")
    print("=" * 60)
    
    analyzer = JobAnalyzer()
    
    while True:
        print("\n请选择操作：")
        print("1. 采集招聘数据")
        print("2. 分析薪资分布")
        print("3. 分析地区分布")
        print("4. 生成完整报告")
        print("5. 导出Excel报告")
        print("0. 退出")
        
        choice = input("\n请输入选项：").strip()
        
        if choice == '1':
            keyword = input("请输入职位关键词（如Python、Java）：").strip()
            city = input("请输入城市（默认全国）：").strip() or "全国"
            pages = input("请输入采集页数（默认3页）：").strip()
            pages = int(pages) if pages else 3
            
            analyzer.crawl_jobs(keyword, city, pages)
        
        elif choice == '2':
            keyword = input("请输入职位关键词（可选，直接回车查看全部）：").strip()
            salary_analysis = analyzer.analyze_salary(keyword if keyword else None)
            
            if salary_analysis:
                print(f"\n薪资分析结果：")
                print(f"  平均薪资：{salary_analysis['平均薪资']:.1f}K")
                print(f"  薪资范围：{salary_analysis['最低薪资']}K - {salary_analysis['最高薪资']}K")
            else:
                print("\n暂无数据，请先采集数据")
        
        elif choice == '3':
            keyword = input("请输入职位关键词（可选，直接回车查看全部）：").strip()
            location_analysis = analyzer.analyze_location(keyword if keyword else None)
            
            if location_analysis:
                print(f"\n地区分布：")
                sorted_locations = sorted(location_analysis.items(), key=lambda x: x[1], reverse=True)
                for location, count in sorted_locations:
                    print(f"  {location}: {count} 个职位")
            else:
                print("\n暂无数据，请先采集数据")
        
        elif choice == '4':
            keyword = input("请输入职位关键词（可选，直接回车查看全部）：").strip()
            analyzer.generate_report(keyword if keyword else None)
        
        elif choice == '5':
            print("\n数据已保存到 job_data.xlsx")
        
        elif choice == '0':
            print("\n感谢使用，再见！")
            break
        
        else:
            print("\n无效选项，请重新输入")


if __name__ == "__main__":
    main()
