import json
import pandas as pd
from constraint import Problem
import random
from datetime import datetime
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from collections import defaultdict
import math

class FiveYearTimetableGenerator:
    def __init__(self):
        self.problem = Problem()
        self.timeslots = []
        self.courses = {}
        self.instructors = []
        self.rooms = []
        self.sections = {}
        self.solution = {}
        
        # تتبع الموارد المستخدمة
        self.used_resources = {
            'instructor_timeslots': set(),
            'room_timeslots': set(),
            'section_timeslots': set(),
            'instructor_daily_slots': defaultdict(set)
        }
        
        # تتبع الفجوات بين الحصص
        self.gaps_between_classes = 0
        self.early_slots_score = 0
        
        # توليد ألوان فريدة لكل مادة
        self.course_colors = self._generate_unique_colors(50)  # 50 لون فريد
        
    def _generate_unique_colors(self, num_colors):
        """توليد ألوان فريدة لكل مادة"""
        colors = []
        for i in range(num_colors):
            # استخدام توزيع منتظم في مساحة الألوان
            hue = i / num_colors
            saturation = 0.7 + 0.3 * (i % 3) / 2
            lightness = 0.6 + 0.2 * (i % 2)
            
            # تحويل HSL إلى RGB ثم إلى HEX
            r, g, b = self._hsl_to_rgb(hue, saturation, lightness)
            hex_color = f"{int(r*255):02X}{int(g*255):02X}{int(b*255):02X}"
            colors.append(hex_color)
        
        return colors
    
    def _hsl_to_rgb(self, h, s, l):
        """تحويل من HSL إلى RGB"""
        def hue_to_rgb(p, q, t):
            if t < 0: t += 1
            if t > 1: t -= 1
            if t < 1/6: return p + (q - p) * 6 * t
            if t < 1/2: return q
            if t < 2/3: return p + (q - p) * (2/3 - t) * 6
            return p
        
        if s == 0:
            r = g = b = l
        else:
            q = l * (1 + s) if l < 0.5 else l + s - l * s
            p = 2 * l - q
            r = hue_to_rgb(p, q, h + 1/3)
            g = hue_to_rgb(p, q, h)
            b = hue_to_rgb(p, q, h - 1/3)
        
        return r, g, b
    
    def load_timeslots(self, filename="timeslots1.json"):
        """تحميل أوقات الحصص من ملف JSON"""
        with open(filename, 'r', encoding='utf-8') as f:
            self.timeslots = json.load(f)
        print(f"✅ تم تحميل {len(self.timeslots)} حصة")
        return self.timeslots
    
    def generate_five_year_structure(self):
        """إنشاء هيكل الخمس سنوات مع التخصصات"""
        
        # السنوات الدراسية
        self.years = {
            1: {"name": "السنة الأولى", "sections": 12, "groups": 3, "type": "general"},
            2: {"name": "السنة الثانية", "sections": 9, "groups": 3, "type": "general"},
            3: {"name": "السنة الثالثة", "sections": 9, "groups": 3, "type": "specialization"},
            4: {"name": "السنة الرابعة", "sections": 9, "groups": 3, "type": "specialization"},
            5: {"name": "السنة الخامسة", "sections": 9, "groups": 3, "type": "specialization"}
        }
        
        # تخصصات السنوات الأخيرة
        self.specializations = {
            'AI': 'الذكاء الاصطناعي',
            'Cyber Security': 'الأمن السيبراني', 
            'Bio Informatics': 'المعلوماتية الحيوية',
            'Computer Science': 'علوم الحاسب'
        }
        
        # المواد لكل سنة
        self.year_courses = {
            # السنة الأولى (مواد عامة)
            1: [
                # كورسات نظرية
                {'CourseID': 'MATH101', 'CourseName': 'Calculus I', 'Type': 'Lecture', 'Credits': 3, 
                 'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                
                {'CourseID': 'PHYS101', 'CourseName': 'Physics I', 'Type': 'Lecture', 'Credits': 3, 
                 'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                
                {'CourseID': 'CS101', 'CourseName': 'Programming I', 'Type': 'Lecture', 'Credits': 3, 
                 'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                
                {'CourseID': 'CS102', 'CourseName': 'Discrete Math', 'Type': 'Lecture', 'Credits': 3, 
                 'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                
                {'CourseID': 'CS103', 'CourseName': 'Computer Fundamentals', 'Type': 'Lecture', 'Credits': 3, 
                 'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                
                # معامل
                {'CourseID': 'CS101L', 'CourseName': 'Programming Lab', 'Type': 'Lab', 'Credits': 1, 
                 'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': False},
                
                {'CourseID': 'PHYS101L', 'CourseName': 'Physics Lab', 'Type': 'Lab', 'Credits': 1, 
                 'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': False}
            ],
            
            # السنة الثانية (مواد عامة متقدمة)
            2: [
                {'CourseID': 'MATH201', 'CourseName': 'Calculus II', 'Type': 'Lecture', 'Credits': 3, 
                 'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                
                {'CourseID': 'CS201', 'CourseName': 'Data Structures', 'Type': 'Lecture', 'Credits': 3, 
                 'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                
                {'CourseID': 'CS202', 'CourseName': 'Algorithms', 'Type': 'Lecture', 'Credits': 3, 
                 'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                
                {'CourseID': 'CS203', 'CourseName': 'Database Systems', 'Type': 'Lecture', 'Credits': 3, 
                 'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                
                {'CourseID': 'CS201L', 'CourseName': 'Data Structures Lab', 'Type': 'Lab', 'Credits': 1, 
                 'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': False},
                
                {'CourseID': 'CS203L', 'CourseName': 'Database Lab', 'Type': 'Lab', 'Credits': 1, 
                 'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': False}
            ],
            
            # السنة الثالثة (تخصصات)
            3: {
                'AI': [
                    {'CourseID': 'AI301', 'CourseName': 'Machine Learning', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'AI302', 'CourseName': 'Neural Networks', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'AI301L', 'CourseName': 'ML Lab', 'Type': 'Lab', 'Credits': 1, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': False}
                ],
                'Cyber Security': [
                    {'CourseID': 'CSEC301', 'CourseName': 'Network Security', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'CSEC302', 'CourseName': 'Cryptography', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'CSEC301L', 'CourseName': 'Security Lab', 'Type': 'Lab', 'Credits': 1, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': False}
                ],
                'Bio Informatics': [
                    {'CourseID': 'BIO301', 'CourseName': 'Bioinformatics Algorithms', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'BIO302', 'CourseName': 'Genomic Data Analysis', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'BIO301L', 'CourseName': 'Bioinformatics Lab', 'Type': 'Lab', 'Credits': 1, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': False}
                ],
                'Computer Science': [
                    {'CourseID': 'CSCI301', 'CourseName': 'Advanced Algorithms', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'CSCI302', 'CourseName': 'Operating Systems', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'CSCI301L', 'CourseName': 'OS Lab', 'Type': 'Lab', 'Credits': 1, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': False}
                ]
            },
            
            # السنة الرابعة (تخصصات متقدمة)
            4: {
                'AI': [
                    {'CourseID': 'AI401', 'CourseName': 'Deep Learning', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'AI402', 'CourseName': 'Natural Language Processing', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'AI401L', 'CourseName': 'NLP Lab', 'Type': 'Lab', 'Credits': 1, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': False}
                ],
                'Cyber Security': [
                    {'CourseID': 'CSEC401', 'CourseName': 'Digital Forensics', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'CSEC402', 'CourseName': 'Ethical Hacking', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'CSEC401L', 'CourseName': 'Forensics Lab', 'Type': 'Lab', 'Credits': 1, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': False}
                ],
                'Bio Informatics': [
                    {'CourseID': 'BIO401', 'CourseName': 'Structural Bioinformatics', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'BIO402', 'CourseName': 'Drug Discovery', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'BIO401L', 'CourseName': 'Drug Design Lab', 'Type': 'Lab', 'Credits': 1, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': False}
                ],
                'Computer Science': [
                    {'CourseID': 'CSCI401', 'CourseName': 'Distributed Systems', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'CSCI402', 'CourseName': 'Cloud Computing', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'CSCI401L', 'CourseName': 'Cloud Lab', 'Type': 'Lab', 'Credits': 1, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': False}
                ]
            },
            
            # السنة الخامسة (مشاريع تخرج)
            5: {
                'AI': [
                    {'CourseID': 'AI501', 'CourseName': 'AI Project I', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'AI502', 'CourseName': 'AI Project II', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'AI501L', 'CourseName': 'Project Lab', 'Type': 'Lab', 'Credits': 1, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': False}
                ],
                'Cyber Security': [
                    {'CourseID': 'CSEC501', 'CourseName': 'Security Project I', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'CSEC502', 'CourseName': 'Security Project II', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'CSEC501L', 'CourseName': 'Project Lab', 'Type': 'Lab', 'Credits': 1, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': False}
                ],
                'Bio Informatics': [
                    {'CourseID': 'BIO501', 'CourseName': 'Bioinformatics Project I', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'BIO502', 'CourseName': 'Bioinformatics Project II', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'BIO501L', 'CourseName': 'Project Lab', 'Type': 'Lab', 'Credits': 1, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': False}
                ],
                'Computer Science': [
                    {'CourseID': 'CSCI501', 'CourseName': 'Software Engineering Project I', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'CSCI502', 'CourseName': 'Software Engineering Project II', 'Type': 'Lecture', 'Credits': 3, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': True},
                    {'CourseID': 'CSCI501L', 'CourseName': 'Project Lab', 'Type': 'Lab', 'Credits': 1, 
                     'HoursPerWeek': 3, 'SessionsNeeded': 1, 'TutorialNeeded': False}
                ]
            }
        }
        
        # تعيين ألوان فريدة لكل مادة
        color_index = 0
        for year, year_data in self.year_courses.items():
            if year <= 2:  # السنوات العامة
                for course in year_data:
                    course['Color'] = self.course_colors[color_index % len(self.course_colors)]
                    color_index += 1
            else:  # السنوات المتخصصة
                for specialization, spec_courses in year_data.items():
                    for course in spec_courses:
                        course['Color'] = self.course_colors[color_index % len(self.course_colors)]
                        color_index += 1
        
        # إنشاء جميع الكورسات
        self.courses = {}
        for year, year_data in self.year_courses.items():
            if year <= 2:  # السنوات العامة
                for course in year_data:
                    self.courses[course['CourseID']] = course
            else:  # السنوات المتخصصة
                for specialization, spec_courses in year_data.items():
                    for course in spec_courses:
                        self.courses[course['CourseID']] = course
        
        # الأساتذة
        self.instructors = [
            {'InstructorID': 'INS1', 'Name': 'Dr. Ahmed Ali', 
             'QualifiedCourses': ['MATH101', 'MATH201'], 
             'PreferredSlots': ['morning'], 'UnavailableSlots': []},
            
            {'InstructorID': 'INS2', 'Name': 'Dr. Mohamed Samy', 
             'QualifiedCourses': ['PHYS101', 'PHYS101L'], 
             'PreferredSlots': ['morning'], 'UnavailableSlots': ['Thursday']},
            
            {'InstructorID': 'INS3', 'Name': 'Dr. Sara Mohamed', 
             'QualifiedCourses': ['CS101', 'CS102', 'CS103'], 
             'PreferredSlots': ['midday'], 'UnavailableSlots': ['Monday']},
            
            {'InstructorID': 'INS4', 'Name': 'Dr. Khaled Hassan', 
             'QualifiedCourses': ['CS201', 'CS202', 'CS203'], 
             'PreferredSlots': ['midday'], 'UnavailableSlots': []},
            
            {'InstructorID': 'INS5', 'Name': 'Dr. Rania Mostafa', 
             'QualifiedCourses': ['CS101L', 'CS201L', 'CS203L'], 
             'PreferredSlots': ['afternoon'], 'UnavailableSlots': ['Sunday']},
            
            {'InstructorID': 'INS6', 'Name': 'Dr. Hany Mahmoud', 
             'QualifiedCourses': ['AI301', 'AI302', 'AI401', 'AI402'], 
             'PreferredSlots': ['morning'], 'UnavailableSlots': []},
            
            {'InstructorID': 'INS7', 'Name': 'Dr. Nadia Kamal', 
             'QualifiedCourses': ['CSEC301', 'CSEC302', 'CSEC401', 'CSEC402'], 
             'PreferredSlots': ['midday'], 'UnavailableSlots': []},
            
            {'InstructorID': 'INS8', 'Name': 'Dr. Omar Farouk', 
             'QualifiedCourses': ['BIO301', 'BIO302', 'BIO401', 'BIO402'], 
             'PreferredSlots': ['afternoon'], 'UnavailableSlots': []},
            
            {'InstructorID': 'INS9', 'Name': 'Dr. Lamia Said', 
             'QualifiedCourses': ['CSCI301', 'CSCI302', 'CSCI401', 'CSCI402'], 
             'PreferredSlots': ['morning'], 'UnavailableSlots': []}
        ]
        
        # القاعات - محدثة لتتناسب مع المتطلبات
        self.rooms = [
            # قاعات محاضرات كبيرة (لليكتشر)
            {'RoomID': 'R101', 'Type': 'Lecture', 'Capacity': 60, 'Location': 'Building_A'},
            {'RoomID': 'R102', 'Type': 'Lecture', 'Capacity': 60, 'Location': 'Building_A'},
            {'RoomID': 'R103', 'Type': 'Lecture', 'Capacity': 50, 'Location': 'Building_B'},
            {'RoomID': 'R104', 'Type': 'Lecture', 'Capacity': 50, 'Location': 'Building_B'},
            {'RoomID': 'R105', 'Type': 'Lecture', 'Capacity': 40, 'Location': 'Building_A'},
            {'RoomID': 'R201', 'Type': 'Lecture', 'Capacity': 60, 'Location': 'Building_C'},
            {'RoomID': 'R202', 'Type': 'Lecture', 'Capacity': 60, 'Location': 'Building_C'},
            
            # معامل صغيرة (25 طالب للاب والتوتوريال)
            {'RoomID': 'LAB1', 'Type': 'Lab', 'Capacity': 25, 'Location': 'Lab_Building'},
            {'RoomID': 'LAB2', 'Type': 'Lab', 'Capacity': 25, 'Location': 'Lab_Building'},
            {'RoomID': 'LAB3', 'Type': 'Lab', 'Capacity': 25, 'Location': 'Lab_Building'},
            {'RoomID': 'LAB4', 'Type': 'Lab', 'Capacity': 25, 'Location': 'Lab_Building'},
            {'RoomID': 'TUT1', 'Type': 'Lab', 'Capacity': 25, 'Location': 'Tutorial_Building'},
            {'RoomID': 'TUT2', 'Type': 'Lab', 'Capacity': 25, 'Location': 'Tutorial_Building'},
            {'RoomID': 'TUT3', 'Type': 'Lab', 'Capacity': 25, 'Location': 'Tutorial_Building'},
            {'RoomID': 'TUT4', 'Type': 'Lab', 'Capacity': 25, 'Location': 'Tutorial_Building'}
        ]
        
        # إنشاء السكاشن لكل سنة
        self.sections = {}
        for year, year_info in self.years.items():
            year_sections = []
            num_sections = year_info["sections"]
            groups_per_section = year_info["groups"]
            
            if year <= 2:  # السنوات العامة
                for i in range(1, num_sections + 1):
                    group_name = chr(64 + ((i-1) // groups_per_section) + 1)  # A, B, C, etc.
                    section_num = ((i-1) % groups_per_section) + 1
                    
                    # سيكشن محاضرة
                    year_sections.append({
                        'SectionID': f'Y{year}-{group_name}{section_num}',
                        'Year': year,
                        'Group': group_name,
                        'Type': 'Lecture',
                        'Courses': [course['CourseID'] for course in self.year_courses[year]],
                        'StudentCount': 30,
                        'Specialization': 'General'
                    })
                    
                    # سيكشن معامل لكل كورس معمل
                    lab_courses = [course['CourseID'] for course in self.year_courses[year] if course['Type'] == 'Lab']
                    for lab_course in lab_courses:
                        year_sections.append({
                            'SectionID': f'Y{year}-{group_name}{section_num}L{lab_course[-1]}',
                            'Year': year,
                            'Group': group_name,
                            'Type': 'Lab',
                            'Courses': [lab_course],
                            'StudentCount': 25,  # 25 طالب للاب
                            'Specialization': 'General'
                        })
                    
                    # سيكشن توتوريال لكل كورس يحتاج توتوريال
                    tutorial_courses = [course['CourseID'] for course in self.year_courses[year] if course.get('TutorialNeeded', False)]
                    for tutorial_course in tutorial_courses:
                        year_sections.append({
                            'SectionID': f'Y{year}-{group_name}{section_num}T{tutorial_course[-1]}',
                            'Year': year,
                            'Group': group_name,
                            'Type': 'Tutorial',
                            'Courses': [tutorial_course],
                            'StudentCount': 25,  # 25 طالب للتوتوريال
                            'Specialization': 'General',
                            'Duration': '45min'
                        })
            else:  # السنوات المتخصصة
                for specialization in self.specializations.keys():
                    for i in range(1, num_sections + 1):
                        group_name = chr(64 + ((i-1) // groups_per_section) + 1)
                        section_num = ((i-1) % groups_per_section) + 1
                        
                        specialization_courses = self.year_courses[year][specialization]
                        
                        # سيكشن محاضرة للتخصص
                        year_sections.append({
                            'SectionID': f'Y{year}-{specialization[:2]}-{group_name}{section_num}',
                            'Year': year,
                            'Group': group_name,
                            'Type': 'Lecture',
                            'Courses': [course['CourseID'] for course in specialization_courses if course['Type'] == 'Lecture'],
                            'StudentCount': 25,
                            'Specialization': specialization
                        })
                        
                        # سيكشن معامل للتخصص
                        lab_courses = [course['CourseID'] for course in specialization_courses if course['Type'] == 'Lab']
                        for lab_course in lab_courses:
                            year_sections.append({
                                'SectionID': f'Y{year}-{specialization[:2]}-{group_name}{section_num}L',
                                'Year': year,
                                'Group': group_name,
                                'Type': 'Lab',
                                'Courses': [lab_course],
                                'StudentCount': 25,  # 25 طالب للاب
                                'Specialization': specialization
                            })
                        
                        # سيكشن توتوريال للتخصص
                        tutorial_courses = [course['CourseID'] for course in specialization_courses if course.get('TutorialNeeded', False)]
                        for tutorial_course in tutorial_courses:
                            year_sections.append({
                                'SectionID': f'Y{year}-{specialization[:2]}-{group_name}{section_num}T',
                                'Year': year,
                                'Group': group_name,
                                'Type': 'Tutorial',
                                'Courses': [tutorial_course],
                                'StudentCount': 25,  # 25 طالب للتوتوريال
                                'Specialization': specialization,
                                'Duration': '45min'
                            })
            
            self.sections[year] = year_sections
        
        print(f"✅ تم إنشاء هيكل 5 سنوات:")
        for year, year_info in self.years.items():
            print(f"   - {year_info['name']}: {len(self.sections[year])} سكاشن")
        
        total_courses = len(self.courses)
        total_instructors = len(self.instructors)
        total_rooms = len(self.rooms)
        total_sections = sum(len(sections) for sections in self.sections.values())
        
        print(f"📊 الإجمالي: {total_courses} كورس، {total_instructors} أستاذ، {total_rooms} قاعة، {total_sections} سكاشن")
        
        return self.courses, self.instructors, self.rooms, self.sections

    def find_consecutive_slots(self):
        """إيجاد الحصص المتتالية (ساعة ونص)"""
        consecutive_pairs = []
        
        days = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday']
        
        for day in days:
            day_slots = [slot for slot in self.timeslots if slot['day'] == day]
            day_slots.sort(key=lambda x: self._time_to_minutes(x['startTime']))
            
            for i in range(len(day_slots) - 1):
                current_slot = day_slots[i]
                next_slot = day_slots[i + 1]
                
                if current_slot['endTime'] == next_slot['startTime']:
                    consecutive_pairs.append({
                        'slot1': current_slot,
                        'slot2': next_slot,
                        'day': day,
                        'start_time': current_slot['startTime'],
                        'end_time': next_slot['endTime'],
                        'duration': '1.5_hours',
                        'timeslot_ids': [current_slot['id'], next_slot['id']]
                    })
        
        print(f"✅ تم إيجاد {len(consecutive_pairs)} زوج من الحصص المتتالية (ساعة ونص)")
        return consecutive_pairs

    def find_single_slots(self):
        """إيجاد الحصص المفردة (45 دقيقة) للـTutorials"""
        single_slots = []
        
        for slot in self.timeslots:
            single_slots.append({
                'slot': slot,
                'day': slot['day'],
                'start_time': slot['startTime'],
                'end_time': slot['endTime'],
                'duration': '45min',
                'timeslot_ids': [slot['id']]
            })
        
        print(f"✅ تم إيجاد {len(single_slots)} حصة مفردة (45 دقيقة) للـTutorials")
        return single_slots

    def _time_to_minutes(self, time_str):
        """تحويل الوقت إلى دقائق"""
        try:
            time_str = time_str.upper().replace(' ', '')
            if 'PM' in time_str and '12:' not in time_str:
                time_str = time_str.replace('PM', '')
                hours, minutes = time_str.split(':')
                hours = int(hours) + 12
                return hours * 60 + int(minutes)
            elif 'AM' in time_str:
                time_str = time_str.replace('AM', '')
                hours, minutes = time_str.split(':')
                return int(hours) * 60 + int(minutes)
            else:
                hours, minutes = time_str.split(':')
                return int(hours) * 60 + int(minutes)
        except:
            return 0

    def _check_hard_constraints(self, instructor_id, room_id, section_id, timeslot_ids, class_type, course_type):
        """التحقق من جميع الـHard Constraints"""
        
        # Hard Constraint 1: لا يمكن لأستاذ أن يكون في مكانين في نفس الوقت
        for timeslot_id in timeslot_ids:
            if (instructor_id, timeslot_id) in self.used_resources['instructor_timeslots']:
                return False
        
        # Hard Constraint 2: لا يمكن لقاعة أن تستخدم في نفس الوقت
        for timeslot_id in timeslot_ids:
            if (room_id, timeslot_id) in self.used_resources['room_timeslots']:
                return False
        
        # Hard Constraint 3: لا يمكن لقسم أن يكون في حصتين في نفس الوقت
        for timeslot_id in timeslot_ids:
            if (section_id, timeslot_id) in self.used_resources['section_timeslots']:
                return False
        
        # Hard Constraint 4: نوع القاعة يجب أن يتناسب مع نوع الكورس
        room = next((r for r in self.rooms if r['RoomID'] == room_id), None)
        if room:
            if class_type == 'Tutorial':
                if room['Type'] != 'Lab':  # التوتوريال في قاعات الـLab
                    return False
            else:
                if course_type != room['Type']:
                    return False
        
        return True

    def _reserve_resources(self, instructor_id, room_id, section_id, timeslot_ids):
        """حجز الموارد بعد التأكد من عدم التعارض"""
        for timeslot_id in timeslot_ids:
            self.used_resources['instructor_timeslots'].add((instructor_id, timeslot_id))
            self.used_resources['room_timeslots'].add((room_id, timeslot_id))
            self.used_resources['section_timeslots'].add((section_id, timeslot_id))

    def _calculate_slot_score(self, timeslot_ids, section_id):
        """حساب درجة الجودة للـslot بناء على الأولويات"""
        score = 0
        
        # الأولوية 1: تجنب الفجوات بين الحصص لنفس القسم
        section_slots = [slot_id for (sect_id, slot_id) in self.used_resources['section_timeslots'] if sect_id == section_id]
        if len(section_slots) > 0:
            # تحقق إذا كانت هناك فجوة بين الحصص
            last_slot_time = max([self._get_slot_time(slot_id) for slot_id in section_slots])
            current_slot_time = min([self._get_slot_time(slot_id) for slot_id in timeslot_ids])
            
            if abs(current_slot_time - last_slot_time) > 45:  # فجوة أكثر من 45 دقيقة
                self.gaps_between_classes += 1
                score -= 10  # عقوبة كبيرة للفجوات
        
        # الأولوية 2: المواعيد المبكرة أفضل
        for timeslot_id in timeslot_ids:
            slot_time = self._get_slot_time(timeslot_id)
            if slot_time < 12 * 60:  # قبل الظهر
                score += 5
                self.early_slots_score += 1
            elif slot_time < 15 * 60:  # بعد الظهر
                score += 2
            else:  # مساء
                score += 0
        
        # الأولوية 3: تفضيلات الأساتذة
        # (سيتم تطبيق هذا لاحقاً في الـsoft constraints)
        
        return score

    def _get_slot_time(self, timeslot_id):
        """الحصول على وقت البداية للـslot بالدقائق"""
        slot = next((s for s in self.timeslots if s['id'] == timeslot_id), None)
        if slot:
            return self._time_to_minutes(slot['startTime'])
        return 0

    def generate_complete_timetable(self):
        """توليد الجدول الدراسي الكامل لجميع السنوات"""
        print("🎯 جاري توليد الجدول الدراسي الكامل لـ5 سنوات...")
        
        start_time = datetime.now()
        self.solution = {}
        
        # إعادة تعيين الموارد المستخدمة
        self.used_resources = {
            'instructor_timeslots': set(),
            'room_timeslots': set(), 
            'section_timeslots': set(),
            'instructor_daily_slots': defaultdict(set)
        }
        
        # إعادة تعيين عدادات الجودة
        self.gaps_between_classes = 0
        self.early_slots_score = 0
        
        # إيجاد أنواع الحصص
        consecutive_slots = self.find_consecutive_slots()
        single_slots = self.find_single_slots()
        
        # جدولة كل سنة على حدة مع الأولوية للسنوات الأولى
        for year in range(1, 6):
            print(f"\n📅 جاري جدولة {self.years[year]['name']}...")
            
            year_sections = self.sections[year]
            
            # جدولة المحاضرات أولاً
            lecture_sections = [s for s in year_sections if s['Type'] == 'Lecture']
            for section in lecture_sections:
                self._schedule_lectures(section, consecutive_slots)
            
            # جدولة المعامل
            lab_sections = [s for s in year_sections if s['Type'] == 'Lab']
            for section in lab_sections:
                self._schedule_labs(section, consecutive_slots)
            
            # جدولة الـTutorials
            tutorial_sections = [s for s in year_sections if s['Type'] == 'Tutorial']
            for section in tutorial_sections:
                self._schedule_tutorials(section, single_slots)
        
        end_time = datetime.now()
        generation_time = (end_time - start_time).total_seconds()
        
        print(f"✅ تم توليد الجدول في {generation_time:.2f} ثانية")
        
        # تقييم جودة الجدول
        self._evaluate_timetable_quality()
        
        return self.solution, generation_time

    def _schedule_lectures(self, section, consecutive_slots):
        """جدولة المحاضرات"""
        for course_id in section['Courses']:
            course = self.courses.get(course_id)
            if not course:
                continue
            
            sessions_needed = course.get('SessionsNeeded', 1)
            
            for session in range(sessions_needed):
                scheduled = self._find_valid_slot_with_priority(section, course, consecutive_slots, 'Lecture')
                if scheduled:
                    var_name = f"{section['SectionID']}_{course_id}_L{session+1}"
                    self.solution[var_name] = scheduled
                else:
                    print(f"⚠️  لم يتمكن من جدولة {course_id} للقسم {section['SectionID']}")

    def _schedule_labs(self, section, consecutive_slots):
        """جدولة المعامل"""
        for course_id in section['Courses']:
            course = self.courses.get(course_id)
            if not course:
                continue
            
            sessions_needed = course.get('SessionsNeeded', 1)
            
            for session in range(sessions_needed):
                scheduled = self._find_valid_slot_with_priority(section, course, consecutive_slots, 'Lab')
                if scheduled:
                    var_name = f"{section['SectionID']}_{course_id}_Lab{session+1}"
                    self.solution[var_name] = scheduled
                else:
                    print(f"⚠️  لم يتمكن من جدولة {course_id} للقسم {section['SectionID']}")

    def _schedule_tutorials(self, section, single_slots):
        """جدولة الـTutorials"""
        for course_id in section['Courses']:
            course = self.courses.get(course_id)
            if not course:
                continue
            
            scheduled = self._find_valid_tutorial_slot_with_priority(section, course, single_slots)
            if scheduled:
                var_name = f"{section['SectionID']}_{course_id}_Tutorial"
                self.solution[var_name] = scheduled
            else:
                print(f"⚠️  لم يتمكن من جدولة Tutorial لـ {course_id} للقسم {section['SectionID']}")

    def _find_valid_slot_with_priority(self, section, course, consecutive_slots, class_type):
        """إيجاد slot صالح مع تطبيق الأولويات"""
        qualified_instructors = [
            inst for inst in self.instructors 
            if course['CourseID'] in inst['QualifiedCourses']
        ]
        
        suitable_rooms = [
            room for room in self.rooms 
            if room['Type'] == course['Type'] and room['Capacity'] >= section['StudentCount']
        ]
        
        if not qualified_instructors or not suitable_rooms:
            return None
        
        # ترتيب الـslots حسب الجودة (الأفضل أولاً)
        scored_slots = []
        for slot_pair in consecutive_slots:
            score = self._calculate_slot_score(slot_pair['timeslot_ids'], section['SectionID'])
            scored_slots.append((slot_pair, score))
        
        # ترتيب تنازلي حسب الجودة
        scored_slots.sort(key=lambda x: x[1], reverse=True)
        
        for slot_pair, score in scored_slots:
            for instructor in qualified_instructors:
                for room in suitable_rooms:
                    # التحقق من جميع الـHard Constraints أولاً
                    if self._check_hard_constraints(
                        instructor['InstructorID'], 
                        room['RoomID'], 
                        section['SectionID'], 
                        slot_pair['timeslot_ids'],
                        class_type,
                        course['Type']
                    ):
                        # حجز الموارد
                        self._reserve_resources(
                            instructor['InstructorID'],
                            room['RoomID'], 
                            section['SectionID'],
                            slot_pair['timeslot_ids']
                        )
                        
                        return {
                            'timeslot1': slot_pair['slot1'],
                            'timeslot2': slot_pair['slot2'],
                            'room': room,
                            'instructor': instructor,
                            'course': course,
                            'section': section,
                            'duration': '1.5_hours',
                            'day': slot_pair['day'],
                            'start_time': slot_pair['start_time'],
                            'end_time': slot_pair['end_time'],
                            'type': class_type,
                            'quality_score': score
                        }
        
        return None

    def _find_valid_tutorial_slot_with_priority(self, section, course, single_slots):
        """إيجاد slot صالح للـTutorial مع تطبيق الأولويات"""
        qualified_instructors = [
            inst for inst in self.instructors 
            if course['CourseID'] in inst['QualifiedCourses']
        ]
        
        suitable_rooms = [
            room for room in self.rooms 
            if room['Type'] == 'Lab' and room['Capacity'] >= section['StudentCount']  # التوتوريال في قاعات الـLab
        ]
        
        if not qualified_instructors or not suitable_rooms:
            return None
        
        # ترتيب الـslots حسب الجودة (الأفضل أولاً)
        scored_slots = []
        for slot_info in single_slots:
            score = self._calculate_slot_score(slot_info['timeslot_ids'], section['SectionID'])
            scored_slots.append((slot_info, score))
        
        # ترتيب تنازلي حسب الجودة
        scored_slots.sort(key=lambda x: x[1], reverse=True)
        
        for slot_info, score in scored_slots:
            slot = slot_info['slot']
            for instructor in qualified_instructors:
                for room in suitable_rooms:
                    # التحقق من جميع الـHard Constraints أولاً
                    if self._check_hard_constraints(
                        instructor['InstructorID'], 
                        room['RoomID'], 
                        section['SectionID'], 
                        slot_info['timeslot_ids'],
                        'Tutorial',
                        course['Type']
                    ):
                        # حجز الموارد
                        self._reserve_resources(
                            instructor['InstructorID'],
                            room['RoomID'], 
                            section['SectionID'],
                            slot_info['timeslot_ids']
                        )
                        
                        return {
                            'slot': slot,
                            'room': room,
                            'instructor': instructor,
                            'course': course,
                            'section': section,
                            'duration': '45min',
                            'day': slot_info['day'],
                            'start_time': slot_info['start_time'],
                            'end_time': slot_info['end_time'],
                            'type': 'Tutorial',
                            'quality_score': score
                        }
        
        return None

    def _evaluate_timetable_quality(self):
        """تقييم جودة الجدول النهائي"""
        print(f"\n📊 تقييم جودة الجدول:")
        print(f"   - عدد الفجوات بين الحصص: {self.gaps_between_classes}")
        print(f"   - عدد الحصص في الأوقات المبكرة: {self.early_slots_score}")
        
        total_classes = len(self.solution)
        if total_classes > 0:
            early_percentage = (self.early_slots_score / total_classes) * 100
            print(f"   - نسبة الحصص المبكرة: {early_percentage:.1f}%")
        
        if self.gaps_between_classes == 0:
            print("   ✅ تم تجنب الفجوات بين الحصص بنجاح")
        else:
            print(f"   ⚠️  يوجد {self.gaps_between_classes} فجوة بين الحصص")

    def display_complete_timetable(self):
        """عرض الجدول الكامل مرتب حسب السنوات والأيام"""
        print("\n" + "="*120)
        print("📅 الجدول الدراسي النهائي - 5 سنوات دراسية")
        print("="*120)
        
        for year in range(1, 6):
            print(f"\n🎓 ** {self.years[year]['name']} **")
            print("=" * 120)
            
            days = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday']
            
            for day in days:
                print(f"\n🗓️  {day}")
                print("-" * 120)
                print(f"{'Time':<20} {'Room':<10} {'Course':<25} {'Section':<15} {'Instructor':<20} {'Type':<12} {'Spec':<10}")
                print("-" * 120)
                
                day_classes = []
                for class_info in self.solution.values():
                    class_day = class_info.get('day')
                    section_year = class_info['section']['Year']
                    if class_day == day and section_year == year:
                        day_classes.append(class_info)
                
                day_classes.sort(key=lambda x: self._time_to_minutes(x.get('start_time')))
                
                for class_info in day_classes:
                    room = class_info['room']
                    course = class_info['course']
                    section = class_info['section']
                    instructor = class_info['instructor']
                    duration = class_info['duration']
                    class_type = class_info.get('type', 'Tutorial' if duration == '45min' else 'Lecture')
                    specialization = section.get('Specialization', 'General')
                    
                    if duration == '1.5_hours':
                        time_str = f"{class_info['start_time']} - {class_info['end_time']}"
                    else:
                        time_str = f"{class_info['start_time']} - {class_info['end_time']}"
                    
                    # إضافة إيموجي حسب نوع الحصة
                    type_emoji = {
                        'Lecture': '📚',
                        'Lab': '🔬', 
                        'Tutorial': '💡'
                    }.get(class_type, '📖')
                    
                    print(f"{time_str:<20} {room['RoomID']:<10} {course['CourseName']:<25} {section['SectionID']:<15} {instructor['Name']:<20} {type_emoji} {class_type:<10} {specialization:<10}")

    def evaluate_constraints(self):
        """تقييم مدى تحقيق الـHard Constraints"""
        print("\n📊 تقييم الـHard Constraints:")
        
        hard_constraints_violations = 0
        instructor_assignments = defaultdict(set)
        room_assignments = defaultdict(set)
        section_assignments = defaultdict(set)
        
        for class_id, class_info in self.solution.items():
            # معالجة أنواع مختلفة من الجلسات
            if class_info['duration'] == '1.5_hours':
                slot1 = class_info['timeslot1']
                slot2 = class_info['timeslot2']
                slots = [slot1, slot2]
            else:  # Tutorial
                slot1 = class_info['slot']
                slots = [slot1]
            
            for slot in slots:
                # Hard Constraint 1: تعارض الأساتذة
                instructor_id = class_info['instructor']['InstructorID']
                if slot['id'] in instructor_assignments[instructor_id]:
                    hard_constraints_violations += 1
                    print(f"❌ تعارض أستاذ: {instructor_id} في {slot['id']} - {class_info['course']['CourseName']}")
                instructor_assignments[instructor_id].add(slot['id'])
                
                # Hard Constraint 2: تعارض القاعات
                room_id = class_info['room']['RoomID']
                if slot['id'] in room_assignments[room_id]:
                    hard_constraints_violations += 1
                    print(f"❌ تعارض قاعة: {room_id} في {slot['id']} - {class_info['course']['CourseName']}")
                room_assignments[room_id].add(slot['id'])
                
                # Hard Constraint 3: تعارض الأقسام
                section_id = class_info['section']['SectionID']
                if slot['id'] in section_assignments[section_id]:
                    hard_constraints_violations += 1
                    print(f"❌ تعارض قسم: {section_id} في {slot['id']} - {class_info['course']['CourseName']}")
                section_assignments[section_id].add(slot['id'])
            
            # Hard Constraint 4: نوع القاعة
            if class_info['type'] == 'Tutorial':
                if class_info['room']['Type'] != 'Lab':
                    hard_constraints_violations += 1
                    print(f"❌ نوع قاعة غير مناسب للتوتوريال: {class_info['course']['CourseName']} في {class_info['room']['RoomID']}")
            elif class_info['course']['Type'] != class_info['room']['Type']:
                hard_constraints_violations += 1
                print(f"❌ نوع قاعة غير مناسب: {class_info['course']['CourseName']} في {class_info['room']['RoomID']}")
        
        if hard_constraints_violations == 0:
            print("✅ جميع الـHard Constraints مطبقة بنجاح - لا توجد تعارضات")
        else:
            print(f"❌ عدد مخالفات الـHard Constraints: {hard_constraints_violations}")
        
        return hard_constraints_violations

    def save_to_excel_with_colors(self, filename="five_year_timetable.xlsx"):
        """حفظ الجدول في ملف Excel مع تلوين حسب المادة"""
        print("💾 جاري حفظ الجدول في ملف Excel مع التلوين حسب المادة...")
        
        # إنشاء ملف Excel جديد
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            # 1. الجدول الرئيسي (جميع الحصص)
            self._create_main_timetable(writer)
            
            # 2. جداول منفصلة لكل سنة
            for year in range(1, 6):
                self._create_year_timetable(writer, year)
            
            # 3. جداول منفصلة لكل تخصص
            for specialization in self.specializations.keys():
                self._create_specialization_timetable(writer, specialization)
            
            # 4. جدول الملخص
            self._create_summary_sheet(writer)
        
        print(f"✅ تم حفظ الجدول الملوّن في ملف: {filename}")

    def _create_main_timetable(self, writer):
        """إنشاء الجدول الرئيسي"""
        data = []
        
        for class_name, class_info in self.solution.items():
            if class_info['duration'] == '1.5_hours':
                time_str = f"{class_info['start_time']} - {class_info['end_time']}"
            else:
                time_str = f"{class_info['start_time']} - {class_info['end_time']}"
            
            data.append({
                'Class': class_name,
                'Year': class_info['section']['Year'],
                'Day': class_info['day'],
                'Time': time_str,
                'Duration': class_info['duration'],
                'Room': class_info['room']['RoomID'],
                'Course': class_info['course']['CourseName'],
                'Course ID': class_info['course']['CourseID'],
                'Course Type': class_info['course']['Type'],
                'Section': class_info['section']['SectionID'],
                'Group': class_info['section']['Group'],
                'Instructor': class_info['instructor']['Name'],
                'Class Type': class_info.get('type', 'Unknown'),
                'Specialization': class_info['section'].get('Specialization', 'General'),
                'Student Count': class_info['section']['StudentCount'],
                'Color': class_info['course'].get('Color', 'FFFFFF')
            })
        
        df = pd.DataFrame(data)
        df.to_excel(writer, sheet_name='Main_Timetable', index=False)
        
        # تنسيق الجدول الرئيسي
        worksheet = writer.sheets['Main_Timetable']
        self._apply_colored_formatting(worksheet, df, 'main')

    def _create_year_timetable(self, writer, year):
        """إنشاء جدول لكل سنة"""
        year_data = []
        
        for class_info in self.solution.values():
            if class_info['section']['Year'] == year:
                if class_info['duration'] == '1.5_hours':
                    time_str = f"{class_info['start_time']} - {class_info['end_time']}"
                else:
                    time_str = f"{class_info['start_time']} - {class_info['end_time']}"
                
                year_data.append({
                    'Day': class_info['day'],
                    'Time': time_str,
                    'Room': class_info['room']['RoomID'],
                    'Course': class_info['course']['CourseName'],
                    'Course ID': class_info['course']['CourseID'],
                    'Section': class_info['section']['SectionID'],
                    'Instructor': class_info['instructor']['Name'],
                    'Type': class_info.get('type', 'Unknown'),
                    'Duration': class_info['duration'],
                    'Specialization': class_info['section'].get('Specialization', 'General'),
                    'Student Count': class_info['section']['StudentCount'],
                    'Color': class_info['course'].get('Color', 'FFFFFF')
                })
        
        if year_data:
            year_df = pd.DataFrame(year_data)
            # ترتيب البيانات حسب اليوم والوقت
            year_df['Sort_Day'] = year_df['Day'].map({'Sunday': 1, 'Monday': 2, 'Tuesday': 3, 'Wednesday': 4, 'Thursday': 5})
            year_df['Sort_Time'] = year_df['Time'].apply(lambda x: self._time_to_minutes(x.split(' - ')[0]))
            year_df = year_df.sort_values(['Sort_Day', 'Sort_Time']).drop(['Sort_Day', 'Sort_Time'], axis=1)
            
            sheet_name = f"Year_{year}"
            year_df.to_excel(writer, sheet_name=sheet_name, index=False)
            
            # تنسيق جدول السنة
            worksheet = writer.sheets[sheet_name]
            self._apply_colored_formatting(worksheet, year_df, 'year')

    def _create_specialization_timetable(self, writer, specialization):
        """إنشاء جدول لكل تخصص"""
        spec_data = []
        
        for class_info in self.solution.values():
            if class_info['section'].get('Specialization') == specialization:
                if class_info['duration'] == '1.5_hours':
                    time_str = f"{class_info['start_time']} - {class_info['end_time']}"
                else:
                    time_str = f"{class_info['start_time']} - {class_info['end_time']}"
                
                spec_data.append({
                    'Year': class_info['section']['Year'],
                    'Day': class_info['day'],
                    'Time': time_str,
                    'Room': class_info['room']['RoomID'],
                    'Course': class_info['course']['CourseName'],
                    'Course ID': class_info['course']['CourseID'],
                    'Section': class_info['section']['SectionID'],
                    'Instructor': class_info['instructor']['Name'],
                    'Type': class_info.get('type', 'Unknown'),
                    'Duration': class_info['duration'],
                    'Student Count': class_info['section']['StudentCount'],
                    'Color': class_info['course'].get('Color', 'FFFFFF')
                })
        
        if spec_data:
            spec_df = pd.DataFrame(spec_data)
            # ترتيب البيانات حسب السنة واليوم والوقت
            spec_df['Sort_Day'] = spec_df['Day'].map({'Sunday': 1, 'Monday': 2, 'Tuesday': 3, 'Wednesday': 4, 'Thursday': 5})
            spec_df['Sort_Time'] = spec_df['Time'].apply(lambda x: self._time_to_minutes(x.split(' - ')[0]))
            spec_df = spec_df.sort_values(['Year', 'Sort_Day', 'Sort_Time']).drop(['Sort_Day', 'Sort_Time'], axis=1)
            
            sheet_name = f"Spec_{specialization[:8]}"
            spec_df.to_excel(writer, sheet_name=sheet_name, index=False)
            
            # تنسيق جدول التخصص
            worksheet = writer.sheets[sheet_name]
            self._apply_colored_formatting(worksheet, spec_df, 'specialization')

    def _create_summary_sheet(self, writer):
        """إنشاء ورقة الملخص"""
        summary_data = []
        
        # إحصائيات حسب السنة
        year_counts = defaultdict(int)
        type_counts = defaultdict(int)
        course_counts = defaultdict(int)
        instructor_counts = defaultdict(int)
        specialization_counts = defaultdict(int)
        
        for class_info in self.solution.values():
            year = class_info['section']['Year']
            class_type = class_info.get('type', 'Unknown')
            course_name = class_info['course']['CourseName']
            instructor_name = class_info['instructor']['Name']
            specialization = class_info['section'].get('Specialization', 'General')
            
            year_counts[year] += 1
            type_counts[class_type] += 1
            course_counts[course_name] += 1
            instructor_counts[instructor_name] += 1
            specialization_counts[specialization] += 1
        
        # إضافة إحصائيات السنوات
        for year, count in year_counts.items():
            summary_data.append({
                'Category': 'Year',
                'Item': f'Year {year}',
                'Count': count
            })
        
        # إضافة إحصائيات الأنواع
        for class_type, count in type_counts.items():
            summary_data.append({
                'Category': 'Class Type',
                'Item': class_type,
                'Count': count
            })
        
        # إضافة إحصائيات التخصصات
        for spec, count in specialization_counts.items():
            summary_data.append({
                'Category': 'Specialization',
                'Item': spec,
                'Count': count
            })
        
        # إضافة إحصائيات الكورسات
        for course, count in course_counts.items():
            summary_data.append({
                'Category': 'Course',
                'Item': course,
                'Count': count
            })
        
        # إضافة إحصائيات الأساتذة
        for instructor, count in instructor_counts.items():
            summary_data.append({
                'Category': 'Instructor',
                'Item': instructor,
                'Count': count
            })
        
        summary_df = pd.DataFrame(summary_data)
        summary_df.to_excel(writer, sheet_name='Summary', index=False)
        
        # تنسيق ورقة الملخص
        worksheet = writer.sheets['Summary']
        self._apply_summary_formatting(worksheet)

    def _apply_colored_formatting(self, worksheet, df, sheet_type):
        """تطبيق التلوين والتنسيق على الورقة - التلوين حسب المادة"""
        # تحديد الحدود
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # تنسيق الرأس
        header_font = Font(bold=True, color="FFFFFF", size=12)
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        
        for cell in worksheet[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = thin_border
        
        # تلوين الخلايا حسب لون المادة
        for row_idx, row in enumerate(worksheet.iter_rows(min_row=2, max_row=len(df)+1), 2):
            # الحصول على معرف المادة من العمود المناسب
            if sheet_type == 'main':
                course_id = worksheet[f'H{row_idx}'].value   # عمود Course ID
            else:  # year or specialization
                course_id = worksheet[f'E{row_idx}'].value   # عمود Course ID
            
            # استخدام اللون المخصص للمادة
            course = self.courses.get(course_id)
            if course and 'Color' in course:
                fill_color = course['Color']
            else:
                fill_color = 'FFFFFF'  # لون افتراضي
            
            fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
            
            for cell in row:
                cell.fill = fill
                cell.border = thin_border
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.font = Font(size=10)
        
        # ضبط عرض الأعمدة
        if sheet_type == 'main':
            column_widths = {
                'A': 25, 'B': 8, 'C': 12, 'D': 20, 'E': 12, 'F': 10,
                'G': 20, 'H': 12, 'I': 12, 'J': 15, 'K': 12, 'L': 20,
                'M': 12, 'N': 15, 'O': 15
            }
        else:  # year or specialization
            column_widths = {
                'A': 12, 'B': 20, 'C': 10, 'D': 25, 'E': 12, 'F': 15,
                'G': 20, 'H': 12, 'I': 12, 'J': 15, 'K': 15
            }
        
        for col, width in column_widths.items():
            worksheet.column_dimensions[col].width = width

    def _apply_summary_formatting(self, worksheet):
        """تطبيق التنسيق على ورقة الملخص"""
        # تنسيق الرأس
        header_font = Font(bold=True, color="FFFFFF", size=12)
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        
        for cell in worksheet[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center')
        
        # تلوين الصفوف حسب الفئة
        for row_idx, row in enumerate(worksheet.iter_rows(min_row=2, max_row=worksheet.max_row), 2):
            category = worksheet[f'A{row_idx}'].value
            
            if category == 'Year':
                color = 'FFE6B3'  # برتقالي فاتح
            elif category == 'Class Type':
                color = 'E6B3FF'  # بنفسجي
            elif category == 'Specialization':
                color = 'B3E6FF'  # أزرق
            elif category == 'Course':
                color = 'B3FFB3'  # أخضر
            elif category == 'Instructor':
                color = 'FFB3E6'  # وردي
            else:
                color = 'FFFFFF'
            
            fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
            for cell in row:
                cell.fill = fill
                cell.alignment = Alignment(horizontal='center')
        
        # ضبط عرض الأعمدة
        worksheet.column_dimensions['A'].width = 15
        worksheet.column_dimensions['B'].width = 30
        worksheet.column_dimensions['C'].width = 10

def main():
    """الدالة الرئيسية"""
    print("🚀 بدء تشغيل نظام توليد الجدول الدراسي لـ5 سنوات")
    print("="*70)
    
    # إنشاء المولد
    generator = FiveYearTimetableGenerator()
    
    # تحميل الأوقات
    generator.load_timeslots()
    
    # إنشاء هيكل الخمس سنوات
    generator.generate_five_year_structure()
    
    # توليد الجدول
    solution, generation_time = generator.generate_complete_timetable()
    
    if solution:
        # عرض الجدول في الكونسول
        generator.display_complete_timetable()
        
        # تقييم القيود
        hard_violations = generator.evaluate_constraints()
        
        # حفظ الجدول الملوّن في Excel
        generator.save_to_excel_with_colors()
        
        print(f"\n🎨 ميزات التلوين في الجدول:")
        print(f"   - كل مادة لها لون فريد خاص بها")
        print(f"   - التوتوريال واللاب والليكتشر لنفس المادة لهم نفس اللون")
        print(f"   - تم توليد ألوان فريدة ومتنوعة لكل المواد")
        
        print(f"\n🎓 هيكل السنوات الدراسية:")
        for year, info in generator.years.items():
            spec_info = " (تخصصات)" if info['type'] == 'specialization' else " (مواد عامة)"
            print(f"   - {info['name']}: {info['sections']} سكاشن{spec_info}")
        
        print(f"\n🏫 توزيع القاعات:")
        lecture_rooms = [r for r in generator.rooms if r['Type'] == 'Lecture']
        lab_rooms = [r for r in generator.rooms if r['Type'] == 'Lab']
        print(f"   - قاعات محاضرات: {len(lecture_rooms)} قاعة (سعة 40-60 طالب)")
        print(f"   - معامل وتوتوريالات: {len(lab_rooms)} قاعة (سعة 25 طالب)")
        
        print(f"\n✅ تم الانتهاء بنجاح!")
        print(f"   - وقت التوليد: {generation_time:.2f} ثانية")
        print(f"   - تم جدولة {len(solution)} جلسة تعليمية")
        print(f"   - مخالفات الـHard Constraints: {hard_violations}")
        print(f"   - تم إنشاء ملف Excel شامل لجميع السنوات والتخصصات")
        
        if hard_violations == 0:
            print("🎉 جميع الـHard Constraints مطبقة بنجاح - لا توجد تعارضات بين الأساتذة أو القاعات!")
        else:
            print("⚠️  يوجد تعارضات في الجدول - يرجى مراجعة البيانات المدخلة")
    else:
        print("❌ فشل في توليد جدول دراسي")

if __name__ == "__main__":
    main()