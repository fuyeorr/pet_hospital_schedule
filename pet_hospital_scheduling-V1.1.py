import pandas as pd
import numpy as np
from datetime import date, timedelta
import random
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill, Font
from collections import defaultdict


class PetHospitalScheduler:
    def __init__(self, year, month, employees):
        """初始化排班器"""
        self.year = year
        self.month = month
        # 部门列表
        self.departments = ["门诊1", "门诊2", "化验", "眼科", "影像", "猫房", "犬房", "手术", "前台", "夜班"]
        self.shifts = ["早班", "中班", "夜班"]

        # 基础排班人数配置
        self.base_shift_counts = {
            "门诊1": {"早班": 2, "中班": 2, "夜班": 0},
            "门诊2": {"早班": 2, "中班": 2, "夜班": 0},
            "化验": {"早班": 1, "中班": 1, "夜班": 0},  # 化验部每班至少1人
            "眼科": {"早班": 0, "中班": 0, "夜班": 0},  # 眼科基础配置为0，后续动态安排
            "影像": {"早班": 1, "中班": 1, "夜班": 0},
            "猫房": {"早班": 2, "中班": 2, "夜班": 0},
            "犬房": {"早班": 2, "中班": 2, "夜班": 0},
            "手术": {"早班": 1, "中班": 1, "夜班": 0},
            "前台": {"早班": 1, "中班": 1, "夜班": 0},
            "夜班": {"早班": 0, "中班": 0, "夜班": 2}
        }

        # 最大排班人数限制（突破基础配置时的上限）
        self.max_shift_counts = {
            "门诊1": {"早班": 3, "中班": 3, "夜班": 0},  # 门诊1突破上限最大1人
            "手术": {"早班": 1, "中班": 1, "夜班": 0},
            "前台": {"早班": 1, "中班": 1, "夜班": 0},
            "夜班": {"早班": 0, "中班": 0, "夜班": 2},
            "化验": {"早班": 2, "中班": 2, "夜班": 0},  # 化验部最多可加1人
            "default": {"早班": 4, "中班": 4, "夜班": 0}
        }

        # 标准化员工部门信息
        self.employees = self._standardize_employee_departments(employees)
        self.employee_ids = [emp["id"] for emp in self.employees]

        # 生成该月的所有日期（按时间顺序）
        self.dates = self._get_dates_in_month(year, month)
        self.days_in_month = len(self.dates)

        # 工时计算参数
        self.work_days_per_employee = self.days_in_month - 8  # 应上班天数
        self.required_hours = self.work_days_per_employee * 9  # 应工时
        self.min_allowed_hours = self.required_hours - 27  # 最低允许工时

        # 所有班次工时统一为9小时
        self.hours_per_shift = 9

        # 初始化排班表
        self.schedule = self._initialize_schedule()

        # 初始化员工工时统计
        self.employee_work_hours = defaultdict(int)

        # 按部门分组员工
        self.employees_by_department = self._group_employees_by_department()

        # 显示部门员工分布
        self._display_department_distribution()

        # 检查关键部门人员情况
        self._check_critical_department_coverage()

        # 眼科所需总班次
        self.ophthalmology_required_shifts = self._calculate_ophthalmology_required_shifts()

        # 执行排班
        self._generate_schedule()

        # 确保眼科工时充足
        self._ensure_ophthalmology_hours()

        # 统计工时
        self.work_hours_stats = self._calculate_work_hours()

    def _standardize_employee_departments(self, employees):
        """标准化员工部门信息，支持多部门"""
        standardized_employees = []
        for emp in employees:
            dept_str = str(emp.get("department", "未知")).strip()
            departments = [d.strip() for d in dept_str.split(',')]

            standardized_departments = []
            for dept in departments:
                if dept == "门诊":
                    standardized_departments.append(dept)
                    print(f"注意：员工 {emp['name']} 属于门诊部门，可手动分配到门诊1或门诊2")
                elif dept in self.departments:
                    standardized_departments.append(dept)
                else:
                    match_found = False
                    for standard_dept in self.departments:
                        if dept in standard_dept or standard_dept in dept:
                            standardized_departments.append(standard_dept)
                            match_found = True
                            print(f"注意：将员工 {emp['name']} 的部门 '{dept}' 匹配为 '{standard_dept}'")
                            break
                    if not match_found:
                        standardized_departments.append("未知")
                        print(f"警告：员工 {emp['name']} 的部门 '{dept}' 无法识别，归类为'未知'")

            # 去重但保持顺序
            unique_departments = []
            for dept in standardized_departments:
                if dept not in unique_departments:
                    unique_departments.append(dept)

            standardized_emp = {
                "id": emp["id"],
                "name": emp["name"],
                "departments": unique_departments
            }
            standardized_employees.append(standardized_emp)

        return standardized_employees

    def _group_employees_by_department(self):
        """按部门分组所有员工"""
        groups = {dept: [] for dept in self.departments + ["未知"]}
        for emp in self.employees:
            for dept in emp["departments"]:
                if dept == "门诊":
                    groups["门诊1"].append(emp)
                    groups["门诊2"].append(emp)
                else:
                    groups[dept].append(emp)
        return groups

    def _check_critical_department_coverage(self):
        """检查关键部门人员情况"""
        print("\n=== 关键部门人员检查 ===")

        # 检查夜班部门
        night_employees = self.employees_by_department["夜班"]
        unique_night_employees = {emp['id']: emp for emp in night_employees}
        if not unique_night_employees:
            print("警告：夜班部门没有员工！将无法安排夜班！")
        else:
            print(f"夜班部门共有 {len(unique_night_employees)} 名员工")

        # 检查化验部门
        lab_employees = self.employees_by_department["化验"]
        unique_lab_employees = {emp['id']: emp for emp in lab_employees}
        if not unique_lab_employees:
            print("严重警告：化验部门没有员工！无法保证每班有人！")
        else:
            print(f"化验部门共有 {len(unique_lab_employees)} 名员工")

        # 检查眼科部门
        ophthalmology_employees = self.employees_by_department["眼科"]
        unique_ophthalmology_employees = {emp['id']: emp for emp in ophthalmology_employees}
        if not unique_ophthalmology_employees:
            print("严重警告：眼科没有员工！无法安排眼科班次！")
        else:
            print(f"眼科共有 {len(unique_ophthalmology_employees)} 名员工")

        print()

    def _display_department_distribution(self):
        """显示各部门员工分布"""
        print("\n部门员工分布：")
        for dept in self.departments:
            unique_employees = {emp['id']: emp for emp in self.employees_by_department[dept]}
            count = len(unique_employees)
            print(f"- {dept}: {count}人")

        unknown_employees = {emp['id']: emp for emp in self.employees_by_department["未知"]}
        unknown_count = len(unknown_employees)
        if unknown_count > 0:
            print(f"- 未知部门: {unknown_count}人")
        print()

    def _get_dates_in_month(self, year, month):
        """生成该月的所有日期（按时间顺序）"""
        first_day = date(year, month, 1)
        if month == 12:
            next_month = 1
            next_year = year + 1
        else:
            next_month = month + 1
            next_year = year
        last_day = date(next_year, next_month, 1) - timedelta(days=1)

        dates = []
        current_day = first_day
        while current_day <= last_day:
            dates.append(current_day)
            current_day += timedelta(days=1)
        return dates

    def _initialize_schedule(self):
        """初始化排班表，预留最大可能需要的岗位数"""
        data = []
        for date in self.dates:
            for department in self.departments:
                for shift in self.shifts:
                    # 按最大可能人数初始化，确保有足够空位
                    max_count = self.max_shift_counts.get(department, self.max_shift_counts["default"])[shift]
                    for i in range(max_count):
                        data.append({
                            "日期": date,
                            "部门": department,
                            "班次": shift,
                            "岗位序号": i + 1,
                            "员工ID": None,
                            "员工姓名": None,
                            "是否额外": i >= self.base_shift_counts[department][shift]  # 标记是否为额外岗位
                        })

        return pd.DataFrame(data)

    def _get_employee_shift_count(self, emp_id):
        """获取员工已排班次数量"""
        return self.schedule[self.schedule["员工ID"] == emp_id].shape[0]

    def _get_employees_needing_hours(self, department):
        """获取需要补充工时的员工（属于该部门且工时不足）"""
        candidates = self.employees_by_department[department].copy()

        # 筛选属于该部门且工时不足的员工
        needing_hours = []
        for emp in candidates:
            emp_id = emp["id"]
            current_hours = self.employee_work_hours[emp_id]

            # 检查是否工时不足
            if current_hours < self.required_hours:  # 对眼科员工要求更高，需达到应工时
                needing_hours.append((emp, current_hours))

        # 按工时缺口排序（缺口大的优先）
        needing_hours.sort(key=lambda x: x[1])  # 工时少的排在前面
        return [emp for emp, _ in needing_hours]

    def _is_valid_assignment(self, date, department, shift, employee, is_extra=False):
        """检查员工是否可以被分配到某个班次"""
        emp_id = employee["id"]
        current_hours = self.employee_work_hours[emp_id]

        # 1. 检查是否超过应工时
        if current_hours + self.hours_per_shift > self.required_hours:
            return False

        # 2. 检查当天是否已排班
        same_day = self.schedule["日期"] == date
        same_emp = self.schedule["员工ID"] == emp_id
        if self.schedule[same_day & same_emp].shape[0] > 0:
            return False

        # 3. 手术部早班特殊规则（周一到周五不排）
        if department == "手术" and shift == "早班":
            weekday = date.weekday()
            if 0 <= weekday <= 4:  # 周一到周五
                return False

        # 4. 检查部门匹配
        if department not in employee["departments"] and not (
                department in ["门诊1", "门诊2"] and "门诊" in employee["departments"]):
            return False

        # 5. 额外岗位仅限需要补充工时的员工
        if is_extra:
            return current_hours < self.required_hours

        return True

    def _get_available_employees(self, date, department, shift, is_extra=False, prioritize_underhours=False):
        """获取可分配到特定班次的员工，并按工时排序"""
        candidates = self.employees_by_department[department].copy()

        # 筛选符合条件的员工
        available = [emp for emp in candidates
                     if self._is_valid_assignment(date, department, shift, emp, is_extra)]

        # 去重
        unique_available = list({emp['id']: emp for emp in available}.values())

        # 夜班优先规则
        if department == "夜班" and shift == "夜班":
            only_night = [emp for emp in unique_available if
                          len(emp["departments"]) == 1 and "夜班" in emp["departments"]]
            multi_dept = [emp for emp in unique_available if len(emp["departments"]) > 1]
            unique_available = only_night + multi_dept

        # 按工时排序（优先分配工时少的）
        if prioritize_underhours:
            # 优先安排工时不足的员工，适用于眼科和化验部
            unique_available.sort(key=lambda x: (self.employee_work_hours[x["id"]], random.random()))
        else:
            unique_available.sort(key=lambda x: (random.random()))

        return unique_available

    def _determine_needed_shifts(self, date, department, shift):
        """确定实际需要的班次数量（基础+可能的额外）"""
        # 基础班次数量
        base_needed = self.base_shift_counts[department][shift]

        # 手术部、前台和夜班不增加额外班次
        if department in ["手术", "前台", "夜班"]:
            return base_needed

        # 检查是否有需要补充工时的员工
        needing_employees = self._get_employees_needing_hours(department)
        if not needing_employees:
            return base_needed

        # 计算可增加的额外班次数量（不超过最大限制）
        max_possible = self.max_shift_counts.get(department, self.max_shift_counts["default"])[shift]
        additional_needed = min(len(needing_employees), max_possible - base_needed)

        # 返回基础+额外的总数量
        return base_needed + additional_needed

    def _assign_employee(self, date, department, shift, force_minimum=False):
        """为特定日期、部门和班次分配员工，支持额外班次"""
        # 确定实际需要的班次数量
        needed = self._determine_needed_shifts(date, department, shift)
        if needed <= 0:
            return []

        # 对于化验部和眼科，强制至少安排基础人数
        if force_minimum and department in ["化验", "眼科"]:
            needed = max(needed, self.base_shift_counts[department][shift])

        assigned = []
        base_count = self.base_shift_counts[department][shift]

        # 1. 先分配基础班次
        for i in range(min(needed, base_count)):
            # 化验部和眼科优先安排工时不足的员工
            prioritize_underhours = department in ["化验", "眼科"]
            available_employees = self._get_available_employees(
                date, department, shift, is_extra=False, prioritize_underhours=prioritize_underhours)

            # 排除已分配员工
            already_assigned_ids = [emp["id"] for emp in assigned]
            available_employees = [emp for emp in available_employees if emp["id"] not in already_assigned_ids]

            if not available_employees:
                # 对于化验部，这是严重问题
                if department == "化验":
                    print(f"严重警告：化验部在 {date} 的{shift}基础班次没有可用员工！")
                    # 尝试从其他相关部门调配
                    related_employees = self.employees_by_department.get("影像", []) + \
                                        self.employees_by_department.get("门诊1", [])
                    related_available = [emp for emp in related_employees if
                                         self._is_valid_assignment(date, department, shift, emp, is_extra=False)]
                    if related_available:
                        print(f"紧急调配：从其他部门为化验部 {date} 的{shift}安排人员")
                        available_employees = related_available
                    else:
                        break  # 无法安排
                else:
                    print(f"警告：{department} 在 {date} 的{shift}基础班次没有足够可用员工！")
                    break  # 基础班次必须满足，否则停止分配

            # 选择工时最少的员工
            emp = available_employees[0]
            assigned.append(emp)

            # 更新排班表
            mask = (self.schedule["日期"] == date) & \
                   (self.schedule["部门"] == department) & \
                   (self.schedule["班次"] == shift) & \
                   (self.schedule["岗位序号"] == (i + 1)) & \
                   (self.schedule["员工ID"].isna())
            if not self.schedule[mask].empty:
                first_empty = self.schedule[mask].index[0]
                self.schedule.loc[first_empty, "员工ID"] = emp["id"]
                self.schedule.loc[first_empty, "员工姓名"] = emp["name"]

                # 更新工时统计
                self.employee_work_hours[emp["id"]] += self.hours_per_shift

        # 2. 分配额外班次（仅当需要且有基础班次）
        if needed > base_count and len(assigned) >= base_count:
            for i in range(base_count, needed):
                # 额外班次仅限需要补充工时的员工
                available_employees = self._get_available_employees(
                    date, department, shift, is_extra=True, prioritize_underhours=True)

                # 排除已分配员工
                already_assigned_ids = [emp["id"] for emp in assigned]
                available_employees = [emp for emp in available_employees if emp["id"] not in already_assigned_ids]

                if not available_employees:
                    print(f"信息：{department} 在 {date} 的{shift}没有需要补充工时的员工，停止分配额外班次")
                    break

                # 选择工时最少的员工
                emp = available_employees[0]
                assigned.append(emp)

                # 更新排班表
                mask = (self.schedule["日期"] == date) & \
                       (self.schedule["部门"] == department) & \
                       (self.schedule["班次"] == shift) & \
                       (self.schedule["岗位序号"] == (i + 1)) & \
                       (self.schedule["员工ID"].isna())
                if not self.schedule[mask].empty:
                    first_empty = self.schedule[mask].index[0]
                    self.schedule.loc[first_empty, "员工ID"] = emp["id"]
                    self.schedule.loc[first_empty, "员工姓名"] = emp["name"]

                    # 更新工时统计
                    self.employee_work_hours[emp["id"]] += self.hours_per_shift

                print(f"信息：{department} 在 {date} 的{shift}增加了1个额外班次（总人数：{i + 1}）")

        # 对于化验部，检查是否安排了至少1人
        if department == "化验" and len(assigned) == 0:
            print(f"严重错误：化验部在 {date} 的{shift}未能安排任何员工！")

        return assigned

    def _calculate_ophthalmology_required_shifts(self):
        """计算眼科全月需要的总班次以确保工时充足"""
        ophthalmology_employees = self.employees_by_department["眼科"]
        unique_ophthalmology_employees = {emp['id']: emp for emp in ophthalmology_employees}

        if not unique_ophthalmology_employees:
            return 0

        # 计算所有眼科员工需要的总班次
        total_required = 0
        for emp in unique_ophthalmology_employees.values():
            # 每位员工需要的班次 = 应工时 / 每班工时
            required_shifts = self.required_hours // self.hours_per_shift
            total_required += required_shifts

        # 确保至少每天有一个班次
        min_required = self.days_in_month
        return max(total_required, min_required)

    def _generate_schedule(self):
        """生成排班表，优先保证化验部和眼科需求"""
        for date in self.dates:
            # 优先安排关键部门：先安排化验部，确保每班有人
            for shift in ["早班", "中班"]:
                self._assign_employee(date, "化验", shift, force_minimum=True)

            # 安排夜班
            self._assign_employee(date, "夜班", "夜班")

            # 安排眼科（每天至少一个班次）
            self._assign_ophthalmology_shift(date)

            # 安排其他部门
            for department in [d for d in self.departments if d not in ["夜班", "化验", "眼科"]]:
                for shift in ["早班", "中班"]:
                    if department == "手术" and shift == "早班":
                        weekday = date.weekday()
                        if 0 <= weekday <= 4:  # 周一到周五不排手术部早班
                            continue
                    self._assign_employee(date, department, shift)

    def _assign_ophthalmology_shift(self, date):
        """为眼科分配当天的班次，确保每天至少一个班次"""
        # 检查当天是否已有眼科排班
        morning_mask = (self.schedule["日期"] == date) & \
                       (self.schedule["部门"] == "眼科") & \
                       (self.schedule["班次"] == "早班") & \
                       (self.schedule["员工ID"].notna())
        afternoon_mask = (self.schedule["日期"] == date) & \
                         (self.schedule["部门"] == "眼科") & \
                         (self.schedule["班次"] == "中班") & \
                         (self.schedule["员工ID"].notna())

        has_morning = not self.schedule[morning_mask].empty
        has_afternoon = not self.schedule[afternoon_mask].empty

        # 如果已有班次，无需再安排
        if has_morning or has_afternoon:
            return

        # 获取早班和中班可用员工
        morning_available = self._get_available_employees(date, "眼科", "早班", prioritize_underhours=True)
        afternoon_available = self._get_available_employees(date, "眼科", "中班", prioritize_underhours=True)

        # 检查是否需要补充工时的员工
        if not morning_available and not afternoon_available:
            morning_available = self._get_available_employees(date, "眼科", "早班", is_extra=True,
                                                              prioritize_underhours=True)
            afternoon_available = self._get_available_employees(date, "眼科", "中班", is_extra=True,
                                                                prioritize_underhours=True)

        # 决定安排哪个班次
        if len(morning_available) > 0 and len(afternoon_available) == 0:
            # 只能安排早班
            self._assign_employee(date, "眼科", "早班", force_minimum=True)
        elif len(afternoon_available) > 0 and len(morning_available) == 0:
            # 只能安排中班
            self._assign_employee(date, "眼科", "中班", force_minimum=True)
        elif len(morning_available) > 0 and len(afternoon_available) > 0:
            # 优先安排工时缺口大的班次
            morning_hours = [self.employee_work_hours[emp["id"]] for emp in morning_available]
            afternoon_hours = [self.employee_work_hours[emp["id"]] for emp in afternoon_available]

            avg_morning = sum(morning_hours) / len(morning_hours) if morning_hours else float('inf')
            avg_afternoon = sum(afternoon_hours) / len(afternoon_hours) if afternoon_hours else float('inf')

            # 选择平均工时较少的班次
            if avg_morning <= avg_afternoon:
                self._assign_employee(date, "眼科", "早班", force_minimum=True)
            else:
                self._assign_employee(date, "眼科", "中班", force_minimum=True)
        else:
            print(f"严重警告：眼科在 {date} 没有可用员工安排早班或中班！")
            # 尝试从相关部门调配
            related_employees = self.employees_by_department.get("门诊1", []) + \
                                self.employees_by_department.get("门诊2", [])
            related_morning = [emp for emp in related_employees if
                               self._is_valid_assignment(date, "眼科", "早班", emp, is_extra=True)]
            if related_morning:
                print(f"紧急调配：从其他部门为眼科 {date} 早班安排人员")
                emp = related_morning[0]
                self._force_assign_employee(date, "眼科", "早班", emp)
            else:
                related_afternoon = [emp for emp in related_employees if
                                     self._is_valid_assignment(date, "眼科", "中班", emp, is_extra=True)]
                if related_afternoon:
                    print(f"紧急调配：从其他部门为眼科 {date} 中班安排人员")
                    emp = related_afternoon[0]
                    self._force_assign_employee(date, "眼科", "中班", emp)

    def _force_assign_employee(self, date, department, shift, employee):
        """强制为某个班次分配员工（用于紧急情况）"""
        emp_id = employee["id"]
        mask = (self.schedule["日期"] == date) & \
               (self.schedule["部门"] == department) & \
               (self.schedule["班次"] == shift) & \
               (self.schedule["岗位序号"] == 1) & \
               (self.schedule["员工ID"].isna())

        if not self.schedule[mask].empty:
            first_empty = self.schedule[mask].index[0]
            self.schedule.loc[first_empty, "员工ID"] = emp_id
            self.schedule.loc[first_empty, "员工姓名"] = employee["name"]
            self.schedule.loc[first_empty, "是否额外"] = True  # 标记为额外班次

            # 更新工时统计
            self.employee_work_hours[emp_id] += self.hours_per_shift

    def _ensure_ophthalmology_hours(self):
        """确保眼科员工工时充足，必要时增加额外班次"""
        ophthalmology_employees = self.employees_by_department["眼科"]
        unique_ophthalmology_employees = {emp['id']: emp for emp in ophthalmology_employees}
        if not unique_ophthalmology_employees:
            return

        # 计算当前已分配的眼科班次
        current_ophthalmology_shifts = 0
        ophthalmology_mask = (self.schedule["部门"] == "眼科") & (self.schedule["员工ID"].notna())
        current_ophthalmology_shifts = self.schedule[ophthalmology_mask].shape[0]

        # 计算还需要多少班次
        needed_additional = max(0, self.ophthalmology_required_shifts - current_ophthalmology_shifts)

        if needed_additional <= 0:
            return

        print(f"\n需要为眼科增加 {needed_additional} 个班次以确保工时充足")

        # 为眼科增加额外班次
        added = 0
        for date in self.dates:
            if added >= needed_additional:
                break

            # 尝试在当天增加一个额外班次
            for shift in ["早班", "中班"]:
                # 检查当天是否已有该班次
                mask = (self.schedule["日期"] == date) & \
                       (self.schedule["部门"] == "眼科") & \
                       (self.schedule["班次"] == shift) & \
                       (self.schedule["员工ID"].notna())

                current_count = self.schedule[mask].shape[0]
                max_possible = self.max_shift_counts.get("眼科", self.max_shift_counts["default"])[shift]

                if current_count < max_possible:
                    available_employees = self._get_available_employees(
                        date, "眼科", shift, is_extra=True, prioritize_underhours=True)

                    if available_employees:
                        # 分配额外班次
                        emp = available_employees[0]
                        position = current_count + 1

                        mask_empty = (self.schedule["日期"] == date) & \
                                     (self.schedule["部门"] == "眼科") & \
                                     (self.schedule["班次"] == shift) & \
                                     (self.schedule["岗位序号"] == position) & \
                                     (self.schedule["员工ID"].isna())

                        if not self.schedule[mask_empty].empty:
                            first_empty = self.schedule[mask_empty].index[0]
                            self.schedule.loc[first_empty, "员工ID"] = emp["id"]
                            self.schedule.loc[first_empty, "员工姓名"] = emp["name"]
                            self.employee_work_hours[emp["id"]] += self.hours_per_shift

                            added += 1
                            print(f"为眼科 {date} {shift} 增加了1个额外班次（总增加：{added}/{needed_additional}）")

                            if added >= needed_additional:
                                break
            if added >= needed_additional:
                break

        if added < needed_additional:
            print(f"警告：无法为眼科安排足够的额外班次，仍缺少 {needed_additional - added} 个班次")

    def _calculate_work_hours(self, debug_emp_name=None):
        """统计每位员工的工时"""
        work_hours = {}
        for emp in self.employees:
            emp_id = emp["id"]
            emp_shifts = self.schedule[self.schedule["员工ID"] == emp_id]

            total_shifts = emp_shifts.shape[0]
            total_hours = 0
            night_count = 0
            extra_shift_count = 0  # 额外班次数量

            for _, shift in emp_shifts.iterrows():
                total_hours += self.hours_per_shift
                if shift["班次"] == "夜班":
                    night_count += 1
                if shift["是否额外"]:
                    extra_shift_count += 1

            work_hours[emp_id] = {
                "姓名": emp["name"],
                "所属部门": ", ".join(emp["departments"]),
                "应上班天数": self.work_days_per_employee,
                "实际上班天数": total_shifts,
                "应工时(小时)": self.required_hours,
                "实际工时(小时)": total_hours,
                "工时差额(小时)": total_hours - self.required_hours,
                "是否满足最低要求": "是" if total_hours >= self.min_allowed_hours else "否",
                "是否满足应工时": "是" if total_hours >= self.required_hours else "否",  # 新增检查
                "夜班次数": night_count,
                "额外班次次数": extra_shift_count
            }

            # 调试信息
            if debug_emp_name and emp["name"] == debug_emp_name:
                print(f"\n{emp['name']} 排班详情:")
                print(f"所属部门: {', '.join(emp['departments'])}")
                print(f"总排班次数: {total_shifts} (应排: {self.work_days_per_employee})")
                print(f"其中额外班次: {extra_shift_count}")
                print(f"夜班次数: {night_count}")
                print(f"工时: {total_hours}/{self.required_hours}小时")
                print("具体排班:")
                for _, shift in emp_shifts.iterrows():
                    extra = " (额外)" if shift["是否额外"] else ""
                    print(f"- {shift['日期']} {shift['部门']} {shift['班次']}{extra}")

        stats_df = pd.DataFrame.from_dict(work_hours, orient="index")
        return stats_df.sort_values(by=["所属部门", "姓名"])

    def save_to_excel(self, filename=None, debug_emp_name=None):
        """保存排班表和工时统计到Excel"""
        if not filename:
            filename = f"宠物医院排班表_{self.year}年{self.month}月.xlsx"

        try:
            with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                # 1. 保存排班表
                date_to_display = {
                    date: f"{date.month}-{date.day} {['周一', '周二', '周三', '周四', '周五', '周六', '周日'][date.weekday()]}"
                    for date in self.dates
                }

                sorted_dates = self.dates
                sorted_date_displays = [date_to_display[date] for date in sorted_dates]

                formatted_data = {shift: {dept: {} for dept in self.departments} for shift in self.shifts}

                for shift in self.shifts:
                    for dept in self.departments:
                        for date in sorted_dates:
                            # 收集该日期、部门、班次的所有员工
                            mask = (self.schedule["日期"] == date) & \
                                   (self.schedule["部门"] == dept) & \
                                   (self.schedule["班次"] == shift) & \
                                   (self.schedule["员工姓名"].notna())
                            employees = self.schedule[mask]["员工姓名"].tolist()

                            # 标记额外班次的员工
                            extra_masks = self.schedule[mask]["是否额外"]
                            employees_with_marker = [
                                f"{name}*" if is_extra else name
                                for name, is_extra in zip(employees, extra_masks)
                            ]

                            formatted_data[shift][dept][date] = employees_with_marker

                excel_rows = []
                for shift in self.shifts:
                    excel_rows.append({
                        "班次/部门": shift,
                        **{date_to_display[date]: "" for date in sorted_dates}
                    })

                    for dept in self.departments:
                        max_count = self.max_shift_counts.get(dept, self.max_shift_counts["default"])[shift]
                        if max_count > 0:
                            row_data = {"班次/部门": f"  {dept}"}
                            for date in sorted_dates:
                                employees = formatted_data[shift][dept][date]
                                row_data[date_to_display[date]] = ", ".join(employees) if employees else "无"
                            excel_rows.append(row_data)

                    excel_rows.append({
                        "班次/部门": "", **{date_to_display[date]: "" for date in sorted_dates}
                    })

                # 添加说明行
                excel_rows.append({
                    "班次/部门": "* 标记为额外班次（用于补充工时）",
                    **{date_to_display[date]: "" for date in sorted_dates}
                })

                schedule_df = pd.DataFrame(excel_rows)
                schedule_df.to_excel(writer, sheet_name="排班表", index=False)

                # 2. 保存工时统计
                stats_df = self._calculate_work_hours(debug_emp_name)
                stats_df.to_excel(writer, sheet_name="工时统计")

                # 设置单元格样式
                shift_header_font = Font(bold=True, size=12, color="FFFFFF")
                morning_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
                afternoon_fill = PatternFill(start_color="C0504D", end_color="C0504D", fill_type="solid")
                night_fill = PatternFill(start_color="9BBB59", end_color="9BBB59", fill_type="solid")
                department_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
                warning_fill = PatternFill(start_color="FFC0CB", end_color="FFC0CB", fill_type="solid")  # 未达最低工时
                critical_fill = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")  # 未达应工时

                # 处理排班表样式
                ws = writer.sheets["排班表"]
                ws.column_dimensions["A"].width = 15
                for col in range(2, ws.max_column + 1):
                    col_letter = get_column_letter(col)
                    ws.column_dimensions[col_letter].width = 30

                for row in range(1, ws.max_row + 1):
                    cell_value = ws.cell(row=row, column=1).value

                    if cell_value in self.shifts:
                        ws.cell(row=row, column=1).font = shift_header_font
                        if cell_value == "早班":
                            ws.cell(row=row, column=1).fill = morning_fill
                        elif cell_value == "中班":
                            ws.cell(row=row, column=1).fill = afternoon_fill
                        else:
                            ws.cell(row=row, column=1).fill = night_fill

                        ws.merge_cells(start_row=row, start_column=2,
                                       end_row=row, end_column=ws.max_column)
                    elif cell_value and cell_value.startswith("  "):
                        ws.cell(row=row, column=1).fill = department_fill

                # 处理工时统计表样式
                ws_stats = writer.sheets["工时统计"]
                for row in range(2, ws_stats.max_row + 1):
                    # 标记未达最低工时要求的员工
                    status_cell = ws_stats.cell(row=row, column=8)  # "是否满足最低要求"列
                    if status_cell.value == "否":
                        for col in range(1, ws_stats.max_column + 1):
                            ws_stats.cell(row=row, column=col).fill = warning_fill

                    # 标记未达应工时的员工（主要关注眼科）
                    full_status_cell = ws_stats.cell(row=row, column=9)  # "是否满足应工时"列
                    dept_cell = ws_stats.cell(row=row, column=2)  # "所属部门"列
                    if full_status_cell.value == "否" and "眼科" in str(dept_cell.value):
                        for col in range(1, ws_stats.max_column + 1):
                            ws_stats.cell(row=row, column=col).fill = critical_fill

                for col in range(1, ws_stats.max_column + 1):
                    col_letter = get_column_letter(col)
                    ws_stats.column_dimensions[col_letter].width = 18

            return filename
        except Exception as e:
            print(f"保存Excel文件时出错: {str(e)}")
            error_filename = f"排班表错误报告_{self.year}年{self.month}月.txt"
            with open(error_filename, "w", encoding="utf-8") as f:
                f.write(f"排班表生成失败: {str(e)}\n")
            print(f"错误详情已保存至: {error_filename}")
            return None


def read_employees_from_excel(filename):
    """从Excel文件读取员工数据"""
    try:
        df = pd.read_excel(filename)

        required_columns = ['id', 'name', 'department']
        for col in required_columns:
            if col not in df.columns:
                raise ValueError(f"员工数据Excel文件中缺少必要的列: {col}")

        employees = []
        for _, row in df.iterrows():
            department = str(row['department']).strip() if pd.notna(row['department']) else "未知"

            employee = {
                'id': row['id'],
                'name': str(row['name']).strip() if pd.notna(row['name']) else f"未知_{row['id']}",
                'department': department
            }
            employees.append(employee)

        return employees
    except Exception as e:
        print(f"读取员工数据时出错: {str(e)}")
        return None


# 示例用法
if __name__ == "__main__":
    # 从Excel文件读取员工数据
    employee_file = "员工信息.xlsx"
    employees = read_employees_from_excel(employee_file)

    if employees:
        print(f"成功读取 {len(employees)} 名员工数据")

        # 获取当前年月
        today = date.today()
        current_year = today.year
        current_month = today.month

        # 创建排班器
        scheduler = PetHospitalScheduler(current_year, current_month, employees)

        # 保存到Excel
        filename = scheduler.save_to_excel(debug_emp_name="张三")
        if filename:
            print(f"排班表已生成：{filename}")
    else:
        print("无法读取员工数据，程序终止")
