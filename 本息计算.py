import streamlit as st
import pandas as pd
from datetime import datetime, timedelta
from typing import List, Dict, Optional
from dataclasses import dataclass
from enum import Enum


class TransactionType(Enum):
    """交易类型"""
    BORROW = "借款"
    REPAY = "还款"

@dataclass
class Transaction:
    """交易记录"""
    date: datetime
    amount: float
    type: TransactionType
    description: str = ""

class DynamicLoanTracker:

    def __init__(self, annual_rate: float = 0.12, start_date: str = None):

        self.annual_rate = annual_rate
        self.daily_rate = annual_rate / 365.0

        # 设置起始日期
        if start_date:
            self.start_date = datetime.strptime(start_date, "%Y-%m-%d")
        else:
            self.start_date = datetime.now()

        # 存储所有交易记录
        self.transactions: List[Transaction] = []

        # 缓存计算结果（日期 -> 状态）
        self.cache: Dict[str, Dict] = {}

    def add_transaction(self, date_str: str, amount: float, description: str = ""):

        date = datetime.strptime(date_str, "%Y-%m-%d")

        if amount > 0:
            transaction = Transaction(date, amount, TransactionType.BORROW, description)
        else:
            transaction = Transaction(date, amount, TransactionType.REPAY, description)

        self.transactions.append(transaction)

        # 按日期排序交易
        self.transactions.sort(key=lambda x: x.date)

        # 清除缓存，因为添加了新交易
        self.cache.clear()

        print(f"已添加交易: {date_str} {description} ¥{amount:+,.2f}")

    def add_transactions_from_csv(self, filepath: str):
        """
        从CSV文件批量添加交易
        CSV格式: date,amount,description
        """
        try:
            df = pd.read_csv(filepath)
            for _, row in df.iterrows():
                self.add_transaction(
                    str(row['date']),
                    float(row['amount']),
                    str(row.get('description', ''))
                )
            print(f"从 {filepath} 成功导入 {len(df)} 笔交易")
        except Exception as e:
            print(f"导入CSV失败: {e}")

    def _calculate_state_at_date(self, target_date: datetime) -> Dict:

        if not self.transactions:
            return {
                'principal': 0.0,
                'accrued_interest': 0.0,
                'total_interest_paid': 0.0,
                'total_principal_paid': 0.0,
                'last_transaction_date': None,
                'days_since_last': 0
            }

        # 按日期排序交易
        sorted_trans = sorted(self.transactions, key=lambda x: x.date)

        # 初始化状态
        principal = 0.0
        accrued_interest = 0.0  # 累计未付利息
        total_interest_paid = 0.0
        total_principal_paid = 0.0
        last_date = self.start_date
        excess = 0

        # 处理所有在目标日期之前的交易
        for trans in sorted_trans:
            if trans.date > target_date:
                break

            # 计算从上个日期到交易日的利息
            days = (trans.date - last_date).days
            if days > 0 and principal > 0:
                interest = principal * self.daily_rate * days
                accrued_interest += interest

            # 处理当前交易
            if trans.type == TransactionType.BORROW:
                principal += trans.amount
            else:  # 还款
                repayment = abs(trans.amount)

                # 先还利息
                interest_paid = min(repayment, accrued_interest)
                accrued_interest -= interest_paid
                total_interest_paid += interest_paid

                # 剩余部分还本金
                remaining = repayment - interest_paid
                if remaining >= 0:
                    principal_paid = min(remaining, principal)
                    principal -= principal_paid
                    total_principal_paid += principal_paid

            last_date = trans.date

        # 计算从最后交易日到目标日期的利息
        days_since_last = (target_date - last_date).days
        if days_since_last > 0 and principal > 0:
            additional_interest = principal * self.daily_rate * days_since_last
            accrued_interest += additional_interest

        return {
            'date': target_date,
            'principal': principal,
            'accrued_interest': accrued_interest,
            'total_owed': principal + accrued_interest,
            'total_interest_paid': total_interest_paid,
            'total_principal_paid': total_principal_paid,
            'last_transaction_date': last_date if self.transactions else None,
            'days_since_last': days_since_last,
            'excess_payment': excess
        }

    def get_balance_at_date(self, date_str: str, use_cache: bool = True) -> Dict:

        target_date = datetime.strptime(date_str, "%Y-%m-%d")

        # 检查缓存
        cache_key = date_str
        if use_cache and cache_key in self.cache:
            return self.cache[cache_key]

        # 计算状态
        state = self._calculate_state_at_date(target_date)

        # 缓存结果
        self.cache[cache_key] = state

        return state


    def print_summary(self, as_of_date: str = None):
        """打印汇总信息"""
        if as_of_date:
            date_str = as_of_date
        else:
            date_str = datetime.now().strftime("%Y-%m-%d")

        state = self.get_balance_at_date(date_str)

        print("=" * 50)
        print("本息计算器 - 债务汇总")
        print("=" * 50)
        print(f"查询日期: {date_str}")
        print(f"年利率: {self.annual_rate * 100:.2f}%")
        print(f"日利率: {self.daily_rate * 100:.6f}%")
        print("-" * 50)
        print(f"本金余额:      ¥{state['principal']:,.2f}")
        print(f"累计未付利息:  ¥{state['accrued_interest']:,.2f}")
        print(f"总计欠款:      ¥{state['total_owed']:,.2f}")
        print("-" * 50)
        print(f"累计已付利息:  ¥{state['total_interest_paid']:,.2f}")
        print(f"累计已还本金:  ¥{state['total_principal_paid']:,.2f}")

        if state['last_transaction_date']:
            print(f"最近交易日期:  {state['last_transaction_date'].strftime('%Y-%m-%d')}")
            print(f"距离最近交易:  {state['days_since_last']} 天")

        print("-" * 50)

    def export_to_excel(self, filename: str = "loan_report.xlsx"):
        """导出完整报告到Excel"""
        if not self.transactions:
            print("没有交易记录可导出")
            return

        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            # 1. 交易记录表
            trans_data = []
            for trans in self.transactions:
                trans_data.append({
                    '日期': trans.date.strftime("%Y-%m-%d"),
                    '类型': trans.type.value,
                    '金额': trans.amount,
                    '描述': trans.description
                })

            trans_df = pd.DataFrame(trans_data)
            trans_df.to_excel(writer, sheet_name='交易记录', index=False)

            # 2. 关键日期债务汇总
            end_date = max(t.date for t in self.transactions)
            key_dates = [t.date for t in self.transactions]
            key_dates.append(end_date)
            key_dates.append(datetime.now())
            key_dates = sorted(set(key_dates))

            summary_data = []
            for date in key_dates:
                state = self.get_balance_at_date(date.strftime("%Y-%m-%d"))
                summary_data.append({
                    '日期': date.strftime("%Y-%m-%d"),
                    '本金余额': state['principal'],
                    '未付利息': state['accrued_interest'],
                    '总计欠款': state['total_owed']
                })

            summary_df = pd.DataFrame(summary_data)
            summary_df.to_excel(writer, sheet_name='关键日期汇总', index=False)

        print(f"报告已导出到: {filename}")


def interactive_demo():

    print("本息计算器开始运行")
    print("-" * 50)

    # 创建计算器
    rate = float(input("请输入年利率（如12%输入0.12）: ") or "0.12")
    start_date = input("请输入起始日期（YYYY-MM-DD，回车使用今天）: ") or datetime.now().strftime("%Y-%m-%d")

    tracker = DynamicLoanTracker(annual_rate=rate, start_date=start_date)

    while True:
        print("\n" + "-" * 50)
        print("请选择操作:")
        print("1. 查询指定日期债务")
        print("2. 添加新交易")
        print("3. 查看当前汇总")
        print("4. 导出到Excel")
        print("5. 批量从CSV导入")
        print("0. 退出")

        choice = input("请输入选择 (0-5): ").strip()

        if choice == '1':
            date = input("查询日期 (YYYY-MM-DD): ").strip()
            try:
                state = tracker.get_balance_at_date(date)
                print(f"\n{date} 债务状态:")
                print(f"  本金余额: ¥{state['principal']:,.2f}")
                print(f"  未付利息: ¥{state['accrued_interest']:,.2f}")
                print(f"  总计欠款: ¥{state['total_owed']:,.2f}")

                if state['days_since_last'] > 0:
                    print(f"  距离最后交易: {state['days_since_last']} 天")
                    daily_interest = state['principal'] * tracker.daily_rate
                    print(f"  每日新增利息: ¥{daily_interest:,.4f}")
            except Exception as e:
                print(f"查询失败: {e}")

        elif choice == '2':
            date = input("交易日期 (YYYY-MM-DD): ").strip()
            try:
                amount = float(input("金额（正数为借款，负数为还款）: "))
                desc = input("描述（可选）: ").strip()
                tracker.add_transaction(date, amount, desc)
            except Exception as e:
                print(f"添加交易失败: {e}")

        elif choice == '3':
            date = input("汇总日期（YYYY-MM-DD，回车使用今天）: ").strip() or datetime.now().strftime("%Y-%m-%d")
            tracker.print_summary(date)

        elif choice == '4':
            filename = input("Excel文件名（回车使用默认）: ").strip() or "loan_report.xlsx"
            tracker.export_to_excel(filename)

        elif choice == '5':
            filepath = r"D:\1japan\本息计算.csv"
            tracker.add_transactions_from_csv(filepath)

        elif choice == '0':
            print("退出程序")
            break

        else:
            print("无效选择")



interactive_demo()