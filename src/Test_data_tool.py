# 测试数据生成与测试结果分析工具（最终版：输出到项目根目录的data文件夹）
from faker import Faker
import pandas as pd
import os

fake = Faker("zh_CN")


def generate_test_data(num=100):
    """生成测试数据并保存到项目根目录的data文件夹"""
    user_data_list = []
    for i in range(num):
        single_user = {
            "测试用例ID": f"TC-{1000 + i}",
            "测试用户姓名": fake.name(),
            "测试手机号": fake.phone_number(),
            "测试邮箱": fake.email(),
            "测试收货地址": fake.address().replace("\n", " ")
        }
        user_data_list.append(single_user)

    data_df = pd.DataFrame(user_data_list)

    # 1. 获取当前文件（Test_data_tool.py）所在的src目录路径
    src_path = os.path.dirname(os.path.abspath(__file__))
    # 2. 获取src的上级目录 = 项目根目录
    project_root = os.path.dirname(src_path)
    # 3. 拼接项目根目录下的data文件夹路径
    data_path = os.path.join(project_root, "data")

    # 自动创建data文件夹（不存在则创建）
    if not os.path.exists(data_path):
        os.makedirs(data_path)

    # 拼接Excel保存路径（根目录data下）
    excel_path = os.path.join(data_path, "测试用户数据.xlsx")

    data_df.to_excel(excel_path, index=False, engine="openpyxl")
    print(f"✅ 测试数据生成成功！")
    print(f"📁 文件保存位置：{excel_path}")
    print(f"📊 共生成 {num} 条测试用户数据")
    return data_df


def analyze_test_result(file_name="测试结果.xlsx"):
    """分析项目根目录data文件夹下的测试结果Excel"""
    src_path = os.path.dirname(os.path.abspath(__file__))
    project_root = os.path.dirname(src_path)
    data_path = os.path.join(project_root, "data")

    file_path = os.path.join(data_path, file_name)

    try:
        result_df = pd.read_excel(file_path, engine="openpyxl")
        if "是否通过" not in result_df.columns:
            print("❌ 错误：Excel文件中未找到「是否通过」列，请检查列名！")
            return None

        total_case = len(result_df)
        pass_case = result_df["是否通过"].sum()
        pass_rate = round((pass_case / total_case) * 100, 2)

        print("\n" + "-" * 30)
        print("📊 测试结果分析报告")
        print("-" * 30)
        print(f"总测试用例数：{total_case} 条")
        print(f"通过用例数：{pass_case} 条")
        print(f"未通过用例数：{total_case - pass_case} 条")
        print(f"测试通过率：{pass_rate} %")
        print("-" * 30)
        return pass_rate

    except FileNotFoundError:
        print(f"❌ 错误：未找到文件「{file_path}」，请先把测试结果Excel放到项目根目录的data文件夹里！")
    except Exception as e:
        print(f"❌ 分析失败，错误原因：{str(e)}")


if __name__ == "__main__":
    # 生成测试数据（自动保存到项目根目录的data文件夹）
    generate_test_data(num=100)

    # 分析测试结果（需先把测试结果.xlsx放到项目根目录的data文件夹，再取消注释）
    # analyze_test_result(file_name="测试结果.xlsx")