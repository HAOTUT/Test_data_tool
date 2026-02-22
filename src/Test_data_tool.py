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


import requests  # 新增：导入请求库，需要先装：pip3.13 install requests


def test_register_api():
    """
    核心功能：用生成的测试数据批量测试用户注册接口，记录测试结果到Excel
    """
    # ========== 1. 读取生成的测试数据（data文件夹下的测试用户数据.xlsx） ==========
    src_path = os.path.dirname(os.path.abspath(__file__))
    project_root = os.path.dirname(src_path)
    data_path = os.path.join(project_root, "data")
    data_file = os.path.join(data_path, "测试用户数据.xlsx")

    try:
        # 读取生成的100条测试数据
        test_data_df = pd.read_excel(data_file, engine="openpyxl")
        print(f"✅ 成功读取{len(test_data_df)}条测试数据，开始测试注册接口...")
    except FileNotFoundError:
        print("❌ 未找到测试数据文件，请先运行generate_test_data生成数据！")
        return

    # ========== 2. 批量测试注册接口，记录结果 ==========
    test_results = []  # 存储每条用例的测试结果
    register_url = "http://httpbin.org/post"  # 模拟注册接口

    for index, row in test_data_df.iterrows():
        # 构造接口请求参数（和测试数据字段对应）
        payload = {
            "name": row["测试用户姓名"],
            "phone": row["测试手机号"],
            "email": row["测试邮箱"],
            "address": row["测试收货地址"]
        }

        try:
            # 发送注册请求（模拟接口测试）
            response = requests.post(
                url=register_url,
                json=payload,
                timeout=10
            )

            # 测试断言（核心：验证接口返回是否符合预期）
            # 断言1：响应状态码为200
            assert response.status_code == 200
            # 断言2：返回的参数和请求参数一致（验证接口是否正确接收数据）
            assert response.json()["json"]["name"] == row["测试用户姓名"]
            assert response.json()["json"]["phone"] == row["测试手机号"]

            # 断言通过 → 测试通过
            test_results.append({
                "用例名称": f"注册接口-用户{index + 1}",
                "请求参数": str(payload),
                "是否通过": True
            })
            print(f"✅ 用例{index + 1}：测试通过")

        except AssertionError:
            # 断言失败 → 测试未通过
            test_results.append({
                "用例名称": f"注册接口-用户{index + 1}",
                "请求参数": str(payload),
                "是否通过": False
            })
            print(f"❌ 用例{index + 1}：测试未通过（断言失败）")
        except Exception as e:
            # 其他错误（如网络问题）→ 测试未通过
            test_results.append({
                "用例名称": f"注册接口-用户{index + 1}",
                "请求参数": str(payload),
                "是否通过": False
            })
            print(f"❌ 用例{index + 1}：测试未通过（错误：{str(e)}）")

    # ========== 3. 把测试结果保存到data文件夹（供analyze_test_result分析） ==========
    result_df = pd.DataFrame(test_results)
    result_file = os.path.join(data_path, "测试结果.xlsx")
    result_df.to_excel(result_file, index=False, engine="openpyxl")
    print(f"\n✅ 接口测试完成！测试结果已保存到：{result_file}")
    return result_df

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
    # 1.生成测试数据（自动保存到项目根目录的data文件夹）
    generate_test_data(num=100)

    # 2.用生成的数据批量测试注册接口（生成测试结果.xlsx）
    test_register_api()

    # 3.分析测试结果（需先把测试结果.xlsx放到项目根目录的data文件夹，再取消注释）
    analyze_test_result(file_name="测试结果.xlsx")