import json
import time

# 只针对题号5进行质检
if __name__ == "__main__":
    # 读取数据
    with open("化学长文本数据.json", "r", encoding="utf-8") as f:
        data = json.load(f)

    # 题号5在索引4的位置
    item = data[4]
    print(f"题号: {item.get('题号', '')}")
    print(f"问题: {item.get('问题', '')[:100]}...")
    print(f"答案: {item.get('答案', '')}")
    print()

    # 使用脚本中的函数进行质检
    from 质检脚本 import quality_check_single

    print("开始质检题号5...")
    start_time = time.time()

    result = quality_check_single(item, 4)

    elapsed_time = time.time() - start_time
    print(f"\n质检完成，耗时: {elapsed_time:.1f}秒")
    print("\n" + "="*60)
    print("质检结果:")
    print("="*60)
    print(result)

    # 保存结果
    output = {
        "题号": "5",
        "质检结果": result,
        "success": True,
        "索引": 4
    }

    from 质检脚本 import save_to_excel
    save_to_excel([output], "质检结果_题号5.xlsx")
    print("\n结果已保存到: 质检结果_题号5.xlsx")
