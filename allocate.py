"""座位自动分配工具 - 从 Excel 导入订单，自动分配座位"""

import json
import sys
import argparse
from pathlib import Path
from openpyxl import Workbook, load_workbook

SCRIPT_DIR = Path(__file__).parent
CONFIG_PATH = SCRIPT_DIR / "config.json"
SEAT_MAP_PATH = SCRIPT_DIR / "seat_map.json"


def load_config():
    with open(CONFIG_PATH, "r", encoding="utf-8") as f:
        return json.load(f)


def load_seat_map():
    if SEAT_MAP_PATH.exists():
        with open(SEAT_MAP_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_seat_map(seat_map):
    with open(SEAT_MAP_PATH, "w", encoding="utf-8") as f:
        json.dump(seat_map, f, ensure_ascii=False, indent=2)


def calc_blocks(seats_per_row, aisles):
    """根据过道位置计算每排的座位区块列表。返回 [(start, end), ...]"""
    sorted_aisles = sorted(aisles)
    blocks = []
    start = 1
    for aisle_pos in sorted_aisles:
        blocks.append((start, aisle_pos))
        start = aisle_pos + 1
    blocks.append((start, seats_per_row))
    return blocks


def find_consecutive_empty(block_start, block_end, row, section, count, seat_map):
    """在指定区块内找连续 count 个空座，返回座位列表或 None"""
    consecutive = []
    for seat_num in range(block_start, block_end + 1):
        key = f"{section}-{row}-{seat_num}"
        if key not in seat_map:
            consecutive.append(key)
            if len(consecutive) == count:
                return consecutive
        else:
            consecutive = []
    return None


def allocate_seats(orders, config):
    """核心分配逻辑。orders: [(订单号, 票数量), ...]"""
    seat_map = load_seat_map()
    sections = config["sections"]
    rows = config["rows"]
    seats_per_row = config["seats_per_row"]
    blocks = calc_blocks(seats_per_row, config["aisles"])
    max_block_size = max(end - start + 1 for start, end in blocks)

    results = []
    errors = []

    for order_id, ticket_count in orders:
        if ticket_count > max_block_size:
            errors.append(f"订单 {order_id}: 票数 {ticket_count} 超过最大区块容量 {max_block_size}，无法分配")
            results.append((order_id, ticket_count, None))
            continue

        allocated = None
        for section in sections:
            if allocated:
                break
            for row in range(1, rows + 1):
                if allocated:
                    break
                for block_start, block_end in blocks:
                    seats = find_consecutive_empty(block_start, block_end, row, section, ticket_count, seat_map)
                    if seats:
                        for key in seats:
                            seat_map[key] = order_id
                        allocated = seats
                        break

        if allocated:
            results.append((order_id, ticket_count, allocated))
        else:
            errors.append(f"订单 {order_id}: 剩余座位不足，无法分配 {ticket_count} 张票")
            results.append((order_id, ticket_count, None))

    return results, errors, seat_map


def read_orders(excel_path):
    """从 Excel 读取订单列表，返回 [(订单号, 票数量), ...]"""
    wb = load_workbook(excel_path, read_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    if not rows:
        return []

    # 检测是否有表头：第一行第二列不是数字则视为表头
    first_row = rows[0]
    start_idx = 0
    if len(first_row) >= 2 and not isinstance(first_row[1], (int, float)):
        start_idx = 1

    orders = []
    for row in rows[start_idx:]:
        if len(row) >= 2 and row[0] is not None and row[1] is not None:
            order_id = str(row[0]).strip()
            ticket_count = int(row[1])
            orders.append((order_id, ticket_count))

    return orders


def write_results(results, output_path):
    """将分配结果写入 Excel"""
    wb = Workbook()
    ws = wb.active
    ws.title = "座位分配结果"
    ws.append(["订单号", "票数量", "座位信息"])

    for order_id, ticket_count, seats in results:
        if seats:
            seat_str = ", ".join(seats)
        else:
            seat_str = "分配失败"
        ws.append([order_id, ticket_count, seat_str])

    # 调整列宽
    ws.column_dimensions["A"].width = 15
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 50

    wb.save(output_path)


def show_status(config):
    """显示当前座位使用情况"""
    seat_map = load_seat_map()
    total = len(config["sections"]) * config["rows"] * config["seats_per_row"]
    used = len(seat_map)
    remaining = total - used

    print(f"总座位数: {total}")
    print(f"已分配: {used}")
    print(f"剩余: {remaining}")
    print(f"使用率: {used / total * 100:.1f}%")

    # 按区域统计
    section_usage = {}
    for key in seat_map:
        section = key.split("-")[0]
        section_usage[section] = section_usage.get(section, 0) + 1

    if section_usage:
        print("\n各区域使用情况:")
        for section in sorted(section_usage.keys()):
            section_total = config["rows"] * config["seats_per_row"]
            print(f"  {section}区: {section_usage[section]}/{section_total}")


def main():
    parser = argparse.ArgumentParser(description="座位自动分配工具")
    parser.add_argument("input", nargs="?", help="输入 Excel 文件路径")
    parser.add_argument("--output", "-o", help="输出文件路径 (默认: 座位分配结果.xlsx)")
    parser.add_argument("--status", action="store_true", help="查看当前座位使用情况")
    args = parser.parse_args()

    config = load_config()

    if args.status:
        show_status(config)
        return

    if not args.input:
        parser.print_help()
        sys.exit(1)

    input_path = Path(args.input)
    if not input_path.exists():
        print(f"错误: 文件 {input_path} 不存在")
        sys.exit(1)

    output_path = Path(args.output) if args.output else SCRIPT_DIR / "座位分配结果.xlsx"

    print(f"读取订单: {input_path}")
    orders = read_orders(input_path)
    if not orders:
        print("错误: 未读取到有效订单")
        sys.exit(1)

    print(f"共 {len(orders)} 个订单，开始分配座位...")
    results, errors, seat_map = allocate_seats(orders, config)

    # 输出结果
    for order_id, ticket_count, seats in results:
        if seats:
            print(f"  {order_id} ({ticket_count}张): {', '.join(seats)}")
        else:
            print(f"  {order_id} ({ticket_count}张): 分配失败")

    if errors:
        print("\n错误:")
        for err in errors:
            print(f"  {err}")

    # 保存
    write_results(results, output_path)
    save_seat_map(seat_map)
    print(f"\n结果已保存到: {output_path}")
    print(f"座位状态已更新: {SEAT_MAP_PATH}")


if __name__ == "__main__":
    main()
