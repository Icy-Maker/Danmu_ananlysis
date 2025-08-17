"""
B站弹幕爬虫脚本（基础接口版）
使用基础弹幕接口，无需Cookie，需求视频CID
可获取弹幕内容、视频内时间点、发送时间、颜色等详细信息
"""

import re
import requests
import pandas as pd
from bs4 import BeautifulSoup
import datetime
import sys
import xml.etree.ElementTree as ET
import time

# 设置系统默认编码为UTF-8
sys.stdout.reconfigure(encoding='utf-8')
sys.stderr.reconfigure(encoding='utf-8')


def parse_danmu_xml(xml_content):
    """解析XML格式的弹幕数据"""
    danmu_list = []
    try:
        # 使用ElementTree解析XML
        root = ET.fromstring(xml_content.decode('utf-8'))

        # 找到所有d标签
        for d in root.findall('.//d'):
            # 解析p属性
            p_attrs = d.attrib['p'].split(',')

            # 提取关键信息
            danmu_info = {
                'video_time': float(p_attrs[0]),  # 在视频中的时间点(秒)
                'mode': int(p_attrs[1]),  # 弹幕模式 (1-3滚动,4底部,5顶部)
                'font_size': int(p_attrs[2]),  # 字体大小
                'color': f"#{int(p_attrs[3]):06X}",  # 颜色代码
                'timestamp': int(p_attrs[4]),  # 发送时间戳
                'send_time': datetime.datetime.fromtimestamp(int(p_attrs[4])).strftime('%Y-%m-%d %H:%M:%S'),  # 发送时间
                'pool': int(p_attrs[5]),  # 弹幕池
                'user_crc': p_attrs[6],  # 用户ID的CRC32校验值
                'danmu_id': p_attrs[7],  # 弹幕ID
                'text': d.text.strip(),  # 弹幕内容
            }
            danmu_list.append(danmu_info)
    except Exception as e:
        print(f"解析XML失败: {str(e)}")
        # 尝试使用BeautifulSoup作为备选方案
        try:
            soup = BeautifulSoup(xml_content, 'lxml-xml')
            for d in soup.find_all('d'):
                p_attrs = d['p'].split(',')
                danmu_info = {
                    'video_time': float(p_attrs[0]),
                    'mode': int(p_attrs[1]),
                    'font_size': int(p_attrs[2]),
                    'color': f"#{int(p_attrs[3]):06X}",
                    'timestamp': int(p_attrs[4]),
                    'send_time': datetime.datetime.fromtimestamp(int(p_attrs[4])).strftime('%Y-%m-%d %H:%M:%S'),
                    'pool': int(p_attrs[5]),
                    'user_crc': p_attrs[6],
                    'danmu_id': p_attrs[7],
                    'text': d.text.strip(),
                }
                danmu_list.append(danmu_info)
            print("使用BeautifulSoup成功解析XML")
        except Exception as e2:
            print(f"备选解析方案也失败: {str(e2)}")
    return danmu_list


def get_danmu(bvid):
    """获取指定BV号的弹幕信息（使用基础接口）"""
    # 获取视频CID
    cid_url = f"https://api.bilibili.com/x/player/pagelist?bvid={bvid}&jsonp=jsonp"
    try:
        resp = requests.get(cid_url, headers={"User-Agent": "Mozilla/5.0"}, timeout=10)
        resp.raise_for_status()
        cid = resp.json()['data'][0]['cid']
        print(f"获取到CID: {cid}")
    except Exception as e:
        print(f"获取CID失败: {str(e)}")
        return []

    # 获取基础弹幕
    base_url = f"https://api.bilibili.com/x/v1/dm/list.so?oid={cid}"
    try:
        start_time = time.time()
        danmu_resp = requests.get(
            base_url,
            headers={
                "User-Agent": "Mozilla/5.0",
                "Referer": f"https://www.bilibili.com/video/{bvid}"
            },
            timeout=15
        )
        danmu_resp.encoding = 'utf-8'

        if danmu_resp.status_code != 200:
            print(f"获取弹幕失败，状态码: {danmu_resp.status_code}")
            return []

        # 解析XML
        danmus = parse_danmu_xml(danmu_resp.content)
        elapsed_time = time.time() - start_time
        print(f"获取并解析 {len(danmus)} 条弹幕，耗时 {elapsed_time:.2f} 秒")
        return danmus
    except Exception as e:
        print(f"获取弹幕失败: {str(e)}")
        return []


def main():
    """主函数"""
    # 输入视频BV号
    input_bvid = input("请输入B站视频BV号: ").strip()

    # 验证BV号格式
    if not re.match(r'BV\w{10}', input_bvid):
        print("错误：无效的BV号格式！")
        return

    try:
        print("开始获取弹幕...")
        danmus = get_danmu(input_bvid)

        if not danmus:
            print("未获取到任何弹幕，请检查视频BV号或网络连接")
            return

        # 创建DataFrame
        df = pd.DataFrame(danmus)

        # 保存Excel
        output_path = r"D:\bilibili_danmu_details.xlsx"
        # 选择要保存的列
        columns_to_save = [
            'video_time', 'send_time', 'text',
            'color', 'mode', 'user_crc', 'danmu_id'
        ]
        df[columns_to_save].to_excel(output_path, index=False, engine='openpyxl')
        print(f"详细弹幕数据已保存至: {output_path}")

        # 显示统计信息
        print("\n弹幕统计信息:")
        print(f"- 最早弹幕时间: {df['send_time'].min()}")
        print(f"- 最新弹幕时间: {df['send_time'].max()}")
        print(f"- 弹幕时间范围: {df['video_time'].min():.1f}秒 - {df['video_time'].max():.1f}秒")
        print(f"- 弹幕数量分布:")
        print(df['mode'].value_counts().rename({
            1: '滚动弹幕',
            4: '底部弹幕',
            5: '顶部弹幕'
        }))

    except Exception as e:
        print(f"执行过程中出错: {str(e)}")
        import traceback
        traceback.print_exc()


if __name__ == "__main__":
    main()