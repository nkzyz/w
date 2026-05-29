import uuid
import json
import time
from curl_cffi import requests
import pandas as pd
import os
import sys
import requests
from PIL import Image as PILImage
from openpyxl.drawing.image import Image as XLImage
import pillow_avif  # 必须导入，用于支持 AVIF
from openpyxl import load_workbook



# =========================
# 基础配置
# =========================

SEARCH_URL = "https://api-hyper.walmartmobile.cn/search/frontapi/search/list"

PRICE_URL = "https://api-hyper.walmartmobile.cn/social-web/frontapi/searchresult/mp/pricestock/list"

COMMON_HEADERS = {
    "User-Agent": "WalMartApp/1 CFNetwork/1410.1 Darwin/22.6.0",
    "X-PLATFORM": "ios",
    "X-APP-VERSION": "1.19.1",
    "X-DEVICE-BRAND": "Apple",
    "X-DEVICE-MODEL": "iPhone 8",
    "device_id": "2005010B-EBD1-4E25-AC7A-1E12B1FDBFEF",
    "deviceId": "2005010B-EBD1-4E25-AC7A-1E12B1FDBFEF",
    "Accept": "*/*",
    "Accept-Language": "zh-CN,zh-Hans;q=0.9",
    "Content-Type": "application/json",
    "Location": "113.019717,28.252923",
    "latitude": "28.252923",
    "longitude": "113.019717",
    "Cookie": "ut="
}

# =========================
# 搜索商品
# =========================
# 定义要保存的Excel文件名
file_name = '价格信息表.xlsx'


# 获取 exe 所在目录（打包后）/ 当前脚本目录（开发时）
exe_dir = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else os.path.dirname(os.path.abspath(__file__))

file_path = os.path.join(exe_dir, file_name)
item_file_path = os.path.join(exe_dir, '商品名称表.xlsx') # strip() 去除可能多输入的空格

#要保存的图片文件夹
image_dir = 'output_jpg'
image_dir = os.path.join(exe_dir,image_dir)
os.makedirs(image_dir, exist_ok=True)

if os.path.exists(item_file_path):

    # 准备当前 goods_map 里的新数据，转换为列表字典格式方便后续处理
    new_data = []



    search_headers = COMMON_HEADERS.copy()
    search_headers["WMRequestId"] = str(uuid.uuid4()).upper()



    # 读取Excel文件，请将 'your_file.xlsx' 替换为你的实际文件名
    item_df = pd.read_excel(item_file_path)

    # 提取“商品”列的所有名称
    product_names = item_df['商品']

    # 依次处理所有商品名称
    for keyword in product_names:


        page_num = 1
        page_size = 20

        goods_map = {}
        mp_ids = []
        goods_picurl = []


        while True:
            search_payload = {
                "provinceCode": "430000",
                "cityCode": "430100",
                "areaCode": "430105",

                "sids": [
                    "10144",
                    "2509110000918808",
                    "2502280001012839",
                    "2506110000094568"
                ],

                "pageSize": 20,
                "pageNum": page_num,

                "preview": "1",
                "historyType": "0",
                "keyword": keyword,

                "positioner": "20232-1-2.603545,20232-5-2.603545,20211-3-13.022674,2506100000068173-4-2133.446134",

                "searchRequestType": "3",

                "latitude": 28.252923,
                "longitude": 113.019717,

                "expList": []
            }

            search_resp = requests.post(
                SEARCH_URL,
                headers=search_headers,
                json=search_payload,

            )

            #impersonate="safari_ios"
            search_json = search_resp.json()

            # =========================
            # 提取商品
            # =========================

            data = search_json.get("data", {})
            goods_list = search_json.get("data", {}).get("productList", [])



            for item in goods_list:

                mp_id = item["mpId"]
                mp_name = item["mpName"]
                url600 = item["url600"]

                goods_map[mp_id] = {
                    "name": mp_name
                }

                mp_ids.append(mp_id)

                avif_path = os.path.join(image_dir, f"{mp_id}.avif")
                jpg_path = os.path.join(image_dir, f"{mp_id}.jpg")

                # 1. 下载
                r = requests.get(url600, headers=search_headers, timeout=20)
                with open(avif_path, "wb") as f:
                    f.write(r.content)

                # 2. 转 JPG
                img = PILImage.open(avif_path).convert("RGB")
                img.save(jpg_path, "JPEG", quality=95)

            print("搜索到商品数量:", len(mp_ids))

            # =========================
            # 请求价格接口
            # =========================

            price_headers = COMMON_HEADERS.copy()
            price_headers["WMRequestId"] = str(uuid.uuid4()).upper()

            params = {
                "activityPlatform": 1,
                "areaCode": "430105",
                "cityCode": "430100",
                "priceType": 7,
                "pricingMethod": 1,
                "provinceCode": "430000",
                "queryHermesTag": 1,
                "stockType": 3,
                "positioner": "20232-1-2.603545,20232-5-2.603545,20211-3-13.022674,2506100000068173-4-2133.446134"
            }

            # ids[]
            params["ids[]"] = mp_ids

            # sids[]
            params["sids[]"] = [
                "10144",
                "2509110000918808",
                "2502280001012839",
                "2506110000094568"
            ]

            price_resp = requests.get(
                PRICE_URL,
                headers=price_headers,
                params=params,

            )

            #impersonate = "safari_ios"
            price_json = price_resp.json()

            # =========================
            # 合并价格
            # =========================

            for item in price_json["data"]:

                mp_id = item["mpId"]

                if mp_id in goods_map:
                    goods_map[mp_id]["mp_id"] = mp_id
                    goods_map[mp_id]["price"] = item.get("salePriceWithTax")
                    goods_map[mp_id]["origin_price"] = item.get("strikeThroughPrice")
                    goods_map[mp_id]["stock"] = item.get("stockNum")

            # 是否还有下一页
            has_more = data.get("hasMore", False)

            if not has_more:
                break

            page_num += 1

            time.sleep(0.5)

        # =========================
        # 保存结果
        # =========================

        for mp_id, item in goods_map.items():
            new_data.append({
                "商品名称": item.get("name"),
                "商品ID": item.get("mp_id"),
                "价格": item.get("price"),
                "库存": item.get("stock")
            })

    # =========================
    # 保存文件
    # =========================

    # 将新数据转换为 DataFrame
    new_df = pd.DataFrame(new_data)


    # 判断文件是否存在
    if os.path.exists(file_path):
        print(f"检测到 '{file_path}' 已存在，正在读取并追加数据...")
        # 读取原有的表格数据
        existing_df = pd.read_excel(file_path,engine="openpyxl")
        # 将原有数据与新增数据合并（ignore_index=True 用于重置行索引）
        combined_df = pd.concat([existing_df, new_df], ignore_index=True)
        # 将合并后的完整数据重新写入文件
        combined_df.to_excel(file_path, index=False, engine="openpyxl")
    else:
        print(f"未找到 '{file_path}'，正在新建表格并保存数据...")
        # 直接将新数据写入，创建新文件
        new_df.to_excel(file_path, index=False, engine="openpyxl")


    # =========================
    # 再插入图片
    # =========================

    wb = load_workbook(file_path)
    ws = wb.active

    # 在最前面插入一列
    ws.insert_cols(1)

    # 表头
    ws["A1"] = "图片"

    # 找到 id 列
    id_col = None

    for cell in ws[1]:
        if cell.value == "商品ID":
            id_col = cell.column
            break

    # 遍历每一行
    for row in range(2, ws.max_row + 1):

        mp_id = str(ws.cell(row=row, column=id_col).value)

        # 图片路径
        image_path = os.path.join(image_dir, f"{mp_id}.jpg")

        # 图片存在才插入
        if os.path.exists(image_path):

            img = XLImage(image_path)

            # 设置图片大小
            img.width = 80
            img.height = 80

            # 插入图片
            ws.add_image(img, f"A{row}")

            # 调整行高
            ws.row_dimensions[row].height = 65

    # 调整列宽
    ws.column_dimensions["A"].width = 15

    # 保存
    wb.save(file_path)

    print("Excel生成完成")
else:
    print(f"错误：找不到名为'商品名称表.xlsx'的文件，请检查文件名是否输入正确！")
