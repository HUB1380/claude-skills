"""
FMP 批量约车自动化脚本
用法：
  py -3 fmp_reserve.py update-excel --start 2026-03-30 --end 2026-03-31
  py -3 fmp_reserve.py upload
  py -3 fmp_reserve.py approve --start 2026-03-30 --end 2026-03-31
  py -3 fmp_reserve.py all --start 2026-03-30 --end 2026-03-31
"""

import sys
import io
import argparse
import subprocess
import time
from datetime import datetime, timedelta

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

# ============================================================
# 固定配置
# ============================================================
EXCEL_PATH = r'D:\360MoveData\Users\zhang\Documents\任务预约导入.xlsx'
CHROME_PROFILE = r'C:\Users\zhang\.claude\chrome_profile'
RESERVE_URL = 'https://fmp.momenta.works/reserveVehicle'
APPROVE_URL = 'https://fmp.momenta.works/newTaskManage/Others'

DEFAULT_PLATES = [
    'P301008620-A86517',
    'C100108620-B21984',
    'C255108620-A67835',
    'C095108620-J99999',
    'C100108620-B09704',
    'P201008620-S22065',
    'C001068620-D73690',
    'C001068620-D12322',
    'C001068620-D73689',
    '浙B947JD',
]

FIXED_FIELDS = {
    'timezone':   '北京',
    'task_name':  'APA测试',
    'city':       '长春',
    'product':    'APA',
    'project':    '庙香山',
    'cost':       '庙香山',
    'need_road':  False,
    'road_person': None,
    'safety':     '共用',
    'rmp':        'tao.jiang,xi.zhang.ext',
    'comments':   None,
    'tag':        None,
    'wf1_name':   None,
    'wf1_desc':   '描述',
    'wf2_name':   None,
    'wf2_desc':   '描述',
}


# ============================================================
# Step 1: 修改 Excel
# ============================================================
def update_excel(start_date: str, end_date: str, plates=None):
    """生成约车Excel，每辆车每天两段：白班09:00-21:00，夜班21:00-23:59"""
    import openpyxl

    if plates is None:
        plates = DEFAULT_PLATES

    start = datetime.strptime(start_date, '%Y-%m-%d')
    end   = datetime.strptime(end_date,   '%Y-%m-%d')

    # 生成所有 (date, start_dt, end_dt) 时段
    slots = []
    cur = start
    while cur <= end:
        day_start = cur.replace(hour=9,  minute=0,  second=0)
        day_end   = cur.replace(hour=21, minute=0,  second=0)
        night_end = cur.replace(hour=23, minute=59, second=0)
        slots.append((day_start, day_end))
        slots.append((day_end,   night_end))
        cur += timedelta(days=1)

    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb.active

    # 删除旧数据行，保留表头
    ws.delete_rows(2, ws.max_row)

    fmt = r'yyyy\-mm\-dd\ hh:mm:ss'
    f = FIXED_FIELDS
    for s, e in slots:
        for plate in plates:
            row = (
                s, e,
                f['timezone'], plate, f['task_name'], f['city'],
                f['product'], f['project'], f['cost'],
                f['need_road'], f['road_person'], f['safety'],
                f['rmp'], f['comments'], f['tag'],
                f['wf1_name'], f['wf1_desc'], f['wf2_name'], f['wf2_desc'],
            )
            ws.append(row)

    # 统一时间列格式
    for row in ws.iter_rows(min_row=2, max_col=2):
        for cell in row:
            cell.number_format = fmt

    wb.save(EXCEL_PATH)
    total = len(slots) * len(plates)
    print(f'Excel已更新：{start_date} 至 {end_date}，{len(plates)} 辆车，共 {total} 条记录')
    return total


# ============================================================
# Step 2: 上传批量预约
# ============================================================
def upload():
    """打开FMP约车页面，点击Batch reservation，上传Excel，读取结果"""
    from playwright.sync_api import sync_playwright

    results = {'success': 0, 'fail': 0, 'errors': []}

    with sync_playwright() as p:
        browser = p.chromium.launch_persistent_context(
            user_data_dir=CHROME_PROFILE,
            channel='chrome',
            headless=False,
            args=['--start-maximized', '--disable-features=BlockThirdPartyCookies',
                  '--disable-blink-features=AutomationControlled'],
            ignore_default_args=['--enable-automation']
        )
        page = browser.pages[0] if browser.pages else browser.new_page()
        page.goto(RESERVE_URL, wait_until='domcontentloaded')
        print('等待约车页面加载...')

        # 等待页面加载（最多3分钟）
        for i in range(36):
            time.sleep(5)
            if page.query_selector('text=Batch reservation'):
                print('页面加载完成')
                break
            if page.query_selector('text=Try Again') or page.query_selector('text=Login Failed'):
                page.click('text=Try Again')
                print(f'重试登录... {(i+1)*5}s')
            else:
                print(f'等待... {(i+1)*5}s')
        else:
            print('页面加载超时')
            browser.close()
            return results

        # 点击 Batch reservation
        page.click('text=Batch reservation')
        time.sleep(2)

        # 上传文件
        with page.expect_file_chooser() as fc_info:
            page.click('button:has-text("Upload")')
        fc_info.value.set_files(EXCEL_PATH)
        print('文件已上传，等待处理结果...')
        time.sleep(8)

        # 读取结果
        modal_text = page.evaluate('''
            () => {
                const modal = document.querySelector(".ant-modal-body");
                return modal ? modal.innerText : "";
            }
        ''')

        lines = [l.strip() for l in modal_text.split('\n') if l.strip()]
        for line in lines:
            if '失败' in line:
                results['fail'] += 1
                results['errors'].append(line)
            elif '成功' in line or ('条' in line and '失败' not in line):
                pass

        # 统计：没有失败信息则全部成功
        if not results['errors']:
            print('上传结果：全部成功（无失败记录）')
        else:
            print(f'上传结果：{results["fail"]} 条失败')
            for err in results['errors'][:10]:
                print(f'  {err}')
            if len(results['errors']) > 10:
                print(f'  ...共 {len(results["fail"])} 条失败')

        time.sleep(5)
        browser.close()

    return results


# ============================================================
# Step 3: 批量审批派发
# ============================================================
def approve(start_date: str, end_date: str):
    """打开FMP任务页，筛选日期，100条/页，全选，批量派发"""
    from playwright.sync_api import sync_playwright

    with sync_playwright() as p:
        browser = p.chromium.launch_persistent_context(
            user_data_dir=CHROME_PROFILE,
            channel='chrome',
            headless=False,
            args=['--start-maximized', '--disable-features=BlockThirdPartyCookies',
                  '--disable-blink-features=AutomationControlled'],
            ignore_default_args=['--enable-automation']
        )
        page = browser.pages[0] if browser.pages else browser.new_page()
        page.goto(APPROVE_URL, wait_until='domcontentloaded')
        print('等待任务页面加载...')

        # 等待页面加载（最多3分钟）
        for i in range(36):
            time.sleep(5)
            if page.query_selector('text=Just check my tasks'):
                print('页面加载完成')
                break
            if page.query_selector('text=Try Again') or page.query_selector('text=Login Failed'):
                page.click('text=Try Again')
                print(f'重试登录... {(i+1)*5}s')
            else:
                print(f'等待... {(i+1)*5}s')
        else:
            print('页面加载超时')
            browser.close()
            return False

        # 1. Just check my tasks
        page.locator('text=Just check my tasks').click()
        time.sleep(2)

        # 2. 设置日期范围
        date_inputs = page.query_selector_all('.ant-picker-input input')
        date_inputs[0].click(); date_inputs[0].fill(start_date); page.keyboard.press('Enter')
        time.sleep(0.5)
        date_inputs[1].click(); date_inputs[1].fill(end_date); page.keyboard.press('Enter')
        time.sleep(2)
        print(f'日期筛选：{start_date} → {end_date}')

        # 3. 改成100条/页
        page.evaluate('window.scrollTo(0, document.body.scrollHeight)')
        time.sleep(1)
        page.query_selector('.ant-pagination-options .ant-select-selector').click()
        time.sleep(1)
        clicked = page.evaluate('''() => {
            const items = document.querySelectorAll(".ant-select-item");
            for (const item of items) {
                if (item.innerText.includes("100")) { item.click(); return item.innerText; }
            }
            return "not found";
        }''')
        print(f'每页显示：{clicked}')
        time.sleep(2)

        rows = page.query_selector_all('table tbody tr')
        print(f'共显示 {len(rows)} 条任务')

        # 4. 滚回顶部全选
        page.evaluate('window.scrollTo(0, 0)')
        time.sleep(0.5)
        page.evaluate('() => { const cb=document.querySelector("table thead tr th .ant-checkbox-input"); if(cb) cb.click(); }')
        time.sleep(1)

        selected = page.query_selector_all('table tbody tr .ant-checkbox-checked')
        print(f'可派发任务：{len(selected)} 条')

        if len(selected) == 0:
            print('无需派发（可能已全部完成）')
            browser.close()
            return True

        # 5. 批量派发
        page.locator('text=Batch assign').click()
        time.sleep(3)

        ok = page.query_selector('text=Batch assign successful')
        if ok:
            print(f'批量派发成功！共派发 {len(selected)} 条')
        else:
            print('派发结果请查看浏览器窗口')

        time.sleep(10)
        browser.close()
        return bool(ok)


# ============================================================
# 主入口
# ============================================================
def main():
    parser = argparse.ArgumentParser(description='FMP批量约车自动化')
    parser.add_argument('action', choices=['update-excel', 'upload', 'approve', 'all'])
    parser.add_argument('--start', help='开始日期 YYYY-MM-DD')
    parser.add_argument('--end',   help='结束日期 YYYY-MM-DD')
    parser.add_argument('--plates', nargs='+', help='车牌列表（可选，默认使用配置）')
    args = parser.parse_args()

    plates = args.plates or DEFAULT_PLATES

    if args.action == 'update-excel':
        update_excel(args.start, args.end, plates)

    elif args.action == 'upload':
        upload()

    elif args.action == 'approve':
        approve(args.start, args.end)

    elif args.action == 'all':
        print('=== Step 1: 修改Excel ===')
        update_excel(args.start, args.end, plates)

        print('\n=== Step 2: 上传预约 ===')
        upload()

        print('\n=== Step 3: 批量审批 ===')
        approve(args.start, args.end)

        print('\n=== 全部完成 ===')


if __name__ == '__main__':
    main()
