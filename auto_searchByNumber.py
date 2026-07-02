import time
import os
import glob
import yaml
import openpyxl
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
import pandas as pd


def load_config():
    with open('config.yaml', 'r', encoding='utf-8') as f:
        return yaml.safe_load(f)


def load_contract_data():
    """从 Excel 文件加载合同数据，返回合同号和对应日期范围的列表"""
    df = pd.read_excel('source_data/25年专区.xlsx')
    contracts = []
    for _, row in df.iterrows():
        contract_number = str(row['合同号']).strip() if pd.notna(row['合同号']) else None
        if not contract_number:
            continue

        # 处理可能包含多个合同号的情况（用换行分隔）
        contract_numbers = [n.strip() for n in contract_number.split('\n') if n.strip()]

        # 获取日期并格式化为 YYYY-MM-DD
        start_date = pd.Timestamp(row['接入日期']).strftime('%Y-%m-%d') if pd.notna(row['接入日期']) else None
        end_date = pd.Timestamp(row['首个项目发布日期']).strftime('%Y-%m-%d') if pd.notna(row['首个项目发布日期']) else None

        for cn in contract_numbers:
            contracts.append({
                'contract_number': cn,
                'start_date': start_date,
                'end_date': end_date
            })
    return contracts


def create_chrome_driver(download_dir):
    print("正在初始化 Chrome WebDriver...")
    options = Options()
    options.binary_location = r'C:\Program Files\Google\Chrome\Application\chrome.exe'
    options.add_argument('--no-sandbox')
    options.add_argument('--disable-dev-shm-usage')
    options.add_argument('--start-maximized')
    options.add_argument('--disable-blink-features=AutomationControlled')

    prefs = {
        "download.default_directory": download_dir,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True
    }
    options.add_experimental_option("prefs", prefs)

    service = Service(r'C:\Users\32300\.cache\selenium\chromedriver\win64\148.0.7778.178\chromedriver.exe')
    print("  启动 Chrome 浏览器...")
    driver = webdriver.Chrome(service=service, options=options)
    print("  Chrome WebDriver 初始化完成")
    return driver


def wait_mask_disappear(driver, timeout=10):
    """等待遮罩层消失"""
    try:
        WebDriverWait(driver, timeout).until(
            EC.invisibility_of_element_located((By.CSS_SELECTOR, '.mini-mask-background, .mini-mask, .mask'))
        )
    except Exception:
        pass


def wait_and_click(driver, by, value, timeout=10):
    wait_mask_disappear(driver)
    element = WebDriverWait(driver, timeout).until(
        EC.element_to_be_clickable((by, value))
    )
    try:
        element.click()
    except Exception:
        driver.execute_script("arguments[0].click();", element)
    return element


def get_latest_download(download_dir):
    """获取下载目录中最新的Excel文件"""
    excel_files = glob.glob(os.path.join(download_dir, "*.xlsx"))
    excel_files.extend(glob.glob(os.path.join(download_dir, "*.xls")))
    if not excel_files:
        return None
    return max(excel_files, key=os.path.getctime)


def consolidate_to_master(contract_number, download_dir, master_file="汇总表.xlsx"):
    """将导出的数据汇总到总表，返回是否成功"""
    latest_file = get_latest_download(download_dir)
    if not latest_file:
        print(f"  未找到下载的文件")
        return False

    print(f"  读取下载文件: {latest_file}")

    try:
        df = pd.read_excel(latest_file)

        # 检查数据是否为空
        if df.empty:
            print(f"  数据为空，跳过汇总")
            os.remove(latest_file)
            return False

        if os.path.exists(master_file):
            with pd.ExcelWriter(master_file, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                sheet_name = contract_number[:31]
                df.to_excel(writer, sheet_name=sheet_name, index=False)
        else:
            with pd.ExcelWriter(master_file, engine='openpyxl') as writer:
                sheet_name = contract_number[:31]
                df.to_excel(writer, sheet_name=sheet_name, index=False)

        print(f"  已添加到总表: {master_file} -> Sheet: {sheet_name}")

        os.remove(latest_file)
        print(f"  已删除原始下载文件")
        return True

    except Exception as e:
        print(f"  汇总失败: {e}")
        return False


def main():
    config = load_config()
    contracts = load_contract_data()

    download_dir = os.path.join(os.getcwd(), "downloads")
    os.makedirs(download_dir, exist_ok=True)

    master_file = config.get('output', {}).get('master_file', '汇总表.xlsx')
    if os.path.exists(master_file):
        os.remove(master_file)

    # 记录数据为空的合同
    empty_contracts = []

    print(f"加载了 {len(contracts)} 个合同编号")
    print(f"下载目录: {download_dir}")
    print(f"汇总文件: {master_file}")

    driver = create_chrome_driver(download_dir)
    wait = WebDriverWait(driver, 15)

    try:
        url = "https://oa.epoint.com.cn/epoint-projectmanage-web/frame/fui/pages/themes/grace/grace?pageId=grace"
        print(f"正在访问: {url}")
        driver.get(url)
        print("页面加载完成")

        print("请扫码登录...")
        WebDriverWait(driver, 120).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, 'li[data-id="00050007"]'))
        )
        print("登录成功！")

        print("点击项目集菜单...")
        wait_and_click(driver, By.CSS_SELECTOR, 'li[data-id="00050007"]')
        print("项目集菜单点击完成，等待页面加载...")
        time.sleep(5)

        wait_mask_disappear(driver, 15)

        print("查找并切换到 iframe...")
        driver.switch_to.default_content()

        switched = False
        for attempt in range(3):
            print(f"  第 {attempt+1} 次尝试查找 iframe...")
            time.sleep(3)
            iframes = driver.find_elements(By.TAG_NAME, 'iframe')
            print(f"  找到 {len(iframes)} 个 iframe")
            for idx, iframe in enumerate(iframes):
                try:
                    driver.switch_to.frame(iframe)
                    test = driver.find_elements(By.CSS_SELECTOR, 'input#contractnumber\\$text')
                    if test:
                        print(f"  已切换到 iframe[{idx}]，找到搜索框")
                        switched = True
                        break
                    driver.switch_to.default_content()
                except Exception:
                    driver.switch_to.default_content()
            if switched:
                break

        if not switched:
            print("  未找到包含搜索框的 iframe，尝试直接定位...")

        for i, contract in enumerate(contracts, 1):
            contract_number = contract['contract_number']
            start_date = contract['start_date']
            end_date = contract['end_date']

            # 检查日期是否有效
            if not start_date or not end_date:
                print(f"\n跳过第 {i}/{len(contracts)} 个合同编号: {contract_number} (日期不完整)")
                empty_contracts.append(contract_number)
                continue

            print(f"\n处理第 {i}/{len(contracts)} 个合同编号: {contract_number}")
            print(f"  日期范围: {start_date} ~ {end_date}")

            if i == 1:
                print("  首次加载，额外等待页面完全就绪...")
                time.sleep(10)
                wait_mask_disappear(driver, 30)

            print("  等待搜索框加载...")
            try:
                search_box = WebDriverWait(driver, 30).until(
                    EC.element_to_be_clickable((By.CSS_SELECTOR, 'input#contractnumber\\$text'))
                )
            except Exception:
                print("  搜索框未找到，重新切换 iframe...")
                driver.switch_to.default_content()
                iframes = driver.find_elements(By.TAG_NAME, 'iframe')
                for idx, iframe in enumerate(iframes):
                    try:
                        driver.switch_to.frame(iframe)
                        test = driver.find_elements(By.CSS_SELECTOR, 'input#contractnumber\\$text')
                        if test:
                            break
                        driver.switch_to.default_content()
                    except Exception:
                        driver.switch_to.default_content()
                search_box = WebDriverWait(driver, 30).until(
                    EC.element_to_be_clickable((By.CSS_SELECTOR, 'input#contractnumber\\$text'))
                )

            print("  搜索框已找到，输入合同编号...")
            search_box.clear()
            search_box.send_keys(contract_number)
            time.sleep(1)

            print("  点击搜索...")
            wait_mask_disappear(driver)
            search_btn = WebDriverWait(driver, 15).until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, '.cond-srh-btn-text'))
            )
            try:
                search_btn.click()
            except Exception:
                driver.execute_script("arguments[0].click();", search_btn)
            time.sleep(5)
            wait_mask_disappear(driver, 15)

            print("  点击第一条搜索结果进入详情...")
            try:
                wait_mask_disappear(driver, 15)
                time.sleep(2)
                first_project = WebDriverWait(driver, 20).until(
                    EC.element_to_be_clickable((By.CSS_SELECTOR, '.mini-grid-row .mini-tree-nodetext i[onclick*="openXMGL"]'))
                )
                main_window = driver.current_window_handle
                try:
                    first_project.click()
                except Exception:
                    driver.execute_script("arguments[0].click();", first_project)
                time.sleep(5)

                handles = driver.window_handles
                if len(handles) > 1:
                    for handle in handles:
                        if handle != main_window:
                            driver.switch_to.window(handle)
                            break

                print("  已进入详情页")
                print(f"  详情页标题: {driver.title}")

                print("  点击任务菜单...")
                try:
                    wait_mask_disappear(driver)
                    task_link = WebDriverWait(driver, 10).until(
                        EC.element_to_be_clickable((By.ID, '任务'))
                    )
                    try:
                        task_link.click()
                    except Exception:
                        driver.execute_script("arguments[0].click();", task_link)
                    time.sleep(5)
                    print("  已进入任务列表")

                    print("  切换到任务列表 iframe...")
                    driver.switch_to.default_content()
                    task_iframe_found = False
                    iframes = driver.find_elements(By.TAG_NAME, 'iframe')
                    for idx, iframe in enumerate(iframes):
                        try:
                            driver.switch_to.frame(iframe)
                            test = driver.find_elements(By.ID, 'realbegindate$text')
                            if test:
                                print(f"    切换到 iframe[{idx}]，找到日期筛选")
                                task_iframe_found = True
                                break
                            driver.switch_to.default_content()
                        except Exception:
                            driver.switch_to.default_content()

                    if not task_iframe_found:
                        print("    未找到任务列表 iframe，尝试直接定位...")

                    print("  点击展开更多条件...")
                    try:
                        wait_mask_disappear(driver)
                        expand_btn = WebDriverWait(driver, 10).until(
                            EC.element_to_be_clickable((By.CSS_SELECTOR, '.cond-srh-btn-toggle'))
                        )
                        try:
                            expand_btn.click()
                        except Exception:
                            driver.execute_script("arguments[0].click();", expand_btn)
                        time.sleep(2)
                        print("    展开成功")
                    except Exception as e:
                        print(f"    展开按钮未找到: {e}")

                    print("  设置日期筛选...")
                    try:
                        wait_mask_disappear(driver)
                        start_input = WebDriverWait(driver, 10).until(
                            EC.presence_of_element_located((By.ID, 'realbegindate$text'))
                        )
                        driver.execute_script(
                            "document.getElementById('realbegindate$value').value = arguments[0];"
                            "document.getElementById('realbegindate$text').value = arguments[0];"
                            "var obj = mini.get('realbegindate'); if(obj) obj.setValue(arguments[0]);",
                            start_date
                        )
                        time.sleep(1)

                        end_input = driver.find_element(By.ID, 'realfinishdate$text')
                        driver.execute_script(
                            "document.getElementById('realfinishdate$value').value = arguments[0];"
                            "document.getElementById('realfinishdate$text').value = arguments[0];"
                            "var obj = mini.get('realfinishdate'); if(obj) obj.setValue(arguments[0]);",
                            end_date
                        )
                        time.sleep(1)
                        print(f"    日期设置完成: {start_date} ~ {end_date}")
                    except Exception as e:
                        print(f"    日期设置失败: {e}")

                    print("  点击搜索...")
                    try:
                        wait_mask_disappear(driver)
                        search_btn = WebDriverWait(driver, 10).until(
                            EC.element_to_be_clickable((By.CSS_SELECTOR, '.cond-srh-btn-text'))
                        )
                        try:
                            search_btn.click()
                        except Exception:
                            driver.execute_script("arguments[0].click();", search_btn)
                        time.sleep(5)
                        wait_mask_disappear(driver, 15)
                        print("    搜索完成")
                    except Exception as e:
                        print(f"    搜索失败: {e}")

                    print("  点击导出Excel...")
                    try:
                        wait_mask_disappear(driver)
                        export_btn = WebDriverWait(driver, 10).until(
                            EC.element_to_be_clickable((By.ID, 'export'))
                        )
                        try:
                            export_btn.click()
                        except Exception:
                            driver.execute_script("arguments[0].click();", export_btn)
                        time.sleep(8)
                        wait_mask_disappear(driver, 15)
                        print("    导出完成")

                        success = consolidate_to_master(contract_number, download_dir, master_file)
                        if not success:
                            empty_contracts.append(contract_number)
                    except Exception as e:
                        print(f"    导出失败: {e}")
                        empty_contracts.append(contract_number)

                except Exception as e:
                    print(f"  任务操作失败: {e}")

                print("  关闭详情页标签...")
                try:
                    handles = driver.window_handles
                    if len(handles) > 1:
                        driver.close()
                    driver.switch_to.window(main_window)
                except Exception:
                    try:
                        driver.switch_to.window(main_window)
                    except Exception:
                        pass
                time.sleep(2)

                print("  重新切换到主列表 iframe...")
                driver.switch_to.default_content()
                iframes = driver.find_elements(By.TAG_NAME, 'iframe')
                for idx, iframe in enumerate(iframes):
                    try:
                        driver.switch_to.frame(iframe)
                        test = driver.find_elements(By.CSS_SELECTOR, 'input#contractnumber\\$text')
                        if test:
                            print(f"    已切换到 iframe[{idx}]")
                            break
                        driver.switch_to.default_content()
                    except Exception:
                        driver.switch_to.default_content()

            except Exception as e:
                print(f"  点击第一条结果失败: {e}")

    except Exception as e:
        print(f"发生错误: {e}")
    finally:
        print("\n所有合同处理完成，10秒后关闭浏览器...")
        time.sleep(10)
        driver.quit()

        # 保存数据为空的合同到日志文件
        if empty_contracts:
            log_file = os.path.join(os.getcwd(), "logs.txt")
            with open(log_file, 'w', encoding='utf-8') as f:
                f.write(f"数据为空的合同 ({len(empty_contracts)} 个):\n")
                for contract in empty_contracts:
                    f.write(f"- {contract}\n")
            print(f"\n已将 {len(empty_contracts)} 个数据为空的合同记录到: {log_file}")

        if os.path.exists(master_file):
            wb = openpyxl.load_workbook(master_file)
            print(f"\n汇总完成!")
            print(f"文件: {master_file}")
            print(f"共 {len(wb.sheetnames)} 个合同数据")
            print(f"Sheet列表: {', '.join(wb.sheetnames)}")


if __name__ == "__main__":
    main()
