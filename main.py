import time
import os
import re
import sys
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from langchain_openai import ChatOpenAI
from langchain.schema import HumanMessage
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn


def get_target_url():
    """获取用户输入的目标URL"""
    url = input("请输入目标URL：")
    return url.strip()


def extract_word_title(url):
    """从URL中提取Word文档标题"""
    match = re.search(r"/journal/([^/]+)/vol/(\d+)", url)
    if match:
        return f"{match.group(1)}-vol-{match.group(2)}"
    return "article_collections"



def generate_word_document(word_title, article_list, translated_results, filename="output.docx"):

    """生成Word文档，强制设置中文字体"""
    doc = Document()

    # 设置文档默认字体为中文字体
    style = doc.styles['Normal']
    font = style.font
    font.name = 'SimSun'  # 宋体
    font._element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')
    font.size = Pt(12)

    # 主标题处理
    title_paragraph = doc.add_paragraph()
    title_run = title_paragraph.add_run(str(word_title))
    title_run.font.name = 'SimHei'  # 黑体
    title_run._element.rPr.rFonts.set(qn('w:eastAsia'), 'SimHei')
    title_run.font.size = Pt(14)
    title_run.font.bold = True

    doc.add_paragraph()


    for i, (original, translated) in enumerate(zip(article_list, translated_results), 1):
        # 阿拉伯数字序号
        num_paragraph = doc.add_paragraph()
        num_run = num_paragraph.add_run(f"{i}.")
        num_run.font.name = 'SimSun'
        num_run._element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')
        num_run.font.bold = True

        # 英文标题
        eng_title_paragraph = doc.add_paragraph()
        eng_title_run = eng_title_paragraph.add_run(f"标题：{str(original[0])}（英文标题）")
        eng_title_run.font.name = 'Times New Roman'
        eng_title_run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')

        # 中文标题
        chn_title_paragraph = doc.add_paragraph()
        chn_title_run = chn_title_paragraph.add_run(f"{str(translated[0])}（中文标题）")
        chn_title_run.font.name = 'SimSun'
        chn_title_run._element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')

        # 摘要处理
        if len(original) > 1 and original[1]:
            # 英文摘要
            eng_abstract_paragraph = doc.add_paragraph()
            eng_abstract_run = eng_abstract_paragraph.add_run(f"摘要：{str(original[1])}（英文摘要）")
            eng_abstract_run.font.name = 'Times New Roman'
            eng_abstract_run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')

            # 中文摘要
            chn_abstract_paragraph = doc.add_paragraph()
            chn_abstract_run = chn_abstract_paragraph.add_run(f"{str(translated[1])}（中文摘要）")
            chn_abstract_run.font.name = 'SimSun'
            chn_abstract_run._element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')
        else:
            no_abstract_paragraph = doc.add_paragraph()
            no_abstract_run = no_abstract_paragraph.add_run("摘要：原网页无摘要")
            no_abstract_run.font.name = 'SimSun'
            no_abstract_run._element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')

        doc.add_paragraph()  # 文章间空行

    try:
        doc.save(filename)
        print(f"文档已保存：{filename}")
    except Exception as e:
        print(f"保存失败：{str(e)}")


def get_article_list(url):
    """
    从目标网页获取文章标题和摘要列表
    参数: url - 目标网页URL
    返回: 包含标题和摘要的列表，每个元素是一个子列表
          子列表可以有1个元素(仅标题)或2个元素(标题和摘要)
    """
    service = Service(r"E:\SeleniumDriver\chromedriver.exe")
    driver = webdriver.Chrome(service=service)
    driver.maximize_window()
    driver.get(url)

    time.sleep(3)

    # 页面下滑200像素
    driver.execute_script("window.scrollBy(0, 200)")
    time.sleep(2)

    # 点击选择按钮
    driver.find_element(By.XPATH, "/html/body/div[4]/div/div/div[2]/main/section[2]/div/div/div/form/div/div[1]/div/div[1]/div/div/label/span[1]").click()
    time.sleep(2)

    driver.execute_script("window.scrollBy(0, 200)")
    time.sleep(2)

    try:
        item_list = driver.find_elements(By.XPATH, "//form/div/div[2]/ol/li/ol/li/dl")
        # 删去索引0的元素，得到new_item_list
        new_item_list = item_list[1:] if len(item_list) > 0 else []

        # 测试用：仅保留前3篇文章（实际使用时注释此行）
        #new_item_list = new_item_list[:3]

        # 构建new_item_to_translate_list
        new_item_to_translate_list = []
        for item in new_item_list:
            # 获取标题
            title = item.find_element(By.XPATH, ".//dt/h3/a/span/span/span")
            title_text = title.text

            # 获取摘要
            try:
                abstract = item.find_element(By.XPATH, ".//div/div/div/div/div/div/div/p")
                abstract_text = abstract.text
            except:
                abstract_text = ""

            # 构建子列表
            sub_list = [title_text, abstract_text] if abstract_text else [title_text]
            new_item_to_translate_list.append(sub_list)

        print(f"文章数量: {len(new_item_to_translate_list)}")
        return new_item_to_translate_list

    except Exception as e:
        print(f"获取文章列表错误: {e}")
        return []
    finally:
        # 关闭浏览器
        driver.quit()


def translate_articles(new_item_to_translate_list):
    """
    将英文标题和摘要列表翻译为中文
    参数:
        new_item_to_translate_list: 包含标题和摘要的列表
    返回:
        new_item_to_translated: 翻译后的列表，结构与输入相同
    """
    # 从环境变量获取API密钥
    api_key = os.getenv("DASHSCOPE_API_KEY")
    if not api_key:
        raise ValueError("请设置DASHSCOPE_API_KEY环境变量")

    # 初始化模型
    llm = ChatOpenAI(
        api_key=api_key,
        base_url="https://dashscope.aliyuncs.com/compatible-mode/v1",
        model="qwen-flash",
        temperature=0
    )

    # 初始化结果列表
    new_item_to_translated = []

    # 获取总文章数量
    total_articles = len(new_item_to_translate_list)
    print(f"总共需要翻译 {total_articles} 篇文章")

    # 遍历每个条目进行翻译
    for i, item in enumerate(new_item_to_translate_list, 1):
        translated_item = []

        # 翻译标题
        title = item[0]
        title_prompt = f"将以下英文标题翻译成简洁准确的中文：{title}"
        title_message = HumanMessage(content=title_prompt)
        title_translation = llm.invoke([title_message]).content
        translated_item.append(title_translation)

        # 如果有摘要，翻译摘要
        if len(item) > 1:
            abstract = item[1]
            abstract_prompt = f"将以下英文摘要翻译成流畅准确的中文：{abstract}"
            abstract_message = HumanMessage(content=abstract_prompt)
            abstract_translation = llm.invoke([abstract_message]).content
            translated_item.append(abstract_translation)

        # 添加到结果列表
        new_item_to_translated.append(translated_item)

        # 输出当前翻译结果
        print(f"\n已翻译 {i}/{total_articles} 篇文章")
        print(f"标题：{translated_item[0]}")
        if len(translated_item) > 1:
            print(f"摘要：{translated_item[1]}")
        print("---")

    return new_item_to_translated


# 主程序执行
if __name__ == "__main__":
    try:
        # 获取目标URL
        # 示例输入：https://www.sciencedirect.com/journal/journal-of-business-research/vol/193/suppl/C
        target_url = get_target_url()
        if not target_url:
            print("URL不能为空，程序退出")
            exit()

        # 获取文章列表
        article_list = get_article_list(target_url)
        if not article_list:
            print("未获取到任何文章，程序退出")
            exit()

        # 执行翻译
        translated_results = translate_articles(article_list)

        # 提取Word标题
        word_title = extract_word_title(target_url)

        # 验证Python环境编码
        assert sys.getdefaultencoding() == 'utf-8', "Python环境编码不是UTF-8，可能导致中文问题"

        # 生成Word文档
        generate_word_document(word_title, article_list, translated_results, "Journal_of_business_research.docx")
        print("处理完成")

    except Exception as e:
        print(f"程序执行出错: {str(e)}")