from datetime import datetime
from  docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
#ファイル名
file_name = input("ファイル名を入力：")
word_write_file_name = file_name + ".docx"

doc = Document()

#提出日
d_today = datetime.today()
year = d_today.year
month = d_today.month
day = d_today.day
para1 = doc.add_paragraph(f"提出年月日 {year}年{month}月{day}日")
para1.alignment = WD_ALIGN_PARAGRAPH.RIGHT

#タイトル
para2 = doc.add_paragraph()
run = para2.add_run("タイトル")
para2.alignment = WD_ALIGN_PARAGRAPH.CENTER
run.bold = True

#所属学部、学科、氏名、学籍番号、授業名
para3 = doc.add_paragraph("授業名")
para3.alignment = WD_ALIGN_PARAGRAPH.RIGHT
para4 = doc.add_paragraph("学年 所属学部学科")
para4.alignment = WD_ALIGN_PARAGRAPH.RIGHT
para5 = doc.add_paragraph("学籍番号")
para5.alignment = WD_ALIGN_PARAGRAPH.RIGHT
para6 = doc.add_paragraph("氏名")
para6.alignment = WD_ALIGN_PARAGRAPH.RIGHT
#一つ目の段落
para_content = doc.add_paragraph()
para_content.add_run("一段落目")
para_content.alignment = WD_ALIGN_PARAGRAPH.LEFT


# word ファイルに書き込み
doc.save(word_write_file_name)