# 碎银｜个人账单看板与收支分析

## 使用前先看

只想看示例时，选择 **Code → Download ZIP**，解压后用浏览器打开 **碎银.html**。示例账单与持仓均为虚构数据，无需安装 Python 或 Node.js。

## 导入个人账单

建议使用 Python 3.11。在项目根目录打开 PowerShell，安装 openpyxl、xlrd 和 PyMuPDF。

~~~powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
~~~

用浏览器打开 **02-账单看板/使用说明.html**，按说明备份并准备好原始文件，再运行以下命令。

~~~powershell
.\.venv\Scripts\python.exe "02-账单看板/源码/build_merged_workbook.py"
.\.venv\Scripts\python.exe "02-账单看板/源码/export_site_data.py"
.\.venv\Scripts\python.exe "02-账单看板/源码/build_site.py" --private
~~~

打开 **02-账单看板/private/账单看板.html** 查看结果。文件内嵌个人流水，请勿上传或分享。

## 修改示例页面

仅需 Python 3 标准库。运行 `python "02-账单看板/源码/build_site.py"`，生成的示例位于 **02-账单看板/账单看板.html**。根目录的碎银.html 不会自动更新。

## 许可证

项目源码按 [自定义非商业许可（含 No Claude 条款）](LICENSE) 提供。许可范围以许可证原文为准。商业用途须另行取得版权方授权。第三方依赖各自遵循其原许可证。
