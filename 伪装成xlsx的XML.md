### 读取xlsx时，openpyxl只能读取到第一行第一列的第一个单元格中的数据，这是因为在老系统中，导出excel数据时是直接导出的XML然后改成xlsx的后缀名。因为xlsx底层逻辑和XML差不多，所有直接改后缀名为xlsx可以直接被excel读取，但是用openpyxl读取时，只会读到XML第一个节点，问题就是这样产生的。
### 解决方式参考如下代码，导入import xml.etree.ElementTree as ET来读取XML：
```python
def read_broken_excel_pure_python(path, sheet_index=0):
    """
    不依赖 openpyxl 元数据，直接解压读取 XML 内容。
    注意：仅支持 .xlsx 格式，不支持 .xls
    """
    if path.lower().endswith('.xls'):
        raise ValueError("【强力修复模式】不支持 .xls 格式文件（因为它不是zip压缩包）。\n请取消勾选修复模式，或将文件另存为 .xlsx 后重试。")

    print(f"DEBUG: 正在使用暴力修复模式读取: {path}, 目标Sheet索引: {sheet_index}")
    
    with zipfile.ZipFile(path, 'r') as z:
        # 1. 提取 Shared Strings (Excel 的文本存储区)
        shared_strings = []
        if 'xl/sharedStrings.xml' in z.namelist():
            with z.open('xl/sharedStrings.xml') as f:
                for event, elem in ET.iterparse(f):
                    if elem.tag.endswith('si'):
                        t_tags = [child for child in elem if child.tag.endswith('t')]
                        if t_tags:
                            shared_strings.append(t_tags[0].text)
                        else:
                            shared_strings.append("")
                        elem.clear()

        # 2. 确定要读取哪个 XML 文件
        all_files = z.namelist()
        sheet_files = [f for f in all_files if 'xl/worksheets/sheet' in f and f.endswith('.xml')]
        
        # 提取数字进行排序
        def extract_number(s):
            match = re.search(r'sheet(\d+)', s)
            return int(match.group(1)) if match else 0
            
        sheet_files.sort(key=extract_number)
        
        if not sheet_files:
            raise ValueError("错误：Excel包内未找到任何 sheet XML 文件！")
            
        if sheet_index >= len(sheet_files):
            target_xml = sheet_files[0] 
            print(f"警告：请求读取第 {sheet_index+1} 页，但只有 {len(sheet_files)} 个内部文件。将读取: {target_xml}")
        else:
            target_xml = sheet_files[sheet_index]

        # 3. 解析数据
        data = []
        with z.open(target_xml) as f:
            context = ET.iterparse(f, events=('end',))
            current_row = []
            
            for event, elem in context:
                if elem.tag.endswith('row'): # 行结束
                    data.append(current_row)
                    current_row = []
                    elem.clear()
                
                elif elem.tag.endswith('c'): # 单元格
                    val_type = elem.get('t') 
                    val = None
                    v_tag = None
                    for child in elem:
                        if child.tag.endswith('v'):
                            v_tag = child
                            break
                    
                    if v_tag is not None and v_tag.text is not None:
                        val = v_tag.text
                        if val_type == 's': # 共享字符串
                            try:
                                idx = int(val)
                                if idx < len(shared_strings):
                                    val = shared_strings[idx]
                            except:
                                pass
                    current_row.append(val if val is not None else "")
    
    return pd.DataFrame(data)
```
