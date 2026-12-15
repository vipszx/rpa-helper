def cookie_list_to_str(cookie_list):
    # 先将每个cookie转换为"name=value"的字符串，存入列表
    cookie_parts = [f"{item['name']}={item['value']}" for item in cookie_list]
    # 用"; "连接列表中的所有元素，不会产生末尾的符号
    return "; ".join(cookie_parts)