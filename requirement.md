# 需求

## 准备工作
1. 有一个 Tracker.xlsx 的模版文件，作为所有数据的汇总目标。
2. 有两个数据来源文件
    a. summery.xlsx 文件
    b. score_card 一系列文件存放在 score_card 目录下。
        1. 该目录下的文件命名示例：“Amazon_LELI_2025_12_RCM_Light PE_A-LQA_zh-TW.xlsx”。
        2. 命名规范：Amazon_LELI_{year}_{month_or_quarter}_{lob}_{pe_name}_A-LQA_{language_code}.xlsx
        3. {pe_name}中的空格需要去掉，如果{month_or_quarter}的值为month，需要转换为英文3个字母的月份简写，首字母大写。
    c. language_mapping.xlsx 文件
        1. A列为 {language_pair}, B列为 {language_code}

## 实际工作内容

需要遍历所有 score_card 目录下的文件，按照以下步骤每个文件将会在 summery.xlsx 文件内指定的sheet页内生成一行数据，请将生成的数据追加到已有数据之后。

a. A列从score_card文件名内提取 {lob}
b. B列从score_card文件名内提取 {month_or_quarter}
c. C列是score_card完整文件名
d. D列是score_card文件名内提取 {language_code}
e. E列从score_card文件内的sheet名为 Summary_{pe_name} 中的9行B列中获得
f. I列从score_card文件内与上一步相同sheet内获得 6行I列 除以 5行I列，输出为浮点型，2位小数位。I列和J列进行过合并单元格。
g. O列从score_card文件内与上一步相同sheet内获得 19行B列 获得文本内容。B、C、D列进行过合并单元格。
h. J、K、L、M、N列从summery.xlsx文件内的sheet名为 {lob} 中进行提取
    1. 该sheet内共有7列若干行，分别为 {lob},{lqs_batch},{atms_global_id},{language_pair},{translator},{reviewer},{total_ice}
    2. 将 {language_pair} 通过 language_mapping.xlsx 文件映射成 {language_code}
    3. 寻找到匹配的行，匹配规则为 {lqs_batch} = {month_or_quarter}, {language_pair} = {language_code}。
    4. 将第3步匹配的行，根据 {translator} 进行分组操作，获得 {total_ice} 的和得到 {sum_total_ice_per_person}，以及全局总和 {sum_total_ice}，不会超过3个 {translator}。
    5. 将所有 {translator} 按照 {sum_total_ice_per_person} 从高到底排序填入到 J、K、L列。
    6. 将第3步匹配的行，根据 {translator} 进行分组操作，获得 {reviewer}，只会有0或者1个 {reviewer}，填入到M列。
    7. 将 {sum_total_ice} 填入到N列


## 生成代码要求
1. 生成一个界面，能够选择指定的summery.xlsx文件、score_card 文件夹、tracker。xlsx文件、以及生成到tracker文件的sheet名称。
2. 有一个开始处理的按钮，点击后需要检查上述文件是否都已经选择，如果没有选择提示用户
3. 点击开始处理的按钮后，按钮需要置灰，当处理完成之后或者出现问题之后重新激活
4. 如果遇到数据解析的问题，需要抛出友好的错误检查
5. 要求在mac、windows下都能够运行。



