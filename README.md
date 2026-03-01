CHINESE interpretation:
需求：一人同时分管多个账户，由于同花顺相应的同一个账户只能显示自己的数据，没有办法进行统筹，供给决策者进行宏观调控，开源一个硬编码处理excel表格智能合并问题。
解决痛点：
1.所有不同名股票写在相同的excel的一个sheet里面（均只出现一次）
2.同名股票进行成本均摊求平均值（其中份数作为权重）
3.后面汇总统计总投入，剩余资金（这个需要出现在原始表格的投入列关键字之后主动提供），总市值，总利润
使用要点：
有效的excel表格是需要有关键字“投入”，“资金”，如果没有，本程序将会直接跳过相关sheet，无需担心冗余sheet的问题
将excel表格拖到股票账户管理.exe文件中，就会执行，生成文件将出现在原excel文件的项目根目录下面。



ENGLISH interpretation：
Project Requirement

One person manages multiple stock trading accounts simultaneously. However, in Tonghuashun (同花顺), each account can only display its own data, making it impossible to consolidate information for unified analysis and macro-level decision-making.

This project provides an open-source, hard-coded Excel intelligent merging solution to consolidate multiple account data into one unified view.

Problems Solved

All stocks with different names will be merged into a single sheet within one Excel file (each stock appears only once).

For stocks with the same name across different accounts, the program will:

Calculate the weighted average cost

Use the number of shares as the weight for averaging

The program will automatically generate summary statistics, including:

Total investment

Remaining funds (automatically placed after the column containing the keyword “Investment”)

Total market value

Total profit

Usage Instructions

A valid Excel file must contain the keywords:

“Investment”

“Funds”

If a sheet does not contain these keywords, the program will automatically skip it.
You do not need to worry about redundant or irrelevant sheets.

To run the program:

Drag the Excel file directly onto StockAccountManager.exe

The program will execute automatically

The generated output file will appear in the same root directory as the original Excel file
