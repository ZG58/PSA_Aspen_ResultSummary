%% Aspen Adsorption Result Extractor for PSA (With Archiving)
% 自动读取 Aspen Adsorption 文本报告并汇总到 Excel
% 同时将每次的报告全文存档到 txt 文件中
% Author: Gemini (Assisted)
% Date: 2025-12-25 (Updated for Type Safety)

clear; clc;

%% 1. 用户自定义设置 (User Input Section)
% =========================================================================
% [部分 A] 模拟条件列表 (在此处修改或增加新的实验变量)
% 格式：{'列名/变量名', '本次模拟的值'}

conditions_list = {
    'TimeSequence',     '2-Bed 5-Step';   % 工艺时序名称
    'Adsorbent',        'AC';             % 吸附剂类型
    'ColumnDiameter',   0.25;             % 塔径 (m)
    'TimeStep',         '250 + 150';      % 时间步长 (s) -> 这里的混合格式现在已被支持
    'AdsPressure',      4.0;              % 吸附压力 (bar)
    'Reflux',           20;               % 回流流量
    'Vacuum',           25;               % 解吸流量
};

% [部分 B] 输入输出文件名
input_file   = 'aspen_report.txt';          % 你的Aspen报告txt文件名
output_excel = 'Simulation_Summary.xlsx';   % 汇总结果的Excel文件名
archive_file = 'all_reports_archive.txt';   % 用于存档所有报告的TXT文件
% =========================================================================

%% 2. 读取报告文件
if ~isfile(input_file)
    error('错误: 找不到文件 %s，请确认文件名正确并与脚本在同一目录下。', input_file);
end

% 读取全部文本内容
file_content = fileread(input_file);

%% 3. 定义需要提取的关键结果 (Key Performance Indicators)
% 格式: FieldName (用于表头), SearchPattern (用于正则匹配的关键词)
kpi_map = {
    'Energy_Loss_MJ',          'Last cycle energy loss:';
    'Recov_CO_LastCyc',        'Last cycle recovery of CO:';
    'Recov_H2_LastCyc',        'Last cycle recovery of H2:';
    'Purity_CO2_Mean_LastCyc', 'Last cycle mean purity of CO2:';
    'Purity_H2_Mean_LastCyc',  'Last cycle mean purity of H2:';
    'Purity_CO_Mean_LastCyc',  'Last cycle mean purity of CO:';
};

%% 4. 数据提取处理
% 初始化数据容器
data_row = struct();

% 4.1 处理模拟条件 (Conditions)
for i = 1:size(conditions_list, 1)
    col_name = conditions_list{i, 1};
    val      = conditions_list{i, 2};
    data_row.(col_name) = val;
end

% 4.2 处理模拟结果 (Results)
for i = 1:size(kpi_map, 1)
    field_name = kpi_map{i, 1};
    search_str = kpi_map{i, 2};

    % 构建正则表达式: 匹配 关键词 后面的 数字
    pattern = [strrep(search_str, '(', '\('), '\s*([\d\.]+)'];

    tokens = regexp(file_content, pattern, 'tokens');

    if ~isempty(tokens)
        extracted_val      = str2double(tokens{1}{1});
        data_row.(field_name) = extracted_val;
        fprintf('Extracted %s: %f\n', field_name, extracted_val);
    else
        data_row.(field_name) = NaN;
        fprintf('Warning: Could not find "%s" in report.\n', search_str);
    end
end

%% 5. 汇总并写入 Excel (Summary Excel) - 【核心修改区域】
% 将结构体转换为 Table
new_table = struct2table(data_row);

% 确保新数据的 TimeStep 是 string 类型，以便与读取配置匹配
if ismember('TimeStep', new_table.Properties.VariableNames)
    new_table.TimeStep = string(new_table.TimeStep);
end

if isfile(output_excel)
    try
        % --- 修改开始：强制设置读取格式 ---
        % 1. 检测导入选项
        opts = detectImportOptions(output_excel);
        
        % 2. 强制将 TimeStep 列设为 string (文本)，避免因为旧数据是数字而报错
        opts = setvartype(opts, {'TimeStep'}, 'string');
        
        % 3. 保持变量名原样
        opts.VariableNamingRule = 'preserve';
        
        % 4. 使用设定好的 opts 读取表格
        old_table = readtable(output_excel, opts);
        % --- 修改结束 ---

        % 合并并写入
        final_table = [old_table; new_table];
        writetable(final_table, output_excel);
        fprintf('\n[Excel] 成功追加数据到 %s\n', output_excel);
        
    catch ME
        warning('读取或写入Excel失败。错误信息: %s', ME.message);
    end
else
    writetable(new_table, output_excel);
    fprintf('\n[Excel] 已创建新汇总文件: %s\n', output_excel);
end

%% 6. [新增功能] 完整存档到 TXT 文件 (Full Archive)
try
    % 以追加模式('a')打开文件，指定编码为UTF-8以防中文乱码
    fid = fopen(archive_file, 'a', 'n', 'UTF-8');

    if fid == -1
        error('无法打开存档文件 %s 进行写入。', archive_file);
    end

    % 6.1 写入分隔符和时间戳
    fprintf(fid, '=======================================================\n');
    fprintf(fid, 'Record Time: %s\n', datestr(now, 'yyyy-mm-dd HH:MM:SS'));
    fprintf(fid, '=======================================================\n');

    % 6.2 写入本次模拟的设置条件 (Conditions)
    fprintf(fid, '[Simulation Parameters]\n');
    for i = 1:size(conditions_list, 1)
        param_name = conditions_list{i, 1};
        param_val  = conditions_list{i, 2};

        if isnumeric(param_val)
            fprintf(fid, '%-20s: %g\n', param_name, param_val);
        else
            fprintf(fid, '%-20s: %s\n', param_name, string(param_val));
        end
    end
    fprintf(fid, '\n');

    % 6.3 写入 Aspen 原始报告内容
    fprintf(fid, '[Original Aspen Report Content]\n');
    fprintf(fid, '-------------------------------------------------------\n');
    fprintf(fid, '%s\n', file_content); 
    fprintf(fid, '\n\n'); 

    % 关闭文件
    fclose(fid);

    fprintf('[Archive] 成功将本次报告全文存档至: %s\n', archive_file);

catch ME
    if exist('fid', 'var') && fid ~= -1
        fclose(fid);
    end
    % 修复了这里原本缺少参数的 bug
    warning('存档过程出错: %s', ME.message);
end