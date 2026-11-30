%% Plot WT vs MT fluorescence for four conditions (3'/5' biotin, particle vs solution)
% Figure 1 = background-corrected WT and MT
% Figure 2 = raw WT, MT and background

clc; clear; close all;

%% =========================
%  CONFIG: EDIT THIS PART
%  =========================

bgMethod = "mean";          % "mean" or "paired"
showReplicates = false;     % false = mean ± SD
timeUnit = "minutes";       % 1-hour reading shown from 0 to 60 min
showRawSignal = true;       % also plot raw WT, MT and control

% The exported plate block contains rows A-E.
% Experimental triplicates are rows B,C,D.
exportedRowLabels = {'A','B','C','D','E'};

plotTitle = 'AsCas12a Ultra + AsKRC2 (PAM+3+4)';  % figure title

% Tile layout: [rows columns] and the tile position of each condition.
% [1 3 2 4] puts conditions 1-2 in the left column and 3-4 in the right.
layoutSize = [2 2];
tileOrder  = [1 3 2 4];

expCfg = struct();

% 3'-biotin crRNA, particle assay: columns 2-4
expCfg(1).name = '3''end - particle assay';
expCfg(1).WT   = {'B2','C2','D2'};
expCfg(1).MT   = {'B3','C3','D3'};
expCfg(1).BG   = {'B4','C4','D4'};

% 5'-biotin crRNA, particle assay: columns 5-7
expCfg(2).name = '5''end - particle assay';
expCfg(2).WT   = {'B5','C5','D5'};
expCfg(2).MT   = {'B6','C6','D6'};
expCfg(2).BG   = {'B7','C7','D7'};

% 3'-biotin crRNA, solution assay: columns 2-4
expCfg(3).name = '3''end - solution assay';
expCfg(3).WT   = {'B8','C8','D8'};
expCfg(3).MT   = {'B9','C9','D9'};
expCfg(3).BG   = {'B10','C10','D10'};

% 5'-biotin crRNA, solution assay: columns 2-4
expCfg(4).name = '5''end - solution assay';
expCfg(4).WT   = {'B11','C11','D11'};
expCfg(4).MT   = {'B12','C12','D12'};
expCfg(4).BG   = {'B13','C13','D13'};



%% =========================
%  CHOOSE FILE (Excel files need to be saved as "CSV (MS-DOS)(*.csv)"
%  =========================

[fileName, pathName] = uigetfile( ...
    {'*.csv;*.xlsx;*.xls','Data files (*.csv, *.xlsx, *.xls)'; ...
     '*.csv','CSV files (*.csv)'; ...
     '*.xlsx;*.xls','Excel files (*.xlsx, *.xls)'}, ...
    'Select SoftMax export file');

if isequal(fileName,0)
    error('No file selected.');
end

filePath = fullfile(pathName, fileName);

%% =========================
%  READ FILE
%  =========================

rawOriginal = readPlateFile(filePath);

headerRow = find(strcmpi(string(rawOriginal(:,1)), "Time"), 1, 'first');

% If normal format is not found, convert the new SoftMax block format
if isempty(headerRow)
    raw = convertSoftMaxBlockFormat(rawOriginal, exportedRowLabels);
else
    raw = rawOriginal;
end

headerRow = find(strcmpi(string(raw(:,1)), "Time"), 1, 'first');
if isempty(headerRow)
    error('Could not find or create header row starting with "Time".');
end

headers = string(raw(headerRow,:));
headers = strtrim(headers);

dataRows = (headerRow+1):size(raw,1);
timeCol = find(strcmpi(headers, "Time"), 1, 'first');

if isempty(timeCol)
    error('Column "Time" not found.');
end

timeStrings = string(raw(dataRows, timeCol));
validRows = strlength(strtrim(timeStrings)) > 0;
dataRows = dataRows(validRows);
timeStrings = timeStrings(validRows);

try
    t = duration(timeStrings, 'InputFormat', 'h:mm:ss');
catch
    try
        t = duration(timeStrings, 'InputFormat', 'hh:mm:ss');
    catch
        error('Could not parse time column.');
    end
end

switch lower(timeUnit)
    case "minutes"
        xTime = minutes(t);
        xLabelText = 'Time (min)';
    case "hours"
        xTime = hours(t);
        xLabelText = 'Time (h)';
    otherwise
        error('timeUnit must be "minutes" or "hours".');
end

%% =========================
%  EXTRACT DATA
%  =========================

nExp = numel(expCfg);
results = struct();

globalMin = inf;
globalMax = -inf;

for k = 1:nExp
    wtMat = getWellMatrix(raw, headers, dataRows, expCfg(k).WT);
    mtMat = getWellMatrix(raw, headers, dataRows, expCfg(k).MT);
    bgMat = getWellMatrix(raw, headers, dataRows, expCfg(k).BG);

    wtCorr = applyBackgroundCorrection(wtMat, bgMat, bgMethod);
    mtCorr = applyBackgroundCorrection(mtMat, bgMat, bgMethod);

    results(k).name   = expCfg(k).name;

    results(k).wtRaw  = wtMat;
    results(k).mtRaw  = mtMat;
    results(k).bgRaw  = bgMat;

    results(k).wtCorr = wtCorr;
    results(k).mtCorr = mtCorr;

    results(k).wtMean = mean(wtCorr, 2, 'omitnan');
    results(k).wtStd  = std(wtCorr, 0, 2, 'omitnan');

    results(k).mtMean = mean(mtCorr, 2, 'omitnan');
    results(k).mtStd  = std(mtCorr, 0, 2, 'omitnan');

    results(k).wtRawMean = mean(wtMat, 2, 'omitnan');
    results(k).wtRawStd  = std(wtMat, 0, 2, 'omitnan');

    results(k).mtRawMean = mean(mtMat, 2, 'omitnan');
    results(k).mtRawStd  = std(mtMat, 0, 2, 'omitnan');

    results(k).bgRawMean = mean(bgMat, 2, 'omitnan');
    results(k).bgRawStd  = std(bgMat, 0, 2, 'omitnan');

    localMin = min([results(k).wtCorr(:); results(k).mtCorr(:)], [], 'omitnan');
    localMax = max([results(k).wtCorr(:); results(k).mtCorr(:)], [], 'omitnan');

    globalMin = min(globalMin, localMin);
    globalMax = max(globalMax, localMax);
end

if ~isfinite(globalMin), globalMin = 0; end
if ~isfinite(globalMax), globalMax = 1; end

yPad = 0.05 * (globalMax - globalMin);
if yPad == 0
    yPad = 1;
end
yLims = [globalMin - yPad, globalMax + yPad];

xPlot = xTime;
xLabelPlot = xLabelText;

%% =========================
%  PLOT 1: corrected WT and MT
%  =========================

figure('Color','w','Position',[100 100 1200 850]);
tl = tiledlayout(layoutSize(1), layoutSize(2), 'Padding','compact', 'TileSpacing','compact');

title(tl, plotTitle, ...
    'FontSize', 16, 'FontWeight', 'bold');

for k = 1:nExp
    nexttile(tileOrder(k));
    hold on;

    if showReplicates
        % Plot individual WT replicates
        e1 = plot(xPlot, results(k).wtCorr, ...
            '-', ...
            'LineWidth', 1.2, ...
            'Color', [0 0.45 0.74]);

        % Plot individual MT replicates
        e2 = plot(xPlot, results(k).mtCorr, ...
            '-', ...
            'LineWidth', 1.2, ...
            'Color', [0.85 0.33 0.10]);

        legend([e1(1) e2(1)], ...
            {'WT replicates','Mutant replicates'}, ...
            'Location','best');

    else
        % Plot mean ± SD
        e1 = errorbar(xPlot, results(k).wtMean, results(k).wtStd, ...
            '-', ...
            'LineWidth', 1.3, ...
            'CapSize', 3, ...
            'Color', [0 0.45 0.74]);

        e2 = errorbar(xPlot, results(k).mtMean, results(k).mtStd, ...
            '-', ...
            'LineWidth', 1.3, ...
            'CapSize', 3, ...
            'Color', [0.85 0.33 0.10]);

        legend([e1 e2], ...
            {'WT','Mutant'}, ...
            'Location','best');
    end

    title(results(k).name, 'FontWeight','bold');
    xlabel(xLabelPlot);
    ylabel('Background-corrected fluorescence (a.u.)');

    grid on;
    box on;

    xlim([min(xPlot) max(xPlot)]);
    ylim(yLims);

    set(gca, 'FontSize', 11);
end

%% =========================
%  PLOT 2: raw WT, MT and background
%  =========================

if showRawSignal
    figure('Color','w','Position',[150 150 1200 850]);
    tl = tiledlayout(layoutSize(1), layoutSize(2), 'Padding','compact', 'TileSpacing','compact');
    
    title(tl, plotTitle, ...
    'FontSize', 16, 'FontWeight', 'bold');

    for k = 1:nExp
        nexttile(tileOrder(k)); 
        hold on;

        r1 = errorbar(xPlot, results(k).wtRawMean, results(k).wtRawStd, ...
            '-', 'LineWidth', 1.3, 'CapSize', 3, 'Color', [0 0.45 0.74]);

        r2 = errorbar(xPlot, results(k).mtRawMean, results(k).mtRawStd, ...
            '-', 'LineWidth', 1.3, 'CapSize', 3, 'Color', [0.85 0.33 0.10]);

        r3 = errorbar(xPlot, results(k).bgRawMean, results(k).bgRawStd, ...
            '-', 'LineWidth', 1.3, 'CapSize', 3, 'Color', [0.3 0.3 0.3]);

        title([results(k).name ' raw signal'], 'FontWeight','bold');
        xlabel(xLabelPlot);
        ylabel('Raw fluorescence (a.u.)');
        grid on;
        box on;

        xlim([min(xPlot) max(xPlot)]);
        legend([r1 r2 r3], {'WT raw','Mutant raw','Background raw'}, ...
            'Location','best');

        set(gca, 'FontSize', 11);
    end
end

%% =========================
%  PRINT SUMMARY
%  =========================

disp('Done. Experimental groups used:');

for k = 1:nExp
    fprintf('\n%s\n', results(k).name);
    fprintf('  WT: %s\n', strjoin(expCfg(k).WT, ', '));
    fprintf('  MT: %s\n', strjoin(expCfg(k).MT, ', '));
    fprintf('  BG: %s\n', strjoin(expCfg(k).BG, ', '));
end

%% =========================
%  LOCAL FUNCTIONS
%  =========================

function raw = readPlateFile(filePath)
    [~,~,ext] = fileparts(filePath);
    ext = lower(ext);

    switch ext
        case '.csv'
            try
                raw = readcell(filePath, ...
                    'FileType','text', ...
                    'Delimiter',',', ...
                    'Encoding','ISO-8859-1');
            catch
                raw = readcell(filePath, ...
                    'FileType','text', ...
                    'Delimiter',',');
            end

        case {'.xlsx','.xls'}
            raw = readcell(filePath);

        otherwise
            error('Unsupported file type: %s', ext);
    end
end

function rawOut = convertSoftMaxBlockFormat(rawIn, exportedRowLabels)
    % Converts SoftMax block-style CSV:
    % each time point is exported as several plate rows.
    % Example:
    % time row = first exported row, following rows = next plate rows.

    % Find row with numeric column headers 1,2,3,...
    headerPlateRow = [];

    for r = 1:size(rawIn,1)
        rowStr = string(rawIn(r,:));
        if any(rowStr == "1") && any(rowStr == "2") && any(rowStr == "3")
            headerPlateRow = r;
            break;
        end
    end

    if isempty(headerPlateRow)
        error('Could not find plate column header row in block-style file.');
    end

    % Plate columns start after Temperature column
    headerVals = rawIn(headerPlateRow,:);
    plateColIdx = [];

    for c = 1:numel(headerVals)
        val = headerVals{c};
        if isnumeric(val)
            if isfinite(val) && val >= 1 && val <= 24
                plateColIdx(end+1) = c; %#ok<AGROW>
            end
        elseif ischar(val) || isstring(val)
            num = str2double(string(val));
            if isfinite(num) && num >= 1 && num <= 24
                plateColIdx(end+1) = c; %#ok<AGROW>
            end
        end
    end

    plateCols = zeros(1,numel(plateColIdx));
    for i = 1:numel(plateColIdx)
        plateCols(i) = str2double(string(headerVals{plateColIdx(i)}));
    end

    % Build new headers: Time, Temperature, F1, F2, ..., J24
    newHeaders = [{'Time','Temperature'}];

    for rr = 1:numel(exportedRowLabels)
        for cc = 1:numel(plateCols)
            newHeaders{end+1} = sprintf('%s%d', exportedRowLabels{rr}, plateCols(cc)); %#ok<AGROW>
        end
    end

    % Find time rows
    timeRows = [];

    for r = (headerPlateRow+1):size(rawIn,1)
        firstVal = string(rawIn{r,1});
        if contains(firstVal, ":")
            timeRows(end+1) = r; %#ok<AGROW>
        end
    end

    rawOut = cell(numel(timeRows)+1, numel(newHeaders));
    rawOut(1,:) = newHeaders;

    for i = 1:numel(timeRows)
        r0 = timeRows(i);

        rawOut{i+1,1} = rawIn{r0,1}; % Time
        rawOut{i+1,2} = rawIn{r0,2}; % Temperature

        outCol = 3;

        for rr = 1:numel(exportedRowLabels)
            sourceRow = r0 + rr - 1;

            for cc = 1:numel(plateColIdx)
                if sourceRow <= size(rawIn,1)
                    rawOut{i+1,outCol} = rawIn{sourceRow, plateColIdx(cc)};
                else
                    rawOut{i+1,outCol} = NaN;
                end
                outCol = outCol + 1;
            end
        end
    end
end

function mat = getWellMatrix(raw, headers, dataRows, wellList)
    nRows = numel(dataRows);
    nWells = numel(wellList);
    mat = nan(nRows, nWells);

    for i = 1:nWells
        well = string(wellList{i});
        colIdx = find(strcmpi(headers, well), 1, 'first');

        if isempty(colIdx)
            error('Well "%s" not found in file.', well);
        end

        vals = raw(dataRows, colIdx);
        mat(:,i) = convertToNumeric(vals);
    end
end

function out = convertToNumeric(vals)
    out = nan(numel(vals),1);

    for i = 1:numel(vals)
        v = vals{i};

        if isnumeric(v)
            out(i) = v;
        elseif isstring(v) || ischar(v)
            tmp = strtrim(string(v));
            if strlength(tmp) == 0
                out(i) = NaN;
            else
                out(i) = str2double(tmp);
            end
        else
            out(i) = NaN;
        end
    end
end

function corrMat = applyBackgroundCorrection(signalMat, bgMat, bgMethod)
    if size(signalMat,1) ~= size(bgMat,1)
        error('Signal and background must have the same number of time points.');
    end

    switch lower(bgMethod)
        case "mean"
            bgMean = mean(bgMat, 2, 'omitnan');
            corrMat = signalMat - bgMean;

        case "paired"
            if size(signalMat,2) ~= size(bgMat,2)
                error(['For paired background correction, signal and background ' ...
                       'must have the same number of replicates.']);
            end
            corrMat = signalMat - bgMat;

        otherwise
            error('bgMethod must be "mean" or "paired".');
    end
end
