%% CRISPR-Cas12a discrimination ratio analysis
%
% This script:
%   1. Imports a SoftMax plate-reader CSV
%   2. Reconstructs well names from the exported plate block
%   3. Analyses multiple Cas12a/crRNA conditions
%   4. Performs condition-specific background correction
%   5. Calculates endpoint discrimination ratios
%   6. Calculates slope discrimination ratios
%   7. Saves a detailed Excel workbook beside the CSV
%   8. Appends compact results to one permanent master workbook
%   9. Saves synthetic mismatch information (SM)
%  10. Colours master-workbook ratios:
%        Green  = good discrimination
%        Yellow = limited/acceptable discrimination
%        Red    = no discrimination or wrong direction
%
% No fluorescence plots are generated.
%
% -------------------------------------------------------------------------
% DISCRIMINATION RATIO DEFINITIONS
%
% Mutant-specific crRNA:
%   Endpoint ratio = corrected MT endpoint / corrected WT endpoint
%   Slope ratio    = MT slope / WT slope
%
% WT-specific crRNA:
%   Endpoint ratio = corrected WT endpoint / corrected MT endpoint
%   Slope ratio    = WT slope / MT slope
%
% -------------------------------------------------------------------------

clear;
clc;

%% ============================= CONFIG ===============================

% Endpoint time used for the endpoint discrimination ratio
ENDPOINT_TIME_MIN = 120;

% Time interval used for initial reaction-speed calculation
SLOPE_START_MIN = 0;
SLOPE_END_MIN   = 60;

% Rows exported from the plate reader
EXPORTED_ROWS = 'A':'E';

% Recommended: false
%
% false = preserve negative background-corrected values
% true  = replace negative corrected values with zero
CLAMP_NEGATIVE_VALUES_TO_ZERO = false;

% -------------------------------------------------------------------------
% MASTER RESULTS WORKBOOK
% -------------------------------------------------------------------------

% The master workbook is saved in the same folder as this script.
% Replace this with a full path if you want to store it elsewhere.
MASTER_RESULTS_FILE = fullfile( ...
    fileparts(mfilename('fullpath')), ...
    'CRISPR_discrimination_master.xlsx');

MASTER_SHEET_NAME = 'All results';

% Colour thresholds
%
% Ratio >= 2    -> green
% Ratio 1.05 to <2 -> yellow
% Ratio <1.05      -> red
GOOD_RATIO_THRESHOLD = 2;
OK_RATIO_THRESHOLD   = 1.05;

% -------------------------------------------------------------------------
% EXPERIMENT INFORMATION
% -------------------------------------------------------------------------

EXPERIMENT_NOTES = 'particles exp';

% -------------------------------------------------------------------------
% DEFINE CONDITIONS
%
% For each condition specify:
%
%   Cas12a      = Cas12a enzyme name
%   crRNA       = crRNA name
%   condition   = additional condition, e.g. Standard, SUV, Lb buffer
%   specificity = "WT" or "MT"
%   SM          = synthetic mismatch, e.g. "PAM+3", "+4", "None"
%   WT_wells    = WT target replicate wells
%   MT_wells    = mutant target replicate wells
%   CTRL_wells  = no-target control replicate wells
% -------------------------------------------------------------------------

assays = struct([]);

% ========================== CONDITION 1 ===============================

assays(1).Cas12a      = "AsCas12a Ultra";
assays(1).crRNA       = "AsKRC2 3'biotin";
assays(1).condition   = "2 nM RNP";
assays(1).specificity = "MT";
assays(1).SM          = "PAM +3+4";

assays(1).WT_wells   = {'B8', 'C8', 'D8'};
assays(1).MT_wells   = {'B9', 'C9', 'D9'};
assays(1).CTRL_wells = {'B10', 'C10', 'D10'};

% ========================== CONDITION 2 ===============================

assays(2).Cas12a      = "AsCas12a Ultra";
assays(2).crRNA       = "AsKRC2 5'biotin";
assays(2).condition   = "2 nM RNP";
assays(2).specificity = "MT";
assays(2).SM          = "PAM +3+4";

assays(2).WT_wells   = {'B11', 'C11', 'D11'};
assays(2).MT_wells   = {'B12', 'C12', 'D12'};
assays(2).CTRL_wells = {'B13', 'C13', 'D13'};


%% =========================== SELECT FILE =============================

[fileName, filePath] = uigetfile( ...
    {'*.csv', 'Plate-reader CSV files (*.csv)'}, ...
    'Select the plate-reader CSV');

if isequal(fileName, 0)
    error('No file was selected.');
end

fullFileName = fullfile(filePath, fileName);

[~, experimentName, ~] = fileparts(fileName);

fprintf('\nSelected file:\n%s\n\n', fullFileName);

%% ========================= IMPORT RAW CSV ============================

try
    rawData = readcell(fullFileName);
catch importError
    error( ...
        'The CSV could not be imported.\nMATLAB message: %s', ...
        importError.message);
end

fprintf('Raw CSV contains %d rows and %d columns.\n', ...
    size(rawData, 1), ...
    size(rawData, 2));

%% ====================== FIND PLATE HEADER ROW ========================

plateHeaderRow = NaN;

for rowIndex = 1:size(rawData, 1)

    currentRow = string(rawData(rowIndex, :));
    currentRow = lower(strtrim(currentRow));

    if any(contains(currentRow, "temperature"))
        plateHeaderRow = rowIndex;
        break;
    end
end

if isnan(plateHeaderRow)
    error([ ...
        'The plate header row could not be found. ', ...
        'No cell containing "Temperature" was detected.']);
end

fprintf('Plate header detected at CSV row %d.\n', ...
    plateHeaderRow);

%% ======================= FIND TIME-POINT ROWS ========================

timeStartRows = [];

for rowIndex = 1:size(rawData, 1)

    currentText = strtrim(string(rawData{rowIndex, 1}));

    if ~ismissing(currentText) && ...
            ~isempty(regexp( ...
            currentText, ...
            '^\d+:\d{2}:\d{2}$', ...
            'once'))

        timeStartRows(end + 1) = rowIndex; %#ok<SAGROW>
    end
end

if isempty(timeStartRows)
    error('No kinetic time points were found in the CSV.');
end

numberOfTimePoints = numel(timeStartRows);

fprintf('Kinetic time points detected: %d\n', ...
    numberOfTimePoints);

%% =================== FIND EXPORTED PLATE COLUMNS =====================

candidateDataColumns = [];
candidateColumnNumbers = [];

for csvColumnIndex = 1:size(rawData, 2)

    headerValue = rawData{plateHeaderRow, csvColumnIndex};

    numericHeaderValue = ...
        convertSingleValueToNumber(headerValue);

    if isfinite(numericHeaderValue) && ...
            numericHeaderValue >= 1 && ...
            numericHeaderValue == round(numericHeaderValue)

        candidateDataColumns(end + 1) = ...
            csvColumnIndex; %#ok<SAGROW>

        candidateColumnNumbers(end + 1) = ...
            numericHeaderValue; %#ok<SAGROW>
    end
end

if isempty(candidateDataColumns)
    error('No numbered plate columns were found in the CSV header.');
end

plateDataColumns = [];
plateColumnNumbers = [];

for candidateIndex = 1:numel(candidateDataColumns)

    csvColumnIndex = candidateDataColumns(candidateIndex);
    columnContainsData = false;

    for timeIndex = 1:numberOfTimePoints

        blockStartRow = timeStartRows(timeIndex);

        for exportedRowIndex = 1:numel(EXPORTED_ROWS)

            sourceRow = ...
                blockStartRow + exportedRowIndex - 1;

            if sourceRow <= size(rawData, 1)

                currentValue = ...
                    convertSingleValueToNumber( ...
                    rawData{sourceRow, csvColumnIndex});

                if isfinite(currentValue)
                    columnContainsData = true;
                    break;
                end
            end
        end

        if columnContainsData
            break;
        end
    end

    if columnContainsData

        plateDataColumns(end + 1) = ...
            csvColumnIndex; %#ok<SAGROW>

        plateColumnNumbers(end + 1) = ...
            candidateColumnNumbers(candidateIndex); %#ok<SAGROW>
    end
end

if isempty(plateDataColumns)
    error('No plate columns containing fluorescence data were found.');
end

numberOfPlateColumns = numel(plateColumnNumbers);
numberOfExportedRows = numel(EXPORTED_ROWS);

fprintf('Exported plate rows: %s-%s\n', ...
    EXPORTED_ROWS(1), ...
    EXPORTED_ROWS(end));

fprintf('Plate columns containing data: %s\n', ...
    strjoin(string(plateColumnNumbers), ', '));

%% ===================== RECONSTRUCT WELL NAMES ========================

numberOfWells = ...
    numberOfExportedRows * numberOfPlateColumns;

wellNames = strings(1, numberOfWells);

wellCounter = 0;

for exportedRowIndex = 1:numberOfExportedRows

    currentRowLetter = EXPORTED_ROWS(exportedRowIndex);

    for plateColumnIndex = 1:numberOfPlateColumns

        wellCounter = wellCounter + 1;

        wellNames(wellCounter) = ...
            string(currentRowLetter) + ...
            string(plateColumnNumbers(plateColumnIndex));
    end
end

%% =================== EXTRACT TIME AND FLUORESCENCE ===================

timeMinutes = nan(numberOfTimePoints, 1);

fluorescenceData = nan( ...
    numberOfTimePoints, ...
    numberOfWells);

for timeIndex = 1:numberOfTimePoints

    blockStartRow = timeStartRows(timeIndex);

    timeMinutes(timeIndex) = ...
        convertSingleTimeToMinutes( ...
        rawData{blockStartRow, 1});

    wellCounter = 0;

    for exportedRowIndex = 1:numberOfExportedRows

        sourceRow = ...
            blockStartRow + exportedRowIndex - 1;

        if sourceRow > size(rawData, 1)

            error( ...
                'The kinetic block beginning at CSV row %d is incomplete.', ...
                blockStartRow);
        end

        for plateColumnIndex = 1:numberOfPlateColumns

            wellCounter = wellCounter + 1;

            sourceColumn = ...
                plateDataColumns(plateColumnIndex);

            fluorescenceData(timeIndex, wellCounter) = ...
                convertSingleValueToNumber( ...
                rawData{sourceRow, sourceColumn});
        end
    end
end

%% ======================== CLEAN TIME DATA ============================

validTimeRows = isfinite(timeMinutes);

if sum(validTimeRows) < 2
    error('Fewer than two valid time points were imported.');
end

timeMinutes = timeMinutes(validTimeRows);

fluorescenceData = ...
    fluorescenceData(validTimeRows, :);

[timeMinutes, sortOrder] = sort(timeMinutes);

fluorescenceData = ...
    fluorescenceData(sortOrder, :);

%% ====================== CONSTRUCT DATA TABLE =========================

data = array2table( ...
    fluorescenceData, ...
    'VariableNames', cellstr(wellNames));

fprintf('Reconstructed well columns: %d\n', ...
    width(data));

fprintf('Valid time points: %d\n', ...
    numel(timeMinutes));

fprintf('Measurement interval: %.2f to %.2f min\n\n', ...
    min(timeMinutes), ...
    max(timeMinutes));

%% ===================== CHECK REQUESTED WELLS =========================

allRequestedWells = strings(0, 1);

for assayIndex = 1:numel(assays)

    allRequestedWells = [ ...
        allRequestedWells; ...
        string(assays(assayIndex).WT_wells(:)); ...
        string(assays(assayIndex).MT_wells(:)); ...
        string(assays(assayIndex).CTRL_wells(:))]; %#ok<AGROW>
end

allRequestedWells = unique( ...
    upper(strtrim(allRequestedWells)));

availableWells = upper( ...
    string(data.Properties.VariableNames));

missingWells = allRequestedWells( ...
    ~ismember(allRequestedWells, availableWells));

if ~isempty(missingWells)

    error([ ...
        'The following requested wells were not found:\n%s\n\n', ...
        'Exported rows: %s-%s\n', ...
        'Columns containing data: %s'], ...
        strjoin(missingWells, ', '), ...
        EXPORTED_ROWS(1), ...
        EXPORTED_ROWS(end), ...
        strjoin(string(plateColumnNumbers), ', '));
end

fprintf('All requested wells were found successfully.\n\n');

%% ====================== FIND ENDPOINT INDEX ==========================

[endpointDifference, endpointIndex] = min( ...
    abs(timeMinutes - ENDPOINT_TIME_MIN));

actualEndpointTime = ...
    timeMinutes(endpointIndex);

fprintf('Requested endpoint: %.2f min\n', ...
    ENDPOINT_TIME_MIN);

fprintf('Closest measured endpoint: %.2f min\n', ...
    actualEndpointTime);

if endpointDifference > 1

    warning([ ...
        'The closest measurement is %.2f min away from ', ...
        'the requested endpoint.'], ...
        endpointDifference);
end

%% ======================= SELECT SLOPE RANGE ==========================

slopeMask = ...
    timeMinutes >= SLOPE_START_MIN & ...
    timeMinutes <= SLOPE_END_MIN;

if sum(slopeMask) < 2

    error([ ...
        'Fewer than two measurements occur between ', ...
        '%.2f and %.2f min.'], ...
        SLOPE_START_MIN, ...
        SLOPE_END_MIN);
end

slopeTime = timeMinutes(slopeMask);

fprintf('Slope fitting interval: %.2f to %.2f min\n', ...
    min(slopeTime), ...
    max(slopeTime));

fprintf('Points used for each slope fit: %d\n\n', ...
    numel(slopeTime));

%% ======================= PREPARE RESULTS =============================

numberOfAssays = numel(assays);

if numberOfAssays == 0
    error('No assays were defined in the CONFIG section.');
end

summaryResults = table();
endpointReplicateResults = table();
slopeReplicateResults = table();

%% ========================= ANALYSE ASSAYS ============================

for assayIndex = 1:numberOfAssays

    currentAssay = assays(assayIndex);

    fprintf('\n============================================================\n');
    fprintf('Analysing condition %d of %d\n', ...
        assayIndex, ...
        numberOfAssays);

    fprintf('Cas12a: %s\n', ...
        char(currentAssay.Cas12a));

    fprintf('crRNA: %s\n', ...
        char(currentAssay.crRNA));

    fprintf('Condition: %s\n', ...
        char(currentAssay.condition));

    fprintf('SM: %s\n', ...
        char(currentAssay.SM));

    %% Validate configuration fields

    requiredFields = { ...
        'Cas12a', ...
        'crRNA', ...
        'condition', ...
        'specificity', ...
        'SM', ...
        'WT_wells', ...
        'MT_wells', ...
        'CTRL_wells'};

    for fieldIndex = 1:numel(requiredFields)

        currentField = requiredFields{fieldIndex};

        if ~isfield(currentAssay, currentField)

            error( ...
                'Assay %d is missing the field "%s".', ...
                assayIndex, ...
                currentField);
        end
    end

    %% Validate specificity

    specificityCode = upper(strtrim( ...
        string(currentAssay.specificity)));

    if specificityCode ~= "WT" && ...
            specificityCode ~= "MT"

        error([ ...
            'Specificity for "%s" must be "WT" or "MT".'], ...
            char(currentAssay.crRNA));
    end

    if specificityCode == "WT"
        specificityLabel = "WT-specific";
    else
        specificityLabel = "Mutant-specific";
    end

    fprintf('Specificity: %s\n', ...
        char(specificityLabel));

    %% Extract raw fluorescence

    WT_raw = extractWells( ...
        data, ...
        currentAssay.WT_wells);

    MT_raw = extractWells( ...
        data, ...
        currentAssay.MT_wells);

    CTRL_raw = extractWells( ...
        data, ...
        currentAssay.CTRL_wells);

    numberWTReplicates = size(WT_raw, 2);
    numberMTReplicates = size(MT_raw, 2);
    numberCTRLReplicates = size(CTRL_raw, 2);

    %% Check for missing values

    if any(isnan(WT_raw), 'all')
        warning( ...
            'One or more WT values are NaN for %s.', ...
            char(currentAssay.crRNA));
    end

    if any(isnan(MT_raw), 'all')
        warning( ...
            'One or more MT values are NaN for %s.', ...
            char(currentAssay.crRNA));
    end

    if any(isnan(CTRL_raw), 'all')
        warning( ...
            'One or more control values are NaN for %s.', ...
            char(currentAssay.crRNA));
    end

    %% Background correction

    controlMean = mean( ...
        CTRL_raw, ...
        2, ...
        'omitnan');

    WT_corrected = WT_raw - controlMean;
    MT_corrected = MT_raw - controlMean;

    if CLAMP_NEGATIVE_VALUES_TO_ZERO

        WT_corrected(WT_corrected < 0) = 0;
        MT_corrected(MT_corrected < 0) = 0;
    end

    %% Endpoint analysis

    WT_endpoint_replicates = ...
        WT_corrected(endpointIndex, :);

    MT_endpoint_replicates = ...
        MT_corrected(endpointIndex, :);

    WT_endpoint_mean = mean( ...
        WT_endpoint_replicates, ...
        'omitnan');

    WT_endpoint_SD = std( ...
        WT_endpoint_replicates, ...
        0, ...
        'omitnan');

    MT_endpoint_mean = mean( ...
        MT_endpoint_replicates, ...
        'omitnan');

    MT_endpoint_SD = std( ...
        MT_endpoint_replicates, ...
        0, ...
        'omitnan');

    %% Slope analysis

    WT_slope_replicates = calculateReplicateSlopes( ...
        slopeTime, ...
        WT_corrected(slopeMask, :));

    MT_slope_replicates = calculateReplicateSlopes( ...
        slopeTime, ...
        MT_corrected(slopeMask, :));

    WT_slope_mean = mean( ...
        WT_slope_replicates, ...
        'omitnan');

    WT_slope_SD = std( ...
        WT_slope_replicates, ...
        0, ...
        'omitnan');

    MT_slope_mean = mean( ...
        MT_slope_replicates, ...
        'omitnan');

    MT_slope_SD = std( ...
        MT_slope_replicates, ...
        0, ...
        'omitnan');

    %% Discrimination ratios

    if specificityCode == "MT"

        endpointNumerator = MT_endpoint_mean;
        endpointDenominator = WT_endpoint_mean;

        slopeNumerator = MT_slope_mean;
        slopeDenominator = WT_slope_mean;

        endpointFormula = "MT / WT";
        slopeFormula = "MT / WT";

    else

        endpointNumerator = WT_endpoint_mean;
        endpointDenominator = MT_endpoint_mean;

        slopeNumerator = WT_slope_mean;
        slopeDenominator = MT_slope_mean;

        endpointFormula = "WT / MT";
        slopeFormula = "WT / MT";
    end

    [endpointRatio, endpointWarning] = ...
        calculateSafeRatio( ...
        endpointNumerator, ...
        endpointDenominator);

    [slopeRatio, slopeWarning] = ...
        calculateSafeRatio( ...
        slopeNumerator, ...
        slopeDenominator);

    endpointInterpretation = ...
        interpretRatio(endpointRatio);

    slopeInterpretation = ...
        interpretRatio(slopeRatio);

    %% Display condition results

    fprintf('\nEndpoint results at %.2f min:\n', ...
        actualEndpointTime);

    fprintf('  WT corrected fluorescence: %.3f +/- %.3f RFU\n', ...
        WT_endpoint_mean, ...
        WT_endpoint_SD);

    fprintf('  MT corrected fluorescence: %.3f +/- %.3f RFU\n', ...
        MT_endpoint_mean, ...
        MT_endpoint_SD);

    fprintf('  Endpoint ratio (%s): %.3f\n', ...
        char(endpointFormula), ...
        endpointRatio);

    fprintf('  Interpretation: %s\n', ...
        char(endpointInterpretation));

    if strlength(endpointWarning) > 0

        fprintf('  Warning: %s\n', ...
            char(endpointWarning));
    end

    fprintf('\nSlope results from %.2f to %.2f min:\n', ...
        SLOPE_START_MIN, ...
        SLOPE_END_MIN);

    fprintf('  WT slope: %.3f +/- %.3f RFU/min\n', ...
        WT_slope_mean, ...
        WT_slope_SD);

    fprintf('  MT slope: %.3f +/- %.3f RFU/min\n', ...
        MT_slope_mean, ...
        MT_slope_SD);

    fprintf('  Slope ratio (%s): %.3f\n', ...
        char(slopeFormula), ...
        slopeRatio);

    fprintf('  Interpretation: %s\n', ...
        char(slopeInterpretation));

    if strlength(slopeWarning) > 0

        fprintf('  Warning: %s\n', ...
            char(slopeWarning));
    end

    %% Add summary row

    newSummaryRow = table( ...
        string(experimentName), ...
        string(currentAssay.Cas12a), ...
        string(currentAssay.crRNA), ...
        string(currentAssay.condition), ...
        specificityLabel, ...
        string(currentAssay.SM), ...
        actualEndpointTime, ...
        WT_endpoint_mean, ...
        WT_endpoint_SD, ...
        MT_endpoint_mean, ...
        MT_endpoint_SD, ...
        endpointFormula, ...
        endpointRatio, ...
        endpointInterpretation, ...
        WT_slope_mean, ...
        WT_slope_SD, ...
        MT_slope_mean, ...
        MT_slope_SD, ...
        slopeFormula, ...
        slopeRatio, ...
        slopeInterpretation, ...
        endpointWarning, ...
        slopeWarning, ...
        numberWTReplicates, ...
        numberMTReplicates, ...
        numberCTRLReplicates, ...
        string(EXPERIMENT_NOTES), ...
        'VariableNames', { ...
        'Experiment', ...
        'Cas12a', ...
        'crRNA', ...
        'Condition', ...
        'Specificity', ...
        'SM', ...
        'Endpoint_time_min', ...
        'WT_endpoint_corrected_mean_RFU', ...
        'WT_endpoint_corrected_SD_RFU', ...
        'MT_endpoint_corrected_mean_RFU', ...
        'MT_endpoint_corrected_SD_RFU', ...
        'Endpoint_ratio_formula', ...
        'Endpoint_discrimination_ratio', ...
        'Endpoint_interpretation', ...
        'WT_slope_mean_RFU_per_min', ...
        'WT_slope_SD_RFU_per_min', ...
        'MT_slope_mean_RFU_per_min', ...
        'MT_slope_SD_RFU_per_min', ...
        'Slope_ratio_formula', ...
        'Slope_discrimination_ratio', ...
        'Slope_interpretation', ...
        'Endpoint_warning', ...
        'Slope_warning', ...
        'Number_WT_replicates', ...
        'Number_MT_replicates', ...
        'Number_control_replicates', ...
        'Notes'});

    summaryResults = [ ...
        summaryResults; ...
        newSummaryRow];

    %% Save individual endpoint replicates

    maximumEndpointReplicates = max( ...
        numel(WT_endpoint_replicates), ...
        numel(MT_endpoint_replicates));

    for replicateIndex = 1:maximumEndpointReplicates

        WT_value = NaN;
        MT_value = NaN;

        WT_well = "";
        MT_well = "";

        if replicateIndex <= numel(WT_endpoint_replicates)

            WT_value = ...
                WT_endpoint_replicates(replicateIndex);

            WT_well = string( ...
                currentAssay.WT_wells{replicateIndex});
        end

        if replicateIndex <= numel(MT_endpoint_replicates)

            MT_value = ...
                MT_endpoint_replicates(replicateIndex);

            MT_well = string( ...
                currentAssay.MT_wells{replicateIndex});
        end

        newEndpointReplicateRow = table( ...
            string(experimentName), ...
            string(currentAssay.Cas12a), ...
            string(currentAssay.crRNA), ...
            string(currentAssay.condition), ...
            specificityLabel, ...
            string(currentAssay.SM), ...
            replicateIndex, ...
            WT_well, ...
            WT_value, ...
            MT_well, ...
            MT_value, ...
            'VariableNames', { ...
            'Experiment', ...
            'Cas12a', ...
            'crRNA', ...
            'Condition', ...
            'Specificity', ...
            'SM', ...
            'Replicate', ...
            'WT_well', ...
            'WT_corrected_endpoint_RFU', ...
            'MT_well', ...
            'MT_corrected_endpoint_RFU'});

        endpointReplicateResults = [ ...
            endpointReplicateResults; ...
            newEndpointReplicateRow];
    end

    %% Save individual replicate slopes

    maximumSlopeReplicates = max( ...
        numel(WT_slope_replicates), ...
        numel(MT_slope_replicates));

    for replicateIndex = 1:maximumSlopeReplicates

        WT_slope = NaN;
        MT_slope = NaN;

        WT_well = "";
        MT_well = "";

        if replicateIndex <= numel(WT_slope_replicates)

            WT_slope = ...
                WT_slope_replicates(replicateIndex);

            WT_well = string( ...
                currentAssay.WT_wells{replicateIndex});
        end

        if replicateIndex <= numel(MT_slope_replicates)

            MT_slope = ...
                MT_slope_replicates(replicateIndex);

            MT_well = string( ...
                currentAssay.MT_wells{replicateIndex});
        end

        newSlopeReplicateRow = table( ...
            string(experimentName), ...
            string(currentAssay.Cas12a), ...
            string(currentAssay.crRNA), ...
            string(currentAssay.condition), ...
            specificityLabel, ...
            string(currentAssay.SM), ...
            replicateIndex, ...
            WT_well, ...
            WT_slope, ...
            MT_well, ...
            MT_slope, ...
            'VariableNames', { ...
            'Experiment', ...
            'Cas12a', ...
            'crRNA', ...
            'Condition', ...
            'Specificity', ...
            'SM', ...
            'Replicate', ...
            'WT_well', ...
            'WT_slope_RFU_per_min', ...
            'MT_well', ...
            'MT_slope_RFU_per_min'});

        slopeReplicateResults = [ ...
            slopeReplicateResults; ...
            newSlopeReplicateRow];
    end
end

%% ========================= DISPLAY RESULTS ===========================

fprintf('\n\n============================================================\n');
fprintf('FINAL DISCRIMINATION RESULTS\n');
fprintf('============================================================\n\n');

disp(summaryResults(:, { ...
    'Experiment', ...
    'Cas12a', ...
    'crRNA', ...
    'Condition', ...
    'Specificity', ...
    'SM', ...
    'Endpoint_discrimination_ratio', ...
    'Slope_discrimination_ratio'}));

%% ================= SAVE INDIVIDUAL EXPERIMENT FILE ===================

individualOutputFile = fullfile( ...
    filePath, ...
    [experimentName, '_discrimination_analysis.xlsx']);

try

    writetable( ...
        summaryResults, ...
        individualOutputFile, ...
        'Sheet', 'Summary');

    writetable( ...
        endpointReplicateResults, ...
        individualOutputFile, ...
        'Sheet', 'Endpoint replicates');

    writetable( ...
        slopeReplicateResults, ...
        individualOutputFile, ...
        'Sheet', 'Slope replicates');

catch saveError

    error([ ...
        'The experiment-specific results could not be saved.\n', ...
        'Close the Excel file if it is already open.\n', ...
        'MATLAB message: %s'], ...
        saveError.message);
end

fprintf('\nExperiment-specific results saved as:\n%s\n', ...
    individualOutputFile);

%% =================== UPDATE MASTER RESULTS FILE ======================

masterNewRows = summaryResults(:, { ...
    'Experiment', ...
    'Cas12a', ...
    'crRNA', ...
    'Condition', ...
    'Specificity', ...
    'SM', ...
    'Endpoint_discrimination_ratio', ...
    'Slope_discrimination_ratio'});

masterNewRows.Properties.VariableNames = { ...
    'Experiment', ...
    'Cas12a', ...
    'crRNA', ...
    'Condition', ...
    'Specificity', ...
    'SM', ...
    'Endpoint_disc_ratio', ...
    'Slope_disc_ratio'};

try

    updateMasterResultsWorkbook( ...
        MASTER_RESULTS_FILE, ...
        MASTER_SHEET_NAME, ...
        masterNewRows, ...
        GOOD_RATIO_THRESHOLD, ...
        OK_RATIO_THRESHOLD);

    fprintf('\nMaster results workbook updated:\n%s\n', ...
        MASTER_RESULTS_FILE);

catch masterSaveError

    warning([ ...
        'The individual experiment workbook was saved, but the master ', ...
        'workbook could not be updated.\n', ...
        'Close the master workbook if it is open in Excel.\n', ...
        'MATLAB message: %s'], ...
        masterSaveError.message);
end

fprintf('\nAnalysis completed successfully.\n\n');

%% =========================== FUNCTIONS ===============================

function numericValue = convertSingleValueToNumber(rawValue)

    if isnumeric(rawValue)

        if isempty(rawValue)
            numericValue = NaN;
        else
            numericValue = double(rawValue);
        end

    elseif islogical(rawValue)

        numericValue = double(rawValue);

    elseif ischar(rawValue) || isstring(rawValue)

        currentText = strtrim(string(rawValue));

        if ismissing(currentText) || currentText == ""
            numericValue = NaN;
        else
            numericValue = str2double(currentText);
        end

    else

        numericValue = NaN;
    end
end


function timeMinutes = convertSingleTimeToMinutes(rawTime)

    currentText = strtrim(string(rawTime));

    parts = split(currentText, ':');

    if numel(parts) ~= 3

        error( ...
            'Time value "%s" is not in hh:mm:ss format.', ...
            char(currentText));
    end

    hoursValue = str2double(parts(1));
    minutesValue = str2double(parts(2));
    secondsValue = str2double(parts(3));

    timeMinutes = ...
        hoursValue * 60 + ...
        minutesValue + ...
        secondsValue / 60;
end


function wellData = extractWells(dataTable, requestedWells)

    availableWells = upper(strtrim( ...
        string(dataTable.Properties.VariableNames)));

    numberOfRequestedWells = ...
        numel(requestedWells);

    wellData = nan( ...
        height(dataTable), ...
        numberOfRequestedWells);

    for wellIndex = 1:numberOfRequestedWells

        requestedWell = upper(strtrim( ...
            string(requestedWells{wellIndex})));

        columnIndex = find( ...
            availableWells == requestedWell, ...
            1, ...
            'first');

        if isempty(columnIndex)

            error( ...
                'Well "%s" was not found in the reconstructed plate data.', ...
                char(requestedWell));
        end

        wellData(:, wellIndex) = ...
            dataTable{:, columnIndex};
    end
end


function replicateSlopes = calculateReplicateSlopes( ...
    timeVector, fluorescenceMatrix)

    timeVector = timeVector(:);

    numberOfReplicates = ...
        size(fluorescenceMatrix, 2);

    replicateSlopes = nan( ...
        1, ...
        numberOfReplicates);

    for replicateIndex = 1:numberOfReplicates

        currentFluorescence = ...
            fluorescenceMatrix(:, replicateIndex);

        validPoints = ...
            isfinite(timeVector) & ...
            isfinite(currentFluorescence);

        if sum(validPoints) < 2

            warning( ...
                'Replicate %d has fewer than two valid slope points.', ...
                replicateIndex);

            continue;
        end

        coefficients = polyfit( ...
            timeVector(validPoints), ...
            currentFluorescence(validPoints), ...
            1);

        replicateSlopes(replicateIndex) = ...
            coefficients(1);
    end
end


function [ratio, warningMessage] = calculateSafeRatio( ...
    numerator, denominator)

    warningMessage = "";

    if ~isfinite(numerator) || ...
            ~isfinite(denominator)

        ratio = NaN;

        warningMessage = ...
            "One or both ratio values are invalid.";

    elseif denominator == 0

        ratio = NaN;

        warningMessage = ...
            "The ratio denominator is zero.";

    elseif denominator < 0

        ratio = numerator / denominator;

        warningMessage = ...
            "The denominator is negative after background correction. " + ...
            "Interpret the ratio cautiously.";

    elseif abs(denominator) < 1

        ratio = numerator / denominator;

        warningMessage = ...
            "The denominator is close to zero. " + ...
            "The discrimination ratio may be unstable.";

    else

        ratio = numerator / denominator;
    end
end


function interpretation = interpretRatio(ratio)

    if ~isfinite(ratio)

        interpretation = "Not interpretable";

    elseif ratio < 0

        interpretation = ...
            "Negative ratio after background correction";

    elseif ratio < 0.95

        interpretation = ...
            "Signal is stronger in the wrong direction";

    elseif ratio <= 1.05

        interpretation = ...
            "Approximately no discrimination";

    elseif ratio < 2

        interpretation = ...
            "Limited discrimination";

    elseif ratio < 5

        interpretation = ...
            "Good discrimination";

    else

        interpretation = ...
            "Strong discrimination";
    end
end


function updateMasterResultsWorkbook( ...
    masterFile, ...
    sheetName, ...
    newRows, ...
    goodThreshold, ...
    okThreshold)

    masterFolder = fileparts(masterFile);

    if ~isempty(masterFolder) && ~isfolder(masterFolder)
        mkdir(masterFolder);
    end

    if isfile(masterFile)

        try

            existingResults = readtable( ...
                masterFile, ...
                'Sheet', sheetName, ...
                'VariableNamingRule', 'preserve');

        catch

            existingResults = table();
        end

    else

        existingResults = table();
    end

    if isempty(existingResults)

        combinedResults = newRows;

    else

        expectedNames = ...
            newRows.Properties.VariableNames;

        if ~all(ismember( ...
                expectedNames, ...
                existingResults.Properties.VariableNames))

            error([ ...
                'The existing master workbook does not contain ', ...
                'the expected columns.']);
        end

        existingResults = ...
            existingResults(:, expectedNames);

        combinedResults = [ ...
            existingResults; ...
            newRows];
    end

    writetable( ...
        combinedResults, ...
        masterFile, ...
        'Sheet', sheetName);

    colourMasterRatioCells( ...
        masterFile, ...
        sheetName, ...
        goodThreshold, ...
        okThreshold);
end


function colourMasterRatioCells( ...
    masterFile, ...
    sheetName, ...
    goodThreshold, ...
    okThreshold)

    excel = [];
    workbook = [];

    try

        excel = actxserver('Excel.Application');

        excel.Visible = false;
        excel.DisplayAlerts = false;

        workbook = excel.Workbooks.Open(masterFile);

        worksheets = workbook.Worksheets;
        worksheet = get(worksheets, 'Item', sheetName);

        usedRange = worksheet.UsedRange;
        numberOfRows = usedRange.Rows.Count;

        % Master workbook:
        %
        % A = Experiment
        % B = Cas12a
        % C = crRNA
        % D = Condition
        % E = Specificity
        % F = SM
        % G = Endpoint discrimination ratio
        % H = Slope discrimination ratio

        ratioColumnLetters = {'G', 'H'};

        greenFill  = excelRGB(198, 239, 206);
        yellowFill = excelRGB(255, 235, 156);
        redFill    = excelRGB(255, 199, 206);

        greenFont  = excelRGB(0, 97, 0);
        yellowFont = excelRGB(156, 101, 0);
        redFont    = excelRGB(156, 0, 6);

        for rowIndex = 2:numberOfRows

            for columnIndex = 1:numel(ratioColumnLetters)

                cellAddress = sprintf( ...
                    '%s%d', ...
                    ratioColumnLetters{columnIndex}, ...
                    rowIndex);

                currentCell = worksheet.Range(cellAddress);

                rawValue = currentCell.Value;

                if isnumeric(rawValue)

                    numericValue = double(rawValue);

                elseif ischar(rawValue) || isstring(rawValue)

                    numericValue = str2double(string(rawValue));

                else

                    numericValue = NaN;
                end

                % Remove previous formatting
                currentCell.Interior.Pattern = -4142;
                currentCell.Font.Bold = false;
                currentCell.Font.ColorIndex = -4105;

                if isfinite(numericValue)

                    currentCell.Interior.Pattern = 1;
                    currentCell.Font.Bold = true;

                    if numericValue >= goodThreshold

                        currentCell.Interior.Color = greenFill;
                        currentCell.Font.Color = greenFont;

                    elseif numericValue >= okThreshold

                        currentCell.Interior.Color = yellowFill;
                        currentCell.Font.Color = yellowFont;

                    else

                        currentCell.Interior.Color = redFill;
                        currentCell.Font.Color = redFont;
                    end
                end
            end
        end

        worksheet.Range('G:H').NumberFormat = '0.000';
        worksheet.Range('A1:H1').Font.Bold = true;
        worksheet.Columns.AutoFit();

        workbook.Save();
        workbook.Close(false);

        excel.Quit();
        delete(excel);

    catch formattingError

        if ~isempty(workbook)
            try
                workbook.Close(false);
            catch
            end
        end

        if ~isempty(excel)
            try
                excel.Quit();
                delete(excel);
            catch
            end
        end

        rethrow(formattingError);
    end
end


function colourValue = excelRGB( ...
    redValue, ...
    greenValue, ...
    blueValue)

    colourValue = ...
        double(redValue) + ...
        256 * double(greenValue) + ...
        65536 * double(blueValue);
end
