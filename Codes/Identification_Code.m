% --- Code clears workspace of any variables, etc ---
clear; clc;

% --- Code prompts the user to select file with all data (MS-Finder and MS-DIAL) ---
[filename, pathname] = uigetfile({'*.xlsx'}, 'Select the Excel File');
if isequal(filename,0)
    disp('User canceled file selection.');
    return;
end
filePath = fullfile(pathname, filename);

% --- Read full data ---
rawData = readcell(filePath);
header = rawData(1, :);  % Headers in row 1
data = rawData(2:end, :);

% --- Clean headers: if any cells are empty the code replaces it with NaN and any characters the code does not understand will be converted to string ---
    % ENSURE WHEN SIGNAL TO NOISE AND HEIGHT DATA FILES ARE COMBINED THAT THE SAMPLE NAMES ARE NOT DUPLICATED: MAY HAVE TO ADD A CHARACTER TO ONE OF THE DATASET SAMPLE NAMES
headerText = cell(1, numel(header));
for i = 1:numel(header)
    val = header{i};
    if (isstring(val) && ismissing(val)) || isempty(val) || (ischar(val) && strcmpi(val,'NaN'))
        headerText{i} = ['Var' num2str(i)];
    elseif ischar(val)
        headerText{i} = strtrim(val);
    elseif isnumeric(val)
        headerText{i} = ['Var' num2str(i)];
    else
        try
            headerText{i} = strtrim(char(string(val)));
        catch
            headerText{i} = ['Var' num2str(i)];
        end
    end
end

% --- Establishing which columns are most important for code ---
alignmentID_col = find(strcmpi(headerText, 'Alignment ID'), 1);
totalScore_col  = find(strcmpi(headerText, 'Total score'), 1);
metabolite_col  = find(strcmpi(headerText, 'Metabolite name'), 1);
comment_col     = find(strcmpi(headerText, 'Comment'), 1);
sample_cols = find(contains(headerText, '_'));

% --- Columns to copy from bestRow to blackFontRow ---
colsToCopyNames = {'Metabolite name', 'Adduct type', 'Formula', 'INCHIKEY', 'SMILES', 'Total score', 'Ontology'};
colsToCopy = zeros(1, length(colsToCopyNames));
for k = 1:length(colsToCopyNames)
    idx = find(strcmpi(headerText, colsToCopyNames{k}), 1);
    if isempty(idx)
        error(['Column ', colsToCopyNames{k}, ' not found']);
    end
    colsToCopy(k) = idx;
end

% --- Unique Alignment IDs: if MATLAB cannot read an Alignment ID it will convert it to string ---
alignmentIDs_raw = data(:, alignmentID_col);
try
    alignmentIDs = cell2mat(alignmentIDs_raw);
catch
    alignmentIDs = string(alignmentIDs_raw);
end
% --- Establishing variables ---
uniqueIDs = unique(alignmentIDs);

filteredData = {};
librarySource = {};
% --- Establishing that we would prefer no names containing these ---
undesiredSources = {'UNPD', 'CNP', 'LSM', 'PM'};

% --- Main loop ---
for i = 1:length(uniqueIDs)
    id = uniqueIDs(i);

    % --- Group rows based on Alignment IDs ---
    if isnumeric(id)
        groupRows = find(cell2mat(data(:, alignmentID_col)) == id);
    else
        groupRows = find(strcmp(string(data(:, alignmentID_col)), id));
    end

    % --- Read total scores and modify for BAF in house library by adding 1.5 points up to a total of 10 if needed ---
    scores = zeros(length(groupRows),1);
    for j = 1:length(groupRows)
        idx = groupRows(j);
        val = data{idx, totalScore_col};
        % Checks to make sure all scores are numeric and if not, converts to 0
        if isnumeric(val)
            scores(j) = val;
        else
            scores(j) = str2double(val);
            if isnan(scores(j))
                scores(j) = 0;
            end
        end
        % Where it searches for BAF in house library identified compounds
        commentVal = data{idx, comment_col};
        if iscell(commentVal), commentVal = commentVal{1}; end
        if ischar(commentVal) || isstring(commentVal)
            if contains(lower(string(commentVal)), 'baf')
                scores(j) = min(scores(j) + 1.5, 10);  % Cap at 10
                data{idx, totalScore_col} = scores(j); % Visually update score
            end
        end
    end

    % --- Find black font row ---
    blackFontRowIdx = [];
    for r = groupRows'
        sampleCells = data(r, sample_cols);
        hasBlackFont = any(cellfun(@(x) isnumeric(x) && ~isnan(x), sampleCells));
        if hasBlackFont
            blackFontRowIdx = r;
            break;
        end
    end

    % --- Handle no black row: this should normally not happen ---
    if isempty(blackFontRowIdx)
        [~, bestRelIdx] = max(scores);
        chosenRow = data(groupRows(bestRelIdx), :);
        filteredData(end+1, :) = chosenRow;
        librarySource{end+1, 1} = "MS-Finder";
        continue;
    end
    % --- Establishing that if all rows contain 0 for total score, compound should be considered as unknown ---
    if all(scores == 0)
        data{blackFontRowIdx, metabolite_col} = "unknown";
        data{blackFontRowIdx, totalScore_col} = 0;
        filteredData(end+1, :) = data(blackFontRowIdx, :);
        librarySource{end+1, 1} = "none";
        continue;
    end

    % --- Pick line with best total score ---
    [~, bestRelIdx] = max(scores);
    bestRow = groupRows(bestRelIdx);
    bestScore = scores(bestRelIdx);

    % --- Looks for all conditions and changes things if needed ---
        % This is for the names with UNPD, CNP, LMP, etc.
    metName = data{bestRow, metabolite_col};
    if ischar(metName) || isstring(metName)
        metNameStr = lower(string(metName));
        if any(contains(metNameStr, lower(undesiredSources)))
            for r = groupRows'
                if r == bestRow
                    continue;
                end
                otherName = data{r, metabolite_col};
                if ischar(otherName) || isstring(otherName)
                    otherStr = lower(string(otherName));
                    if ~any(contains(otherStr, lower(undesiredSources)))
                        if isnumeric(data{r, totalScore_col})
                            otherScore = data{r, totalScore_col};
                        else
                            otherScore = str2double(data{r, totalScore_col});
                        end
                        if abs(otherScore - bestScore) <= 0.5
                            bestRow = r;
                            break;
                        end
                    end
                end
            end
        end
    end

    % --- "not right" case with MS-DIAL found names ---
    if bestRow == blackFontRowIdx
        commentText = data{blackFontRowIdx, comment_col};
        if iscell(commentText), commentText = commentText{1}; end
        if ischar(commentText) || isstring(commentText)
            if contains(lower(string(commentText)), 'not right')
                altFound = false;
                for r = groupRows'
                    if r == blackFontRowIdx, continue; end
                    altName = data{r, metabolite_col};
                    if ischar(altName) || isstring(altName)
                        if ~any(contains(lower(string(altName)), lower(undesiredSources)))
                            bestRow = r;
                            altFound = true;
                            break;
                        end
                    end
                end
                if ~altFound
                    data{blackFontRowIdx, metabolite_col} = "unknown";
                    data{blackFontRowIdx, totalScore_col} = 0;
                    filteredData(end+1, :) = data(blackFontRowIdx, :);
                    librarySource{end+1, 1} = "none";
                    continue;
                end
            end
        end
    end

    % --- Final decision and data copy in different file ---
    if bestRow == blackFontRowIdx
        filteredData(end+1, :) = data(blackFontRowIdx, :);
        lib = assignLibraryFromComment(data{blackFontRowIdx, comment_col});
    else
        for c = colsToCopy
            data{blackFontRowIdx, c} = data{bestRow, c};
        end
        filteredData(end+1, :) = data(blackFontRowIdx, :);
        lib = "MS-Finder";
    end

    finalMet = data{blackFontRowIdx, metabolite_col};
    if ischar(finalMet) || isstring(finalMet)
        if strcmpi(strtrim(string(finalMet)), "unknown")
            lib = "none";
        end
    end
    librarySource{end+1, 1} = lib;
end

% --- Post-cleaning ---
for i = 1:size(filteredData,1)
    % Clean "Metabolite name" columns removing "low score" and weird characters such as "?" within names
    rawName = filteredData{i, metabolite_col};
    if ischar(rawName) || isstring(rawName)
        nameStr = regexprep(string(rawName), 'low score:\s*', '', 'ignorecase');
        nameStr = replace(nameStr, '?', '');
        filteredData{i, metabolite_col} = strtrim(nameStr);
    end
end

% --- Add Library column after Comment ---
varNames = matlab.lang.makeValidName(headerText);
commentPos = find(strcmpi(varNames, 'Comment'), 1);
finalTable = cell2table(filteredData, 'VariableNames', varNames);
finalTable.Library = librarySource;
newOrder = [1:commentPos, size(finalTable,2), commentPos+1:size(finalTable,2)-1];
finalTable = finalTable(:, newOrder);

% --- Replace "null" with "unknown" ---
finalCell = table2cell(finalTable);

for r = 1:size(finalCell,1)
    for c = 1:size(finalCell,2)
        if ischar(finalCell{r,c}) || isstring(finalCell{r,c})
            if strcmpi(string(finalCell{r,c}), 'null')
                finalCell{r,c} = "unknown";
            end
        end
    end
end

finalTable = cell2table(finalCell, 'VariableNames', finalTable.Properties.VariableNames);

% --- Save and open result: saves in new file called "Identification Results" wherever the original data was chosen from ---
outputFile = fullfile(pathname, 'Identification Results.xlsx');
writetable(finalTable, outputFile, 'FileType', 'spreadsheet');

if ispc
    winopen(outputFile);
elseif ismac
    system(['open "', outputFile, '"']);
else
    fprintf('Saved to: %s\n', outputFile);
end

% --- Helper function for the "Library" column ---
function lib = assignLibraryFromComment(commentVal)
    lib = "";
    if iscell(commentVal), commentVal = commentVal{1}; end
    if isempty(commentVal) || (isstring(commentVal) && ismissing(commentVal)), return; end
    txt = lower(string(commentVal));
    if contains(txt, "baf")
        lib = "In house";
    elseif contains(txt, "msdial")
        lib = "Lipidomics";
    elseif contains(txt, "mona")
        lib = "MoNA";
    elseif contains(txt, "RIKEN")
        lib = "RIKEN";
    elseif contains(txt, "GNPS")
        lib = "GNPS";
    else
        lib = "";
    end
end
