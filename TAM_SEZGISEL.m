function TAM_SEZGISEL
% TAM_SEZGISEL - Karma montaj hattinda GA veya ayrik ABC ile iki asamali dengeleme.
% Girdi: GA_ABC_4.0_girdi_yepyeni.xlsx

clc;
close all;
rng('shuffle', 'twister'); % Her calistirmada farkli bir baslangic durumu olustur.
runSeed = randi([1, 2^31-1]);
rng(runSeed, 'twister'); % Kullanilan tohumu kaydet ve deney boyunca sabit tut.
fprintf('Rastgele deney tohumu: %d\n', runSeed);

%% Yontem secimi
algorithmChoice = strtrim(input('Yontem secin: 1) GA  2) ABC: ', 's'));
while ~any(strcmp(algorithmChoice, {'1', '2'}))
    algorithmChoice = strtrim(input('GA icin 1, ABC icin 2 girin: ', 's'));
end
if strcmp(algorithmChoice, '1')
    algorithmName = 'GA';
else
    algorithmName = 'ABC';
end

%% Veri klasoru ve Excel girdisi
dataDir = fullfile(getenv('USERPROFILE'), 'OneDrive', 'Masaüstü', 'GA_ABC_4.0_veri_sonuc');
inputFile = fullfile(dataDir, 'GA_ABC_4.0_girdi_yepyeni.xlsx');
if ~isfile(inputFile)
    error('Girdi Excel dosyasi bulunamadi: %s', inputFile);
end

% Dosya Excel ile açılarak okunur; bu seçenek, MATLAB'ın yerleşik
% içe aktarıcısının bu XLSX dosyasını açamadığı durumda kullanılır.
T = readtable(inputFile, 'Sheet', 'Operasyonlar', 'UseExcel', true);
requiredVars = {'Code','TaskName','Group','ModelScope','TimeA_s','TimeB_s', ...
    'TimeC_s','PredA','PredB','PredC'};
if ~all(ismember(requiredVars, T.Properties.VariableNames))
    error('Excel dosyasinda gerekli sutunlar eksik. Beklenen: %s', strjoin(requiredVars, ', '));
end

allCode = strtrim(string(T.Code));
allName = string(T.TaskName);
allScope = string(T.ModelScope);
dummyNode = contains(lower(allName), "sanal başlangıç") | ...
    contains(lower(allName), "geçiş operasyonu");
keepRows = find(~dummyNode);
if isempty(keepRows)
    error('Excel girdisinde atanabilir operasyon bulunamadi.');
end

modelNames = ["A", "B", "C"];
timeColumnNames = {'TimeA_s', 'TimeB_s', 'TimeC_s'};
predColumnNames = {'PredA', 'PredB', 'PredC'};
nModels = numel(modelNames);
taskCode = allCode(keepRows);
taskName = allName(keepRows);
taskGroup = string(T.Group(keepRows));
modelScope = allScope(keepRows);
nTasks = numel(taskCode);

if numel(unique(taskCode)) ~= nTasks
    error('Operasyon kodlari tekil degil; Excel verisindeki kodlari kontrol edin.');
end

taskPresent = false(nTasks, nModels);
for i = 1:nTasks
    scopeParts = split(upper(erase(modelScope(i), " ")), "/");
    for m = 1:nModels
        taskPresent(i, m) = any(scopeParts == modelNames(m));
    end
end

allTimes = zeros(height(T), nModels);
for m = 1:nModels
    values = double(T.(timeColumnNames{m}));
    values(~isfinite(values)) = 0; % Modelde bulunmayan gorevlerin suresi 0 olur.
    if any(values < 0)
        error('%s sure sutununda negatif deger var.', timeColumnNames{m});
    end
    allTimes(:, m) = values;
end
taskTime = allTimes(keepRows, :);
taskTime(~taskPresent) = 0;

% Sanal baslangic ve sifir sureli grup gecis dugumleri atanmaz; oncul baglantilari
% gercek operasyonlara acilarak uretim gruplari arasindaki sira korunur.
codeToIndex = containers.Map(cellstr(taskCode), 1:nTasks);
predByModel = cell(1, nModels);
for m = 1:nModels
    edgeList = zeros(0, 2);
    predColumn = T.(predColumnNames{m});
    for i = 1:nTasks
        if ~taskPresent(i, m), continue; end
        predText = strtrim(string(predColumn(keepRows(i))));
        if strlength(predText) == 0 || predText == "—" || predText == "-"
            continue;
        end
        predCodes = strtrim(split(predText, ','));
        for p = 1:numel(predCodes)
            predecessorCode = predCodes(p);
            if strlength(predecessorCode) == 0 || predecessorCode == "—" || predecessorCode == "-"
                continue;
            end
            expandedCodes = expandVirtualPredecessors(predecessorCode, predColumn, ...
                allCode, dummyNode);
            for q = 1:numel(expandedCodes)
                predecessorKey = char(expandedCodes(q));
                if ~isKey(codeToIndex, predecessorKey)
                    error('%s gorevinin %s onculu Excel tablosunda bulunamadi.', ...
                        char(taskCode(i)), predecessorKey);
                end
                predecessorIndex = codeToIndex(predecessorKey);
                if ~taskPresent(predecessorIndex, m)
                    error('%s gorevi, kapsaminda olmadigi %s modelindeki %s gorevine oncul yapilmis.', ...
                        predecessorKey, char(modelNames(m)), char(taskCode(i)));
                end
                edgeList(end + 1, :) = [predecessorIndex, i]; %#ok<AGROW>
            end
        end
    end
    predByModel{m} = unique(edgeList, 'rows');
    % Her modelin kendi oncelik agi ayri ayri cevrim kontrolunden gecer.
    fprintf('Oncelik agi kontrol ediliyor: Model %s | Excel: %s\n', ...
        char(modelNames(m)), inputFile);
    topologicalOrder(predByModel{m}, nTasks, taskCode, modelNames(m));
end

% Oncelik aglari model bazinda tutulur; ortak gorevlerin fiziksel konumu paylasilir.
activeModels = any(taskPresent, 1);
[modelTasks, modelSuccessors, modelIndegree] = buildModelPrecedenceGraphs( ...
    taskPresent, predByModel, nTasks);
predecessorListsByModel = cell(1, nModels);
for m = 1:nModels
    predecessorListsByModel{m} = cell(nTasks, 1);
    edges = predByModel{m};
    for e = 1:size(edges, 1)
        predecessorListsByModel{m}{edges(e, 2)}(end + 1) = edges(e, 1); %#ok<AGROW>
    end
end

% Ortak gorevler tek bir GA geniyle temsil edilir. S77 ve S78, B'deki
% hibrit motor/jenerator montaji ile C'deki elektrik motoru montaji ayni
% fiziksel operasyon olmadigindan model bazinda ayri genlerle atanir.
modelVariantTaskCodes = ["S77", "S78"];
sharedAssignmentMask = sum(taskPresent, 2) > 1 & ...
    ~ismember(taskCode, modelVariantTaskCodes);
[assignmentGeneIndex, assignmentGeneTasks, assignmentGeneModels] = ...
    buildAssignmentGeneMap(taskPresent, taskCode, modelVariantTaskCodes);
[componentIds, componentOrder, componentSuccessors, componentSizes, componentIsCyclic] = ...
    buildCoupledPrecedenceComponents(assignmentGeneIndex, predByModel);
fprintf('Not: Ortak gorevlerin konumu ortaktir; S77/S78 B ve C varyantlari ayri atanir.\n');

nComponents = numel(componentSizes);
componentLoads = zeros(nComponents, nModels);
for gene = 1:numel(assignmentGeneTasks)
    task = assignmentGeneTasks(gene);
    for m = assignmentGeneModels{gene}
        componentLoads(componentIds(gene), m) = ...
            componentLoads(componentIds(gene), m) + taskTime(task, m);
    end
end
cyclicComponentIds = find(componentIsCyclic);
coupledCycleLowerBound = 0;
if ~isempty(cyclicComponentIds)
    coupledCycleLowerBound = max(max(componentLoads(cyclicComponentIds, :)));
end
fprintf('Sabit konum ve modeller arasi cevrimli oncelik gruplari alt siniri: %.2f sn (%.2f dk)\n', ...
    coupledCycleLowerBound, coupledCycleLowerBound / 60);

cyclicGroupSummaryTable = table(zeros(0,1), zeros(0,1), strings(0,1), ...
    zeros(0,1), zeros(0,1), zeros(0,1), ...
    'VariableNames', {'Group','TaskCount','TaskCodes','LoadA_s','LoadB_s','LoadC_s'});
cyclicGroupDetailTable = table(zeros(0,1), strings(0,1), strings(0,1), ...
    strings(0,1), zeros(0,1), zeros(0,1), zeros(0,1), ...
    'VariableNames', {'Group','Code','TaskName','ModelScope','TimeA_s','TimeB_s','TimeC_s'});
if ~isempty(cyclicComponentIds)
    summaryRows = cell(numel(cyclicComponentIds), 6);
    detailRows = cell(0, 7);
    for g = 1:numel(cyclicComponentIds)
        component = cyclicComponentIds(g);
        genes = find(componentIds == component);
        tasksInGroup = unique(assignmentGeneTasks(genes));
        summaryRows{g,1} = component;
        summaryRows{g,2} = numel(tasksInGroup);
        summaryRows{g,3} = strjoin(cellstr(taskCode(tasksInGroup)), ', ');
        summaryRows{g,4} = componentLoads(component,1);
        summaryRows{g,5} = componentLoads(component,2);
        summaryRows{g,6} = componentLoads(component,3);
        for task = tasksInGroup(:)'
            detailRows(end + 1,:) = {component, taskCode(task), taskName(task), ...
                modelScope(task), taskTime(task,1), taskTime(task,2), taskTime(task,3)}; %#ok<AGROW>
        end
    end
    cyclicGroupSummaryTable = cell2table(summaryRows, 'VariableNames', ...
        {'Group','TaskCount','TaskCodes','LoadA_s','LoadB_s','LoadC_s'});
    cyclicGroupDetailTable = cell2table(detailRows, 'VariableNames', ...
        {'Group','Code','TaskName','ModelScope','TimeA_s','TimeB_s','TimeC_s'});
end
minimumCycleTime = max(taskTime(:)); % Saniye.
if minimumCycleTime <= 0
    error('Pozitif islem suresi bulunan operasyon yok.');
end

recommendedStations = 1;
for m = 1:nModels
    if ~activeModels(m), continue; end
    modelLowerBound = stationLowerBound(taskTime(:, m), predByModel{m}, minimumCycleTime);
    recommendedStations = max(recommendedStations, modelLowerBound);
end
fprintf('Excel girdisinden okunan atanabilir operasyon: %d (sanal/gecis dugumleri haric)\n', nTasks);
fprintf('En uzun tek operasyon suresi (tek-gorev cevrim alt siniri): %.2f sn (%.2f dk)\n', ...
    minimumCycleTime, minimumCycleTime / 60);
fprintf('Tek-gorev alt sinirinda is yukune gore istasyon alt siniri: %d\n', recommendedStations);

% Istasyon sayisi kullaniciya sorulmaz. Ilk asama, eski 8 dakika civarindaki
% GA akisiyla ayni teorik alt sinir K ust sinirini kullanarak cevrimi kucultur.
stationReductionCycleLimit = NaN; % NaN: cevrim odakli; sayisal: hat etkinligi asamasi.
stationCountMode = 'Otomatik K ust siniri (teorik alt sinir)';
cycleTimeMode = 'Otomatik';

%% Hat tipi ve istasyon siniri
layoutInput = input('Hat yerlesimi: L) Lineer, U) U tipi (L/U): ', 's');
layoutChoice = upper(strtrim(layoutInput));
while ~any(strcmp(layoutChoice, {'L', 'U'}))
    layoutInput = input('L veya U girin: ', 's');
    layoutChoice = upper(strtrim(layoutInput));
end
if layoutChoice == 'L'
    layoutName = 'Lineer';
else
    layoutName = 'U tipi';
end

K = recommendedStations;
fprintf('Otomatik istasyon ust siniri K=%d (bu deger kullanilan istasyon sayisi degildir).\n', K);

%% GA / ABC ayarlari
psize = 50; % GA populasyon boyutu; ABC icin besin kaynagi sayisi.
ABCTrialLimit = 50; % Iyilesmeyen kaynagin scout tarafindan yenilenme esigi.
CR = 0.80;
MR = 0.20; % Atama genleri icin birey basina gen mutasyon orani.
tournamentSize = 3;
MaxIter = readPositiveInteger('Kac iterasyon yapilsin?: ');
stagnationLimit = 5000;
diversificationWindow = 250; % Plato halinde arama populasyonunu yenile.
fprintf('Erken durdurma: en iyi uygunluk %d ardışık iterasyonda iyileşmezse arama durur.\n', stagnationLimit);
fprintf('GA cesitlendirme: %d iyilesmesiz iterasyonda elit korunup populasyon yenilenir.\n', diversificationWindow);
showChoice = upper(strtrim(input('Her iterasyon gosterilsin mi? (E/H): ', 's')));
while ~any(strcmp(showChoice, {'E', 'H'}))
    showChoice = upper(strtrim(input('E veya H girin: ', 's')));
end
showEachIteration = strcmp(showChoice, 'E');

%% Baslangic populasyonu
if layoutChoice == 'L'
    maxPosition = K;
else
    maxPosition = 2 * K;
end
nAssignmentGenes = numel(assignmentGeneTasks);
population = zeros(psize, nAssignmentGenes);
for i = 1:psize
    seedSequences = cell(1, nModels);
    for m = 1:nModels
        if activeModels(m)
            seedSequences{m} = randomTopologicalSequence( ...
                modelSuccessors{m}, modelIndegree{m});
        else
            seedSequences{m} = [];
        end
    end
    seedAssignment = decodeModelSequences(seedSequences, modelTasks, ...
        taskPresent, taskTime, predecessorListsByModel, K, layoutChoice, ...
        sharedAssignmentMask);
    genes = assignmentMatrixToGenes(seedAssignment, assignmentGeneIndex, ...
        assignmentGeneTasks, assignmentGeneModels, K, layoutChoice);
    if i > 1
        genes = mutateAssignmentGenes(genes, 0.02, maxPosition);
    end
    genes = repairAssignmentGenes(genes, componentIds, componentOrder, ...
        componentSuccessors);
    population(i, :) = genes;
    if mod(i, max(1, ceil(psize / 10))) == 0 || i == psize
        fprintf('Baslangic populasyonu: %d/%d cozum hazirlandi.\n', i, psize);
    end
end

fitness = zeros(psize, 1);
initialCycleTimes = zeros(psize, 1);
initialUsedStations = zeros(psize, 1);
initialLastStationIndices = zeros(psize, 1);
initialOccupiedStationCounts = zeros(psize, 1);
initialPrecedenceViolations = zeros(psize, 1);
initialModelCycles = zeros(psize, nModels);
initialAssignments = cell(psize, 1);
for i = 1:psize
    initialAssignment = assignmentGenesToMatrix(population(i, :), ...
        assignmentGeneIndex, taskPresent, K, layoutChoice);
    [fitness(i), initialCycleTimes(i), initialLoads, initialUsedStations(i), ...
        initialPrecedenceViolations(i), initialModelCycles(i, :)] = ...
        evaluateMixedAssignment(initialAssignment, taskTime, K, ...
        predByModel, activeModels, layoutChoice, stationReductionCycleLimit);
    initialAssignments{i} = initialAssignment;
    initialOccupiedStationCounts(i) = sum(any(initialLoads > 0, 2));
    lastIndex = find(any(initialLoads > 0, 2), 1, 'last');
    if isempty(lastIndex), lastIndex = 0; end
    initialLastStationIndices(i) = lastIndex;
end
[bestFitness, bestIndex] = min(fitness);
bestGenes = population(bestIndex, :);
bestInitialIndex = bestIndex;
bestInitialCycle = initialCycleTimes(bestInitialIndex);
medianInitialCycle = median(initialCycleTimes);
worstInitialCycle = max(initialCycleTimes);
bestInitialAssignment = initialAssignments{bestInitialIndex};
[~, ~, bestInitialLoads, bestInitialUsedStations, ~, bestInitialCycleByModel] = ...
    evaluateMixedAssignment(bestInitialAssignment, taskTime, K, ...
    predByModel, activeModels, layoutChoice, stationReductionCycleLimit);
bestInitialLastStationIndex = find(any(bestInitialLoads > 0, 2), 1, 'last');
if isempty(bestInitialLastStationIndex), bestInitialLastStationIndex = 0; end
bestInitialOccupiedCount = sum(any(bestInitialLoads > 0, 2));
[bestInitialMaxLoad, maxLoadLinearIndex] = max(bestInitialLoads(:));
[bestInitialMaxLoadStation, bestInitialMaxLoadModel] = ...
    ind2sub(size(bestInitialLoads), maxLoadLinearIndex);
fprintf('\nBaslangic populasyonu cevrim suresi ozeti (%d cozum):\n', psize);
fprintf('En iyi: %.2f sn (%.2f dk) | Dolu istasyon: %d | Son istasyon indeksi: %d\n', ...
    bestInitialCycle, bestInitialCycle / 60, bestInitialOccupiedCount, bestInitialLastStationIndex);
fprintf('En iyi ilk cozumde model cevrimleri: A=%.2f, B=%.2f, C=%.2f sn\n', ...
    bestInitialCycleByModel(1), bestInitialCycleByModel(2), bestInitialCycleByModel(3));
fprintf('En agir istasyon: %d | Model %s yuk: %.2f sn\n', ...
    bestInitialMaxLoadStation, char(modelNames(bestInitialMaxLoadModel)), bestInitialMaxLoad);
fprintf('Ortanca: %.2f sn (%.2f dk)\n', ...
    medianInitialCycle, medianInitialCycle / 60);
fprintf('En kotu: %.2f sn (%.2f dk)\n', ...
    worstInitialCycle, worstInitialCycle / 60);

% GA baslamadan once ilk populasyonu ve tum atamalari Excel'e yaz.
if ~isfolder(dataDir), mkdir(dataDir); end
initialStamp = datestr(now, 'yyyymmdd_HHMMSS');
initialFile = fullfile(dataDir, ['GA_ABC_4.0_baslangic_cozumleri_' initialStamp '.xlsx']);
initialSummaryTable = table(repmat(runSeed, psize, 1), (1:psize)', fitness, initialCycleTimes, ...
    initialCycleTimes / 60, initialModelCycles(:,1), initialModelCycles(:,2), ...
    initialModelCycles(:,3), initialOccupiedStationCounts, ...
    initialLastStationIndices, initialPrecedenceViolations, ...
    'VariableNames', {'Tohum','Solution','Fitness_s','WorstCycle_s','WorstCycle_min', ...
    'ModelA_s','ModelB_s','ModelC_s','OccupiedStationCount','LastStationIndex', ...
    'PrecedenceViolations'});

detailCount = psize * nnz(taskTime > 0);
detailSolution = zeros(detailCount, 1);
detailCode = strings(detailCount, 1);
detailTaskName = strings(detailCount, 1);
detailGroup = strings(detailCount, 1);
detailModel = strings(detailCount, 1);
detailStation = zeros(detailCount, 1);
detailSide = strings(detailCount, 1);
detailTime = zeros(detailCount, 1);
detailRow = 0;
for solution = 1:psize
    assignment = initialAssignments{solution};
    for m = 1:nModels
        activeTasks = find(taskTime(:, m) > 0);
        for task = activeTasks'
            detailRow = detailRow + 1;
            detailSolution(detailRow) = solution;
            detailCode(detailRow) = taskCode(task);
            detailTaskName(detailRow) = taskName(task);
            detailGroup(detailRow) = taskGroup(task);
            detailModel(detailRow) = modelNames(m);
            detailStation(detailRow) = abs(assignment(task, m));
            if layoutChoice == 'U'
                if assignment(task, m) < 0
                    detailSide(detailRow) = "Cikis";
                else
                    detailSide(detailRow) = "Giris";
                end
            else
                detailSide(detailRow) = "Lineer";
            end
            detailTime(detailRow) = taskTime(task, m);
        end
    end
end
initialDetailTable = table(detailSolution(1:detailRow), detailCode(1:detailRow), ...
    detailTaskName(1:detailRow), detailGroup(1:detailRow), detailModel(1:detailRow), ...
    detailStation(1:detailRow), detailSide(1:detailRow), detailTime(1:detailRow), ...
    'VariableNames', {'Solution','Code','TaskName','Group','Model','Station', ...
    'LineSide','Time_s'});
writetable(initialSummaryTable, initialFile, 'Sheet', 'BaslangicOzet');
writetable(initialDetailTable, initialFile, 'Sheet', 'BaslangicAtamalar');
writetable(cyclicGroupSummaryTable, initialFile, 'Sheet', 'CevrimliGruplar');
writetable(cyclicGroupDetailTable, initialFile, 'Sheet', 'CevrimliGorevler');
fprintf('Baslangic populasyonu Excel dosyasina kaydedildi: %s\n', initialFile);

bestHistory = zeros(MaxIter + 1, 1);
bestHistory(1) = bestFitness;
completedIterations1 = 0;
stagnationCount1 = 0;

if strcmp(algorithmChoice, '1')
    %% Genetik algoritma dongusu
    for iteration = 1:MaxIter
    previousBest = bestFitness;
    offspring = zeros(psize, nAssignmentGenes);
    child = 1;
    while child <= psize
        parent1 = tournamentSelect(population, fitness, tournamentSize);
        parent2 = tournamentSelect(population, fitness, tournamentSize);
        child1 = parent1;
        child2 = parent2;
        if rand <= CR
            mask = rand(1, nAssignmentGenes) < 0.5;
            child1(mask) = parent2(mask);
            child2(mask) = parent1(mask);
        end
        child1 = mutateAssignmentGenes(child1, MR, maxPosition);
        child1 = repairAssignmentGenes(child1, componentIds, componentOrder, ...
            componentSuccessors);
        offspring(child, :) = child1;
        child = child + 1;
        if child <= psize
            child2 = mutateAssignmentGenes(child2, MR, maxPosition);
            child2 = repairAssignmentGenes(child2, componentIds, componentOrder, ...
                componentSuccessors);
            offspring(child, :) = child2;
            child = child + 1;
        end
    end

    offspringFitness = zeros(psize, 1);
    for i = 1:psize
        childAssignment = assignmentGenesToMatrix(offspring(i, :), ...
            assignmentGeneIndex, taskPresent, K, layoutChoice);
        offspringFitness(i) = evaluateMixedAssignment(childAssignment, taskTime, K, ...
            predByModel, activeModels, layoutChoice, stationReductionCycleLimit);
    end
    [worstFitness, worstIndex] = max(offspringFitness);
    if bestFitness < worstFitness
        offspring(worstIndex, :) = bestGenes;
        offspringFitness(worstIndex) = bestFitness;
    end
    population = offspring;
    fitness = offspringFitness;
    [generationBest, generationIndex] = min(fitness);
    if generationBest < bestFitness
        bestFitness = generationBest;
        bestGenes = population(generationIndex, :);
    end
    if bestFitness < previousBest - 1e-12 * max(1, abs(previousBest))
        stagnationCount1 = 0;
    else
        stagnationCount1 = stagnationCount1 + 1;
    end

    % Elitizmi korurken plato durumunda arama alanini yeniden kesfet.
    % Bir kisim birey yeni rastgele topolojik siralardan, kalani en iyi
    % bireyin daha guclu mutasyonlarindan olusturulur.
    if stagnationCount1 >= diversificationWindow && stagnationCount1 < stagnationLimit
        randomCount = max(1, floor(0.10 * (psize - 1)));
        diversifiedPopulation = zeros(psize, nAssignmentGenes);
        diversifiedPopulation(1,:) = bestGenes;
        for i = 2:psize
            if i <= 1 + randomCount
                diversifiedPopulation(i,:) = randomFeasibleAssignmentGenes( ...
                    nModels, modelSuccessors, modelIndegree, modelTasks, ...
                    taskPresent, taskTime, predecessorListsByModel, K, ...
                    layoutChoice, sharedAssignmentMask, assignmentGeneIndex, ...
                    assignmentGeneTasks, assignmentGeneModels, componentIds, ...
                    componentOrder, componentSuccessors);
            else
                diversifiedPopulation(i,:) = mutateAssignmentGenes( ...
                    bestGenes, max(0.08, 4 * MR), maxPosition);
                diversifiedPopulation(i,:) = repairAssignmentGenes( ...
                    diversifiedPopulation(i,:), componentIds, componentOrder, ...
                    componentSuccessors);
            end
        end
        diversifiedFitness = zeros(psize, 1);
        for i = 1:psize
            candidate = assignmentGenesToMatrix(diversifiedPopulation(i,:), ...
                assignmentGeneIndex, taskPresent, K, layoutChoice);
            diversifiedFitness(i) = evaluateMixedAssignment(candidate, taskTime, ...
                K, predByModel, activeModels, layoutChoice, ...
                stationReductionCycleLimit);
        end
        population = diversifiedPopulation;
        fitness = diversifiedFitness;
        [restartBest, restartIndex] = min(fitness);
        if restartBest < bestFitness
            bestFitness = restartBest;
            bestGenes = population(restartIndex,:);
            stagnationCount1 = 0;
            fprintf('GA cesitlendirmesi iyilestirme buldu: %.2f sn.\n', bestFitness);
        else
            stagnationCount1 = 0;
            fprintf('GA cesitlendirmesi uygulandi; en iyi cozum korundu: %.2f sn.\n', bestFitness);
        end
    end
    completedIterations1 = iteration;
    bestHistory(iteration + 1) = bestFitness;

    if showEachIteration
        bestAssignment = assignmentGenesToMatrix(bestGenes, ...
            assignmentGeneIndex, taskPresent, K, layoutChoice);
        [~, currentCycle, ~, currentUsedStations] = evaluateMixedAssignment( ...
            bestAssignment, taskTime, K, predByModel, activeModels, layoutChoice, ...
            stationReductionCycleLimit);
        fprintf('Iterasyon %d/%d | En kotu model cevrimi: %.2f sn (%.2f dk) | Istasyon: %d/%d\n', ...
            iteration, MaxIter, currentCycle, currentCycle / 60, currentUsedStations, K);
    elseif mod(iteration, max(1, ceil(MaxIter / 20))) == 0 || iteration == MaxIter
        fprintf('%s ilerleme: %d/%d iterasyon (%.0f%%) | En iyi uygunluk: %.2f sn\n', ...
            algorithmName, iteration, MaxIter, 100 * iteration / MaxIter, bestFitness);
    end
    if stagnationCount1 >= stagnationLimit
        fprintf('1. asama erken durdu: en iyi uygunluk %d iterasyondur iyilesmedi.\n', stagnationLimit);
        break;
    end
end
bestHistory = bestHistory(1:completedIterations1 + 1);

else
    [population, fitness, bestGenes, bestFitness, bestHistory, completedIterations1] = runDiscreteABC( ...
        population, fitness, MaxIter, stagnationLimit, ABCTrialLimit, maxPosition, ...
        componentIds, componentOrder, componentSuccessors, assignmentGeneIndex, ...
        taskPresent, K, layoutChoice, taskTime, predByModel, activeModels, ...
        stationReductionCycleLimit, showEachIteration, '1. asama');
end

%% En iyi cozumun raporlanmasi
gaBestGenes = bestGenes;
gaBestAssignment = assignmentGenesToMatrix(gaBestGenes, assignmentGeneIndex, ...
    taskPresent, K, layoutChoice);
[~, gaBestCycle, ~, gaBestStationCount, gaBestViolations, gaBestCycleByModel] = ...
    evaluateMixedAssignment(gaBestAssignment, taskTime, K, predByModel, ...
    activeModels, layoutChoice, stationReductionCycleLimit);

bestGenes = gaBestGenes;
fprintf('\n1. asama tamamlandi: cevrim=%.2f sn | gercek dolu istasyon=%d | ust sinir K=%d\n', ...
    gaBestCycle, gaBestStationCount, K);
stage2Choice = upper(strtrim(input( ...
    'Cevrim sinirini koruyup hat etkinligini artiran 2. asamaya gecilsin mi? (E/H): ', 's')));
while ~any(strcmp(stage2Choice, {'E','H'}))
    stage2Choice = upper(strtrim(input('E veya H girin: ', 's')));
end
stage2Ran = strcmp(stage2Choice, 'E');
if stage2Ran
    stage2Status = 'Evet';
else
    stage2Status = 'Hayir';
end
stage1OccupiedStations = gaBestStationCount;
stage1CycleTime = gaBestCycle;
stage2History = [];
completedIterations2 = 0;
greedySeedFound = false;
greedySeedAdded = false;
greedySeedFitness = NaN;
greedySeedCycle = NaN;
greedySeedStations = NaN;
stage2InitialBestFitness = NaN;
stage2InitialCycle = NaN;
stage2InitialStations = NaN;

if stage2Ran
    fprintf('\n2. asama basladi: cevrim ust siniri %.2f sn; hat etkinligini artirmak.\n', ...
        stage1CycleTime);
    [greedyGenes, greedySeedFound, greedySeedFitness] = buildCoupledGreedyPackingSeed( ...
        taskTime, taskPresent, predByModel, activeModels, assignmentGeneIndex, ...
        assignmentGeneTasks, assignmentGeneModels, componentIds, componentLoads, ...
        componentOrder, componentSuccessors, K, layoutChoice, ...
        stage1CycleTime, gaBestAssignment);
    if ~greedySeedFound
        warning(['Sifirdan paketleme ilk asama cevrim sinirinda uygun cozum uretemedi. ' ...
            'Ikinci asama atlandi ve ilk asama sonucu korunuyor.']);
        stage2Ran = false;
        stage2Status = 'Atlandi (paketleme uygun cozum bulamadi)';
        bestGenes = gaBestGenes;
    else
        greedySeedAdded = true;
        greedyAssignment = assignmentGenesToMatrix(greedyGenes, ...
            assignmentGeneIndex, taskPresent, K, layoutChoice);
        [greedySeedFitness, greedySeedCycle, ~, greedySeedStations] = ...
            evaluateMixedAssignment(greedyAssignment, taskTime, K, ...
            predByModel, activeModels, layoutChoice, stage1CycleTime);
        fprintf('Sifirdan paketleme baslangici: %d istasyon | cevrim %.2f sn | N x C %.2f\n', ...
            greedySeedStations, greedySeedCycle, greedySeedStations * greedySeedCycle);
        fprintf('Eski istasyon atamalari ikinci asama populasyonuna aktarilmiyor.\n');

        % The second-stage population starts from the packed-from-zero solution.
        % Every other initial chromosome is a repaired variation of that seed.
        stage2Population = zeros(psize, nAssignmentGenes);
        stage2Population(1,:) = greedyGenes;
        if psize > 1
            variationRates = linspace(MR, max(0.06, 4 * MR), psize - 1);
            for i = 2:psize
                stage2Population(i,:) = mutateAssignmentGenes(greedyGenes, ...
                    variationRates(i - 1), maxPosition);
                stage2Population(i,:) = repairAssignmentGenes(stage2Population(i,:), ...
                    componentIds, componentOrder, componentSuccessors);
            end
        end
        stage2Fitness = zeros(psize, 1);
        for i = 1:psize
            candidate = assignmentGenesToMatrix(stage2Population(i,:), ...
                assignmentGeneIndex, taskPresent, K, layoutChoice);
            stage2Fitness(i) = evaluateMixedAssignment(candidate, taskTime, K, ...
                predByModel, activeModels, layoutChoice, stage1CycleTime);
        end
        [stage2BestFitness, stage2BestIndex] = min(stage2Fitness);
        stage2BestGenes = stage2Population(stage2BestIndex,:);
        stage2InitialBestFitness = stage2BestFitness;
        stage2InitialAssignment = assignmentGenesToMatrix(stage2BestGenes, ...
            assignmentGeneIndex, taskPresent, K, layoutChoice);
        [~, stage2InitialCycle, ~, stage2InitialStations] = evaluateMixedAssignment( ...
            stage2InitialAssignment, taskTime, K, predByModel, activeModels, ...
            layoutChoice, stage1CycleTime);
        fprintf('Paketleme varyasyonlarinin en iyi ilk cozum: %d istasyon | cevrim %.2f sn | N x C %.2f\n', ...
            stage2InitialStations, stage2InitialCycle, stage2InitialBestFitness);
        stage2History = zeros(MaxIter + 1, 1);
        stage2History(1) = stage2BestFitness;

        if strcmp(algorithmChoice, '1')
        stagnationCount2 = 0;
        for iteration2 = 1:MaxIter
            previousBest2 = stage2BestFitness;
            offspring = zeros(psize, nAssignmentGenes);
            child = 1;
            while child <= psize
                parent1 = tournamentSelect(stage2Population, stage2Fitness, tournamentSize);
                parent2 = tournamentSelect(stage2Population, stage2Fitness, tournamentSize);
                child1 = parent1;
                child2 = parent2;
                if rand <= CR
                    mask = rand(1, nAssignmentGenes) < 0.5;
                    child1(mask) = parent2(mask);
                    child2(mask) = parent1(mask);
                end
                child1 = repairAssignmentGenes(mutateAssignmentGenes(child1, MR, maxPosition), ...
                    componentIds, componentOrder, componentSuccessors);
                offspring(child,:) = child1;
                child = child + 1;
                if child <= psize
                    child2 = repairAssignmentGenes(mutateAssignmentGenes(child2, MR, maxPosition), ...
                        componentIds, componentOrder, componentSuccessors);
                    offspring(child,:) = child2;
                    child = child + 1;
                end
            end
            offspringFitness = zeros(psize, 1);
            for i = 1:psize
                candidate = assignmentGenesToMatrix(offspring(i,:), ...
                    assignmentGeneIndex, taskPresent, K, layoutChoice);
                offspringFitness(i) = evaluateMixedAssignment(candidate, taskTime, K, ...
                    predByModel, activeModels, layoutChoice, stage1CycleTime);
            end
            [worstFitness, worstIndex] = max(offspringFitness);
            if stage2BestFitness < worstFitness
                offspring(worstIndex,:) = stage2BestGenes;
                offspringFitness(worstIndex) = stage2BestFitness;
            end
            stage2Population = offspring;
            stage2Fitness = offspringFitness;
            [generationBest, generationIndex] = min(stage2Fitness);
            if generationBest < stage2BestFitness
                stage2BestFitness = generationBest;
                stage2BestGenes = stage2Population(generationIndex,:);
            end
            if stage2BestFitness < previousBest2 - 1e-12 * max(1, abs(previousBest2))
                stagnationCount2 = 0;
            else
                stagnationCount2 = stagnationCount2 + 1;
            end
            completedIterations2 = iteration2;
            stage2History(iteration2 + 1) = stage2BestFitness;
            if showEachIteration
                candidate = assignmentGenesToMatrix(stage2BestGenes, ...
                    assignmentGeneIndex, taskPresent, K, layoutChoice);
                [~, currentCycle2, ~, currentOccupied2] = evaluateMixedAssignment( ...
                    candidate, taskTime, K, predByModel, activeModels, layoutChoice, ...
                    NaN);
                fprintf('2. asama %s %d/%d | Cevrim: %.2f sn | Dolu istasyon: %d | N x C: %.2f\n', ...
                    algorithmName, iteration2, MaxIter, currentCycle2, currentOccupied2, ...
                    currentOccupied2 * currentCycle2);
            elseif mod(iteration2, max(1, ceil(MaxIter / 20))) == 0 || iteration2 == MaxIter
                fprintf('2. asama %s: %d/%d (%0.f%%) | Etkinlik amaci N x C: %.2f istasyon-sn\n', ...
                    algorithmName, iteration2, MaxIter, 100 * iteration2 / MaxIter, stage2BestFitness);
            end
            if stagnationCount2 >= stagnationLimit
                fprintf('2. asama erken durdu: en iyi uygunluk %d iterasyondur iyilesmedi.\n', stagnationLimit);
                break;
            end
        end
        stage2History = stage2History(1:completedIterations2 + 1);
        else
            [stage2Population, stage2Fitness, stage2BestGenes, ...
                stage2BestFitness, stage2History, completedIterations2] = runDiscreteABC( ...
                stage2Population, stage2Fitness, MaxIter, stagnationLimit, ABCTrialLimit, ...
                maxPosition, componentIds, componentOrder, componentSuccessors, ...
                assignmentGeneIndex, taskPresent, K, layoutChoice, taskTime, ...
                predByModel, activeModels, stage1CycleTime, ...
                showEachIteration, '2. asama');
        end
        bestGenes = stage2BestGenes;
    end
else
    fprintf('2. asama atlandi; ilk asamanin cevrim odakli sonucu korunuyor.\n');
end
bestAssignment = assignmentGenesToMatrix(bestGenes, assignmentGeneIndex, ...
    taskPresent, K, layoutChoice);
% Bos istasyon numaralarini kaldir: sirali yeniden numaralandirma gorev
% yuklerini ve oncelik siralarini korur, fiziksel hat araligini gercek dolu
% istasyon sayisina esitler.
bestAssignment = compactAssignmentStations(bestAssignment, taskTime, layoutChoice);
[bestFitness, worstCycleTime, stationLoads, usedStations, precedenceViolations, cycleByModel] = ...
    evaluateMixedAssignment(bestAssignment, taskTime, K, predByModel, activeModels, ...
    layoutChoice, NaN);
if precedenceViolations ~= 0
    error('En iyi atama oncelik kosulunu saglamiyor (%d ihlal). Gecerli cozum raporlanmadi.', ...
        precedenceViolations);
end
if stage2Ran && worstCycleTime > stage1CycleTime + 1e-9
    error('2. asama cevrim sinirini koruyamadi. Ilk asama=%.6f sn, 2. asama=%.6f sn.', ...
        stage1CycleTime, worstCycleTime);
end

if stage2Ran
    methodLabel = sprintf('%s (sezgisel baslangicli, iki asamali)', algorithmName);
else
    methodLabel = sprintf('%s (yalnizca 1. asama)', algorithmName);
end
fprintf('\n--- %s karma hat sonucu | %s ---\n', methodLabel, layoutName);
lastStationIndex = find(any(stationLoads > 0, 2), 1, 'last');
if isempty(lastStationIndex), lastStationIndex = 0; end
fprintf('Yontem: %s | Tamamlanan iterasyon: %d | Istasyon ust siniri K: %d | Gercek dolu istasyon: %d | Son istasyon numarasi: %d\n', ...
    algorithmName, completedIterations1, K, usedStations, lastStationIndex);
fprintf('Bos istasyon numaralari kaldirildi; raporlanan fiziksel istasyon araligi 1-%d olarak sikistirildi.\n', ...
    lastStationIndex);
fprintf('2. asama: %s | 2. asama tamamlanan iterasyon: %d | Ilk asama dolu istasyon: %d | Sonuc dolu istasyon: %d | Ilk asama cevrimi: %.2f sn\n', ...
    stage2Status, completedIterations2, stage1OccupiedStations, usedStations, stage1CycleTime);
fprintf('En yuksek model cevrim suresi: %.2f sn (%.2f dk)\n', ...
    worstCycleTime, worstCycleTime / 60);
for m = 1:nModels
    if activeModels(m)
        fprintf('Model %s cevrim suresi: %.2f sn (%.2f dk)\n', ...
            char(modelNames(m)), cycleByModel(m), cycleByModel(m) / 60);
    end
end
fprintf('Oncelik ihlali: %d\n', precedenceViolations);
fprintf('Etkinlik formulu: modelin toplam gorev suresi / (gercek dolu istasyon sayisi x ortak hat cevrimi).\n');
efficiencyByModel = NaN(1, nModels);
for m = 1:nModels
    if activeModels(m) && usedStations > 0 && cycleByModel(m) > 0
        efficiencyByModel(m) = 100 * sum(taskTime(:, m)) / ...
            (usedStations * worstCycleTime);
        fprintf('Model %s hat etkinligi: %.2f %% (payda: %d dolu istasyon x ortak cevrim %.2f sn)\n', ...
            char(modelNames(m)), efficiencyByModel(m), usedStations, worstCycleTime);
    end
end

fprintf('\nDolu istasyon gorevleri ve model bazli yukler (sn):\n');
occupiedStationIndices = find(any(stationLoads > 0, 2));
for k = occupiedStationIndices'
    fprintf('Istasyon %d: ', k);
    for m = 1:nModels
        assigned = find(abs(bestAssignment(:, m)) == k & taskTime(:, m) > 0);
        for q = assigned'
            if layoutChoice == 'U'
                if bestAssignment(q, m) > 0, side = 'giris'; else, side = 'cikis'; end
                fprintf('%s(%s;%s) ', char(taskCode(q)), char(modelNames(m)), side);
            else
                fprintf('%s(%s) ', char(taskCode(q)), char(modelNames(m)));
            end
        end
    end
    fprintf('| A=%.2f, B=%.2f, C=%.2f\n', stationLoads(k, 1), ...
        stationLoads(k, 2), stationLoads(k, 3));
end

%% Sonuclari veri klasorune kaydet
if ~isfolder(dataDir), mkdir(dataDir); end
stamp = datestr(now, 'yyyymmdd_HHMMSS');
resultFile = fullfile(dataDir, ['TAM_SEZGISEL_sonuclari_' stamp '.xlsx']);
summaryTable = table(runSeed, string(methodLabel), string(layoutName), string(stationCountMode), ...
    string(cycleTimeMode), K, usedStations, usedStations, ...
    lastStationIndex, stage1OccupiedStations, stage1CycleTime, stage2Ran, ...
    completedIterations1, completedIterations2, stagnationLimit, ...
    worstCycleTime, worstCycleTime/60, cycleByModel(1), cycleByModel(2), cycleByModel(3), ...
    usedStations, worstCycleTime, ...
    efficiencyByModel(1), efficiencyByModel(2), efficiencyByModel(3), ...
    precedenceViolations, recommendedStations, ...
    coupledCycleLowerBound, numel(cyclicComponentIds), ...
    'VariableNames', {'Tohum','Yontem','HatTipi','IstasyonSayisiModu','CevrimSuresiModu', ...
    'IstasyonUstSiniri_K','KullanilanIstasyon','DoluIstasyonSayisi', ...
    'SonIstasyonIndeksi','Asama1DoluIstasyon','Asama1Cevrim_sn','Asama2Yurutuldu', ...
    'Asama1TamamlananIterasyon','Asama2TamamlananIterasyon','ErkenDurdurmaEsigi', ...
    'EnKotuCevrim_sn','EnKotuCevrim_dk','ModelA_sn','ModelB_sn','ModelC_sn', ...
    'EtkinlikPaydasiIstasyon','EtkinlikPaydasiOrtakCevrim_sn', ...
    'EtkinlikA_pct','EtkinlikB_pct','EtkinlikC_pct','OncelikIhlali','IstasyonAltSiniri', ...
    'CevrimliGrupAltSiniri_sn','CevrimliGrupSayisi'});

stationByModel = abs(bestAssignment);
stationByModel(~taskPresent) = NaN;
sideByModel = strings(nTasks, nModels);
assignmentRule = repmat("Ortak gorev: ortak istasyon konumu", nTasks, 1);
assignmentRule(taskCode == "S77") = ...
    "S77: B hibrit motor/jenerator; C elektrik cekis motoru; ayri konum";
assignmentRule(taskCode == "S78") = ...
    "S78: B hibrit motor/jenerator baglantisi; C elektrik motoru baglantisi; ayri konum";
for m = 1:nModels
    sideByModel(taskPresent(:, m), m) = "Lineer";
    if layoutChoice == 'U'
        sideByModel(bestAssignment(:, m) > 0, m) = "Giriş";
        sideByModel(bestAssignment(:, m) < 0, m) = "Çıkış";
    end
end
assignmentTable = table(taskCode, taskName, taskGroup, modelScope, assignmentRule, ...
    stationByModel(:,1), stationByModel(:,2), stationByModel(:,3), ...
    sideByModel(:,1), sideByModel(:,2), sideByModel(:,3), ...
    taskTime(:,1), taskTime(:,2), taskTime(:,3), ...
    'VariableNames', {'Code','TaskName','Group','ModelScope','AssignmentRule', ...
    'StationA','StationB','StationC','LineSideA','LineSideB','LineSideC', ...
    'TimeA_s','TimeB_s','TimeC_s'});
loadTable = table(occupiedStationIndices, stationLoads(occupiedStationIndices,1), ...
    stationLoads(occupiedStationIndices,2), stationLoads(occupiedStationIndices,3), ...
    'VariableNames', {'Station','LoadA_s','LoadB_s','LoadC_s'});
convergenceTable = table((0:completedIterations1)', bestHistory, ...
    'VariableNames', {'Iteration','BestFitness_s'});
writetable(summaryTable, resultFile, 'Sheet', 'Ozet');
writetable(assignmentTable, resultFile, 'Sheet', 'Atamalar');
writetable(loadTable, resultFile, 'Sheet', 'IstasyonYukleri');
writetable(convergenceTable, resultFile, 'Sheet', 'Yakinsama');
if stage2Ran
    stage2ConvergenceTable = table((0:completedIterations2)', stage2History, ...
        'VariableNames', {'Iteration','BestEfficiencyObjective_NxC'});
    writetable(stage2ConvergenceTable, resultFile, 'Sheet', 'Asama2Yakinsama');

    comparisonTable = table( ...
        [string(algorithmName) + " 1. asama"; ...
         "Sifirdan paketleme cozum"; ...
         "Paketleme varyasyonlarinin en iyisi"; ...
         string(algorithmName) + " 2. asama sonu"], ...
        [true; greedySeedAdded; true; true], ...
        [stage1OccupiedStations; greedySeedStations; stage2InitialStations; usedStations], ...
        [stage1CycleTime; greedySeedCycle; stage2InitialCycle; worstCycleTime], ...
        [stage1OccupiedStations * stage1CycleTime; ...
         greedySeedStations * greedySeedCycle; ...
         stage2InitialStations * stage2InitialCycle; usedStations * worstCycleTime], ...
        [false; false; false; true], ...
        'VariableNames', {'Cozum','CevrimSinirindaUygun','DoluIstasyon', ...
        'Cevrim_sn','HatEtkinligiAmaci_NxC','SecilenSonuc'});
    writetable(comparisonTable, resultFile, 'Sheet', 'Asama2Karsilastirma');
end
writetable(cyclicGroupSummaryTable, resultFile, 'Sheet', 'CevrimliGruplar');
writetable(cyclicGroupDetailTable, resultFile, 'Sheet', 'CevrimliGorevler');

fig = figure('Color', 'w', 'Visible', 'off');
plot(0:completedIterations1, bestHistory, 'LineWidth', 1.5);
xlabel('İterasyon');
ylabel('En iyi uygunluk (saniye)');
title(sprintf('%s yakınsama grafiği - %s', algorithmName, layoutName));
grid on;
saveas(fig, fullfile(dataDir, sprintf('TAM_SEZGISEL_%s_yakinsama_%s.png', algorithmName, stamp)));
close(fig);
fprintf('\nSonuc Excel dosyasi kaydedildi: %s\n', resultFile);
fprintf('Yakin sama grafigi de ayni klasore kaydedildi.\n');
end % Ana TAM_SEZGISEL fonksiyonu burada kapanir.

%% Yerel yardimci fonksiyonlar
function value = readPositiveInteger(promptText)
value = str2double(input(promptText, 's'));
while ~isscalar(value) || ~isfinite(value) || value < 1 || value ~= floor(value)
    value = str2double(input('Pozitif bir tam sayi girin: ', 's'));
end
end

function [bestGenes, found, bestFitness] = buildCoupledGreedyPackingSeed(taskTime, ...
    taskPresent, predByModel, activeModels, assignmentGeneIndex, ...
    assignmentGeneTasks, assignmentGeneModels, componentIds, componentLoads, ...
    componentOrder, componentSuccessors, K, layoutChoice, cycleLimit, baseAssignment)
% Build from zero by packing shared/coupled precedence components together.
nModels = size(taskTime, 2);
nComponents = size(componentLoads, 1);
nGenes = numel(assignmentGeneTasks);
nAttempts = 9;
maxRank = K;
rankToStation = 1:K;
if layoutChoice == 'U'
    maxRank = 2 * K;
    rankToStation = [1:K, K:-1:1];
end

componentPredecessors = cell(nComponents, 1);
for component = 1:nComponents
    for successor = componentSuccessors{component}
        componentPredecessors{successor}(end + 1) = component; %#ok<AGROW>
    end
end

baseGenes = assignmentMatrixToGenes(baseAssignment, assignmentGeneIndex, ...
    assignmentGeneTasks, assignmentGeneModels, K, layoutChoice);
baseComponentRank = zeros(nComponents, 1);
for gene = 1:nGenes
    component = componentIds(gene);
    baseComponentRank(component) = max(baseComponentRank(component), baseGenes(gene));
end
componentSize = max(componentLoads(:, activeModels), [], 2);
maxComponentLoad = max([componentSize; 1]);
bestGenes = zeros(1, nGenes);
found = false;
bestFitness = inf;

for attempt = 1:nAttempts
    switch attempt
        case 1
            priorityScore = componentSize;
        case 2
            priorityScore = -componentSize;
        case 3
            priorityScore = componentSize .* (0.65 + 0.70 * rand(nComponents, 1));
        case 4
            priorityScore = componentSize + 0.50 * maxComponentLoad * rand(nComponents, 1);
        case 5
            priorityScore = rand(nComponents, 1);
        case 6
            priorityScore = componentSize .* (0.25 + 1.50 * rand(nComponents, 1));
        case 7
            priorityScore = componentSize + 0.10 * maxComponentLoad * rand(nComponents, 1);
        case 8
            priorityScore = componentSize .* (0.85 + 0.30 * rand(nComponents, 1));
        otherwise
            % First-stage ranks guide only candidate order. Station assignments
            % themselves are rebuilt from zero below.
            priorityScore = -baseComponentRank * (maxComponentLoad + 1) + componentSize;
    end

    componentAssigned = false(nComponents, 1);
    componentRank = zeros(nComponents, 1);
    stationLoads = zeros(K, nModels);
    for rank = 1:maxRank
        station = rankToStation(rank);
        while true
            readyComponents = zeros(0, 1);
            for component = 1:nComponents
                if componentAssigned(component), continue; end
                predecessors = componentPredecessors{component};
                if all(componentAssigned(predecessors))
                    readyComponents(end + 1, 1) = component; %#ok<AGROW>
                end
            end
            if isempty(readyComponents), break; end

            fitting = false(size(readyComponents));
            for q = 1:numel(readyComponents)
                component = readyComponents(q);
                nextLoad = stationLoads(station, :) + componentLoads(component, :);
                fitting(q) = all(nextLoad(activeModels) <= cycleLimit + 1e-9);
            end
            fittingComponents = readyComponents(fitting);
            if isempty(fittingComponents), break; end

            [~, candidateIndex] = max(priorityScore(fittingComponents));
            chosenComponent = fittingComponents(candidateIndex);
            componentRank(chosenComponent) = rank;
            componentAssigned(chosenComponent) = true;
            stationLoads(station, :) = stationLoads(station, :) + ...
                componentLoads(chosenComponent, :);
        end
    end
    if ~all(componentAssigned), continue; end

    genes = componentRank(componentIds)';
    genes = repairAssignmentGenes(genes, componentIds, componentOrder, ...
        componentSuccessors);
    candidate = assignmentGenesToMatrix(genes, assignmentGeneIndex, ...
        taskPresent, K, layoutChoice);
    [fitness, cycleTime, ~, ~, violations] = evaluateMixedAssignment( ...
        candidate, taskTime, K, predByModel, activeModels, layoutChoice, cycleLimit);
    if violations == 0 && cycleTime <= cycleLimit + 1e-9 && fitness < bestFitness
        bestGenes = genes;
        bestFitness = fitness;
        found = true;
    end
end
end


function [bestGenes, found, bestFitness] = buildGreedyPackingSeed(taskTime, ...
    taskPresent, modelTasks, modelSuccessors, modelIndegree, predecessorListsByModel, ...
    predByModel, activeModels, sharedAssignmentMask, assignmentGeneIndex, ...
    assignmentGeneTasks, assignmentGeneModels, componentIds, componentOrder, ...
    componentSuccessors, K, layoutChoice, cycleLimit, baseAssignment)
% Build several precedence-feasible largest-candidate packings and retain the
% best one that survives common-task synchronization and the shared cycle cap.
nModels = size(taskTime, 2);
nAttempts = 9;
bestGenes = zeros(1, numel(assignmentGeneTasks));
found = false;
bestFitness = inf;

for attempt = 1:nAttempts
    assignment = zeros(size(taskTime));
    allModelsFeasible = true;
    for m = 1:nModels
        if ~activeModels(m), continue; end
        tasks = modelTasks{m};
        localTimes = taskTime(tasks, m);
        localTimes = localTimes(:);
        nLocal = numel(tasks);
        maxTime = max([localTimes; 1]);

        % Attempt 1 is strict longest-processing-time-first. Later attempts
        % perturb priorities to escape poor greedy choices and ties.
        switch attempt
            case 1
                priorityScore = localTimes;
            case 2
                priorityScore = -localTimes;
            case 3
                priorityScore = localTimes .* (0.65 + 0.70 * rand(nLocal, 1));
            case 4
                priorityScore = localTimes + 0.50 * maxTime * rand(nLocal, 1);
            case 5
                priorityScore = rand(nLocal, 1);
            case 6
                priorityScore = localTimes .* (0.25 + 1.50 * rand(nLocal, 1));
            case 7
                priorityScore = localTimes + 0.10 * maxTime * rand(nLocal, 1);
            case 8
                priorityScore = localTimes .* (0.85 + 0.30 * rand(nLocal, 1));
            otherwise
                % Fallback task ordering only: rebuild all station assignments
                % from zero, using the first-stage rank as a precedence-friendly
                % priority if all largest-candidate variants were infeasible.
                baseRanks = abs(baseAssignment(tasks, m));
                if layoutChoice == 'U'
                    exitTasks = baseAssignment(tasks, m) < 0;
                    baseRanks(exitTasks) = 2 * K - baseRanks(exitTasks) + 1;
                end
                priorityScore = -baseRanks(:) * (maxTime + 1) + localTimes;
        end
        [~, priorityOrder] = sort(priorityScore, 'descend');
        sequence = priorityTopologicalSort(priorityOrder', ...
            modelSuccessors{m}, modelIndegree{m});
        [modelAssignment, modelFeasible] = decodeOneModelAtCycle( ...
            sequence, tasks, taskTime(:, m), predecessorListsByModel{m}, ...
            K, layoutChoice, cycleLimit);
        if ~modelFeasible
            allModelsFeasible = false;
            break;
        end
        assignment(:, m) = modelAssignment;
    end
    if ~allModelsFeasible, continue; end

    % Shared operations and cross-model coupled components must remain aligned.
    try
        assignment = synchronizeCommonTaskPositions(assignment, taskPresent, ...
            predecessorListsByModel, K, layoutChoice, sharedAssignmentMask);
    catch
        continue;
    end
    genes = assignmentMatrixToGenes(assignment, assignmentGeneIndex, ...
        assignmentGeneTasks, assignmentGeneModels, K, layoutChoice);
    genes = repairAssignmentGenes(genes, componentIds, componentOrder, ...
        componentSuccessors);
    repairedAssignment = assignmentGenesToMatrix(genes, assignmentGeneIndex, ...
        taskPresent, K, layoutChoice);
    [fitness, cycleTime, ~, ~, violations] = evaluateMixedAssignment( ...
        repairedAssignment, taskTime, K, predByModel, activeModels, ...
        layoutChoice, cycleLimit);

    if violations == 0 && cycleTime <= cycleLimit + 1e-9 && fitness < bestFitness
        bestGenes = genes;
        bestFitness = fitness;
        found = true;
    end
end
end

function [f, worstCycleTime, loads, usedStations, violations, cycleByModel] = ...
    evaluateMixedAssignment(x, taskTime, K, predByModel, activeModels, layoutChoice, ...
    stationReductionCycleLimit)
stationGene = abs(x);
nModels = size(taskTime, 2);
loads = zeros(K, nModels);
for m = 1:nModels
    activeTasks = taskTime(:, m) > 0;
    loads(:, m) = accumarray(stationGene(activeTasks, m), taskTime(activeTasks, m), ...
        [K, 1], @sum, 0);
end
usedMask = any(loads > 0, 2);
occupiedStationCount = sum(usedMask);
lastUsedStation = find(usedMask, 1, 'last');
if isempty(lastUsedStation), lastUsedStation = 0; end
% Kullanilan istasyon sayisi bos olmayan istasyon kimliklerinin sayisidir;
% K ve son istasyon numarasi ayri raporlanir.
usedStations = occupiedStationCount;
cycleByModel = max(loads, [], 1);
worstCycleTime = max(cycleByModel(activeModels));

violations = 0;
for m = 1:nModels
    pred = predByModel{m};
    if isempty(pred), continue; end
    modelStations = stationGene(:, m);
    if layoutChoice == 'U'
        rank = modelStations;
        exitSide = x(:, m) < 0;
        rank(exitSide) = 2 * K - modelStations(exitSide) + 1;
        differentStations = modelStations(pred(:,1)) ~= modelStations(pred(:,2));
        violations = violations + sum(differentStations & ...
            (rank(pred(:,1)) > rank(pred(:,2))));
    else
        violations = violations + sum(modelStations(pred(:,1)) > modelStations(pred(:,2)));
    end
end

% Ceza buyuklugu, kisit disi cozumlerin gecerli cozumlerden secilmesini engeller.
violationPenalty = (sum(taskTime(:)) + max(taskTime(:)) + 1) * max(1, violations);
penaltyBase = sum(taskTime(:)) + max(taskTime(:)) + 1;
if isfinite(stationReductionCycleLimit)
    % 2. asama: cevrim ust sinirini koruyup N*C carpimini kucult.
    % Is yuku sabit oldugundan bu, hesaplanan hat etkinligini artirir.
    if worstCycleTime <= stationReductionCycleLimit + 1e-9
        emptySlotsBeforeLast = max(0, lastUsedStation - usedStations);
        f = usedStations * worstCycleTime + ...
            1e-6 * lastUsedStation / max(1, K) + ...
            1e-7 * emptySlotsBeforeLast / max(1, K);
    else
        maximumFeasibleObjective = K * stationReductionCycleLimit;
        f = maximumFeasibleObjective + 1 + penaltyBase * ...
            (worstCycleTime - stationReductionCycleLimit);
    end
else
    % 1. asama: cevrim suresini kucult; esitlikte onceki arama davranisini
    % korumak icin son istasyon indeksini ikincil olcut olarak kullan.
    f = worstCycleTime + 1e-6 * lastUsedStation;
end
if violations > 0
    f = f + violationPenalty;
end
end

function x = compactAssignmentStations(x, taskTime, layoutChoice)
% Remap the occupied physical station IDs to consecutive numbers 1..N.
% The mapping is strictly increasing, so precedence order and station loads
% are unchanged. For a U-line, keep each task's entry/exit side sign.
active = taskTime > 0;
occupiedIds = unique(abs(x(active)));
if isempty(occupiedIds), return; end
map = zeros(max(occupiedIds), 1);
map(occupiedIds) = (1:numel(occupiedIds))';
for m = 1:size(x, 2)
    tasks = find(active(:, m));
    oldIds = abs(x(tasks, m));
    newIds = map(oldIds);
    if layoutChoice == 'U'
        side = sign(x(tasks, m));
        x(tasks, m) = side .* newIds;
    else
        x(tasks, m) = newIds;
    end
end
end

function [modelTasks, modelSuccessors, modelIndegree] = ...
    buildModelPrecedenceGraphs(taskPresent, predByModel, nTasks)
nModels = size(taskPresent, 2);
modelTasks = cell(1, nModels);
modelSuccessors = cell(1, nModels);
modelIndegree = cell(1, nModels);
for m = 1:nModels
    modelTasks{m} = find(taskPresent(:, m))';
    nLocal = numel(modelTasks{m});
    globalToLocal = zeros(nTasks, 1);
    globalToLocal(modelTasks{m}) = 1:nLocal;
    edges = predByModel{m};
    localEdges = [globalToLocal(edges(:, 1)), globalToLocal(edges(:, 2))];
    localEdges = unique(localEdges, 'rows');
    successors = cell(nLocal, 1);
    indegree = zeros(1, nLocal);
    for e = 1:size(localEdges, 1)
        u = localEdges(e, 1);
        v = localEdges(e, 2);
        successors{u}(end + 1) = v; %#ok<AGROW>
        indegree(v) = indegree(v) + 1;
    end
    modelSuccessors{m} = successors;
    modelIndegree{m} = indegree;
end
end

function [geneIndex, geneTasks, geneModels] = ...
    buildAssignmentGeneMap(taskPresent, taskCode, modelVariantTaskCodes)
[nTasks, nModels] = size(taskPresent);
geneIndex = zeros(nTasks, nModels);
geneTasks = zeros(1, 0);
geneModels = cell(1, 0);
for task = 1:nTasks
    presentModels = find(taskPresent(task, :));
    if isempty(presentModels), continue; end
    isModelVariant = any(taskCode(task) == modelVariantTaskCodes);
    if numel(presentModels) > 1 && ~isModelVariant
        nextGene = numel(geneTasks) + 1;
        geneTasks(nextGene) = task;
        geneModels{nextGene} = presentModels;
        geneIndex(task, presentModels) = nextGene;
    else
        for m = presentModels
            nextGene = numel(geneTasks) + 1;
            geneTasks(nextGene) = task;
            geneModels{nextGene} = m;
            geneIndex(task, m) = nextGene;
        end
    end
end
end

function [componentIds, componentOrder, componentSuccessors, componentSizes, componentIsCyclic] = ...
    buildCoupledPrecedenceComponents(geneIndex, predByModel)
nGenes = max(geneIndex(:));
geneEdges = zeros(0, 2);
for m = 1:numel(predByModel)
    edges = predByModel{m};
    if isempty(edges), continue; end
    geneEdges = [geneEdges; geneIndex(edges(:,1),m), geneIndex(edges(:,2),m)]; %#ok<AGROW>
end
geneEdges = unique(geneEdges, 'rows');
if isempty(geneEdges)
    assignmentGraph = digraph;
    assignmentGraph = addnode(assignmentGraph, nGenes);
else
    assignmentGraph = digraph(geneEdges(:,1), geneEdges(:,2), [], nGenes);
end
[componentIds, ~] = conncomp(assignmentGraph, 'Type', 'strong');
componentIds = componentIds(:);
nComponents = max(componentIds);
componentSizes = accumarray(componentIds, 1, [nComponents, 1]);
componentIsCyclic = componentSizes > 1;
selfLoops = geneEdges(:,1) == geneEdges(:,2);
if any(selfLoops)
    componentIsCyclic(unique(componentIds(geneEdges(selfLoops,1)))) = true;
end

componentEdges = [componentIds(geneEdges(:,1)), componentIds(geneEdges(:,2))];
componentEdges = unique(componentEdges(componentEdges(:,1) ~= componentEdges(:,2), :), 'rows');
if isempty(componentEdges)
    componentGraph = digraph;
    componentGraph = addnode(componentGraph, nComponents);
else
    componentGraph = digraph(componentEdges(:,1), componentEdges(:,2), [], nComponents);
end
componentOrder = toposort(componentGraph);
componentSuccessors = cell(nComponents, 1);
for e = 1:size(componentEdges, 1)
    componentSuccessors{componentEdges(e,1)}(end + 1) = componentEdges(e,2); %#ok<AGROW>
end
end

function genes = assignmentMatrixToGenes(assignment, geneIndex, geneTasks, geneModels, K, layoutChoice)
genes = zeros(1, numel(geneModels));
for gene = 1:numel(geneModels)
    task = geneTasks(gene);
    model = geneModels{gene}(1);
    value = assignment(task, model);
    if layoutChoice == 'U' && value < 0
        genes(gene) = 2 * K - abs(value) + 1;
    else
        genes(gene) = abs(value);
    end
end
end

function assignment = assignmentGenesToMatrix(genes, geneIndex, taskPresent, K, layoutChoice)
[nTasks, nModels] = size(taskPresent);
assignment = zeros(nTasks, nModels);
for task = 1:nTasks
    for m = find(taskPresent(task, :))
        gene = geneIndex(task, m);
        rank = genes(gene);
        if layoutChoice == 'L' || rank <= K
            assignment(task, m) = rank;
        else
            assignment(task, m) = -(2 * K - rank + 1);
        end
    end
end
end

function genes = repairAssignmentGenes(genes, componentIds, componentOrder, componentSuccessors)
nComponents = numel(componentSuccessors);
componentValues = zeros(nComponents, 1);
for gene = 1:numel(genes)
    component = componentIds(gene);
    componentValues(component) = max(componentValues(component), genes(gene));
end
for component = componentOrder
    for successor = componentSuccessors{component}
        componentValues(successor) = max(componentValues(successor), componentValues(component));
    end
end
genes = componentValues(componentIds)';
end

function genes = mutateAssignmentGenes(genes, mutationRate, maxPosition)
selectedGenes = find(rand(size(genes)) < mutationRate);
for gene = selectedGenes
    if rand < 0.25
        genes(gene) = randi(maxPosition);
    else
        step = randi([-8, 8]);
        if step == 0, step = 1; end
        genes(gene) = min(maxPosition, max(1, genes(gene) + step));
    end
end
end

function genes = randomFeasibleAssignmentGenes(nModels, modelSuccessors, ...
    modelIndegree, modelTasks, taskPresent, taskTime, predecessorListsByModel, ...
    K, layoutChoice, sharedAssignmentMask, assignmentGeneIndex, ...
    assignmentGeneTasks, assignmentGeneModels, componentIds, componentOrder, ...
    componentSuccessors)
seedSequences = cell(1, nModels);
for m = 1:nModels
    if ~isempty(modelTasks{m})
        seedSequences{m} = randomTopologicalSequence( ...
            modelSuccessors{m}, modelIndegree{m});
    else
        seedSequences{m} = [];
    end
end
seedAssignment = decodeModelSequences(seedSequences, modelTasks, ...
    taskPresent, taskTime, predecessorListsByModel, K, layoutChoice, ...
    sharedAssignmentMask);
genes = assignmentMatrixToGenes(seedAssignment, assignmentGeneIndex, ...
    assignmentGeneTasks, assignmentGeneModels, K, layoutChoice);
genes = repairAssignmentGenes(genes, componentIds, componentOrder, ...
    componentSuccessors);
end

function sequence = randomTopologicalSequence(successors, indegree)
priority = randperm(numel(indegree));
sequence = priorityTopologicalSort(priority, successors, indegree);
end

function [child1, child2] = precedenceOrderCrossover(parent1, parent2, successors, indegree)
n = numel(parent1);
selected = rand(1, n) < 0.5;
selectedInParent1 = selected(parent1);
selectedInParent2 = selected(parent2);
raw1 = [parent1(selectedInParent1), parent2(~selectedInParent2)];
raw2 = [parent2(selectedInParent2), parent1(~selectedInParent1)];
child1 = priorityTopologicalSort(raw1, successors, indegree);
child2 = priorityTopologicalSort(raw2, successors, indegree);
end

function child = precedenceAwareSwap(parent, successors, indegree)
child = parent;
if numel(child) < 2, return; end
positions = randperm(numel(child), 2);
child(positions) = child(fliplr(positions));
child = priorityTopologicalSort(child, successors, indegree);
end

function sequence = priorityTopologicalSort(prioritySequence, successors, baseIndegree)
% Priority-key Kahn sort: returns a precedence-feasible task sequence.
n = numel(prioritySequence);
priorityRank = zeros(1, n);
priorityRank(prioritySequence) = 1:n;
indegree = baseIndegree(:)';
heap = zeros(1, n);
heapSize = 0;
for node = find(indegree == 0)
    heapSize = heapSize + 1;
    child = heapSize;
    while child > 1
        parent = floor(child / 2);
        if priorityRank(heap(parent)) <= priorityRank(node), break; end
        heap(child) = heap(parent);
        child = parent;
    end
    heap(child) = node;
end
sequence = zeros(1, n);
count = 0;
while heapSize > 0
    node = heap(1);
    last = heap(heapSize);
    heapSize = heapSize - 1;
    if heapSize > 0
        parent = 1;
        while 2 * parent <= heapSize
            child = 2 * parent;
            if child < heapSize && priorityRank(heap(child + 1)) < priorityRank(heap(child))
                child = child + 1;
            end
            if priorityRank(last) <= priorityRank(heap(child)), break; end
            heap(parent) = heap(child);
            parent = child;
        end
        heap(parent) = last;
    end
    count = count + 1;
    sequence(count) = node;
    for successor = successors{node}
        indegree(successor) = indegree(successor) - 1;
        if indegree(successor) == 0
            heapSize = heapSize + 1;
            child = heapSize;
            while child > 1
                parent = floor(child / 2);
                if priorityRank(heap(parent)) <= priorityRank(successor), break; end
                heap(child) = heap(parent);
                child = parent;
            end
            heap(child) = successor;
        end
    end
end
if count ~= n
    error('Model oncelik agi DAG degil; topolojik sira olusturulamadi.');
end
end

function x = decodeModelSequences(sequences, modelTasks, taskPresent, taskTime, ...
    predecessorListsByModel, K, layoutChoice, sharedAssignmentMask)
nTasks = size(taskTime, 1);
nModels = size(taskTime, 2);
x = zeros(nTasks, nModels);
for m = 1:nModels
    tasks = modelTasks{m};
    if isempty(tasks), continue; end
    taskTimes = taskTime(:, m);
    predecessorLists = predecessorListsByModel{m};

    lowerCycle = max(sum(taskTimes(tasks)) / K, max(taskTimes(tasks)));
    upperCycle = sum(taskTimes(tasks));
    bestModelAssignment = zeros(nTasks, 1);
    % Binary search finds a capacity-feasible assignment for this task order.
    % The final feasible upper bound is the decoded model cycle time.
    for searchStep = 1:14
        trialCycle = (lowerCycle + upperCycle) / 2;
        [trialAssignment, feasible] = decodeOneModelAtCycle( ...
            sequences{m}, tasks, taskTimes, predecessorLists, K, layoutChoice, trialCycle);
        if feasible
            upperCycle = trialCycle;
            bestModelAssignment = trialAssignment;
        else
            lowerCycle = trialCycle;
        end
    end
    [bestModelAssignment, feasible] = decodeOneModelAtCycle( ...
        sequences{m}, tasks, taskTimes, predecessorLists, K, layoutChoice, upperCycle);
    if ~feasible
        error('Model %d icin kapasiteyi asmayan atama olusturulamadi.', m);
    end
    x(:, m) = bestModelAssignment;
end
x = synchronizeCommonTaskPositions(x, taskPresent, predecessorListsByModel, ...
    K, layoutChoice, sharedAssignmentMask);
end

function x = synchronizeCommonTaskPositions(x, taskPresent, predecessorListsByModel, ...
    K, layoutChoice, sharedAssignmentMask)
nTasks = size(x, 1);
nModels = size(x, 2);
rankAssignment = x;
if layoutChoice == 'U'
    exitTasks = x < 0;
    rankAssignment(exitTasks) = 2 * K - abs(x(exitTasks)) + 1;
end

% Ayni operasyon birden fazla modelde varsa tek fiziksel konum kullanir.
for task = 1:nTasks
    presentModels = find(taskPresent(task, :));
    if sharedAssignmentMask(task)
        commonRank = max(rankAssignment(task, presentModels));
        rankAssignment(task, presentModels) = commonRank;
    end
end

% Model bazli oncelikleri, ortak gorev konumlarini bozmadan ileri dogru onar.
for pass = 1:(nTasks + 1)
    changed = false;
    for m = 1:nModels
        for successor = 1:nTasks
            predecessors = predecessorListsByModel{m}{successor};
            for predecessor = predecessors
                if rankAssignment(predecessor, m) > rankAssignment(successor, m)
                    requiredRank = rankAssignment(predecessor, m);
                    if sharedAssignmentMask(successor)
                        presentModels = find(taskPresent(successor, :));
                        rankAssignment(successor, presentModels) = max( ...
                            rankAssignment(successor, presentModels), requiredRank);
                    else
                        rankAssignment(successor, m) = max( ...
                            rankAssignment(successor, m), requiredRank);
                    end
                    changed = true;
                end
            end
        end
    end
    if ~changed, break; end
end

% Son kontrol: her modelin tum oncelik kenarlari saglanmis olmali.
for m = 1:nModels
    for successor = 1:nTasks
        predecessors = predecessorListsByModel{m}{successor};
        if any(rankAssignment(predecessors, m) > rankAssignment(successor, m))
            error('Ortak gorev konumlariyla model %d oncelikleri birlikte saglanamadi.', m);
        end
    end
end

if layoutChoice == 'L'
    x = rankAssignment;
else
    x = zeros(nTasks, nModels);
    for m = 1:nModels
        for task = find(taskPresent(:, m))'
            rank = rankAssignment(task, m);
            if rank <= K
                x(task, m) = rank;
            else
                x(task, m) = -(2 * K - rank + 1);
            end
        end
    end
end
end

function [assignment, feasible] = decodeOneModelAtCycle(sequence, tasks, taskTimes, ...
    predecessorLists, K, layoutChoice, cycleCap)
nTasks = numel(taskTimes);
assignment = zeros(nTasks, 1);
loads = zeros(K, 1);
feasible = true;
rankToStation = [1:K, K:-1:1];
for localTask = sequence
    task = tasks(localTask);
    predecessors = predecessorLists{task};
    if layoutChoice == 'L'
        firstPosition = 1;
        if ~isempty(predecessors)
            firstPosition = max(assignment(predecessors));
        end
        chosenStation = 0;
        for station = firstPosition:K
            if loads(station) + taskTimes(task) <= cycleCap + 1e-9
                chosenStation = station;
                break;
            end
        end
        if chosenStation == 0
            feasible = false;
            return;
        end
        assignment(task) = chosenStation;
        loads(chosenStation) = loads(chosenStation) + taskTimes(task);
    else
        firstRank = 1;
        if ~isempty(predecessors)
            predecessorGenes = assignment(predecessors);
            predecessorStations = abs(predecessorGenes);
            predecessorRanks = predecessorStations;
            predecessorExit = predecessorGenes < 0;
            predecessorRanks(predecessorExit) = ...
                2 * K - predecessorStations(predecessorExit) + 1;
            firstRank = max(predecessorRanks);
        end
        chosenRank = 0;
        for rank = firstRank:(2 * K)
            station = rankToStation(rank);
            if loads(station) + taskTimes(task) <= cycleCap + 1e-9
                chosenRank = rank;
                break;
            end
        end
        if chosenRank == 0
            feasible = false;
            return;
        end
        station = rankToStation(chosenRank);
        if chosenRank <= K
            assignment(task) = station;
        else
            assignment(task) = -station;
        end
        loads(station) = loads(station) + taskTimes(task);
    end
end
end


function [foods, objValues, bestGenes, bestObjective, history, completedCycles] = runDiscreteABC( ...
    foods, objValues, maxCycles, stagnationLimit, limit, maxPosition, componentIds, ...
    componentOrder, componentSuccessors, geneIndex, taskPresent, K, layoutChoice, ...
    taskTime, predByModel, activeModels, cycleLimit, showEachIteration, phaseLabel)
% ABC'nin employed/onlooker/scout adimlari atama-rank genleri icin ayriklastirildi.
% Her food source, her gorev-geni icin istasyon sirasi/ranki tutar.
foodCount = size(foods, 1);
trial = zeros(foodCount, 1);
[bestObjective, bestIndex] = min(objValues);
bestGenes = foods(bestIndex, :);
history = zeros(maxCycles + 1, 1);
history(1) = bestObjective;
completedCycles = 0;
stagnationCount = 0;
nGenes = size(foods, 2);
diversificationWindow = 250; % Global plato icin ek scout yenileme araligi.

for cycle = 1:maxCycles
    previousBest = bestObjective;
    % Employed bee: her kaynak icin baska bir kaynak ve bir rank geni sec.
    for i = 1:foodCount
        candidate = abcDiscreteNeighbor(foods(i,:), foods, i, maxPosition);
        candidate = repairAssignmentGenes(candidate, componentIds, ...
            componentOrder, componentSuccessors);
        candidateAssignment = assignmentGenesToMatrix(candidate, geneIndex, ...
            taskPresent, K, layoutChoice);
        candidateObjective = evaluateMixedAssignment(candidateAssignment, ...
            taskTime, K, predByModel, activeModels, layoutChoice, cycleLimit);
        if candidateObjective < objValues(i)
            foods(i,:) = candidate;
            objValues(i) = candidateObjective;
            trial(i) = 0;
        else
            trial(i) = trial(i) + 1;
        end
    end

    % Onlooker bee: dusuk amac degerli besin kaynaklari daha olasilikli secilir.
    shifted = objValues - min(objValues);
    desirability = 1 ./ (1 + shifted);
    probabilities = desirability ./ sum(desirability);
    cumulative = cumsum(probabilities);
    for onlooker = 1:foodCount
        selected = find(rand <= cumulative, 1, 'first');
        if isempty(selected), selected = foodCount; end
        candidate = abcDiscreteNeighbor(foods(selected,:), foods, selected, maxPosition);
        candidate = repairAssignmentGenes(candidate, componentIds, ...
            componentOrder, componentSuccessors);
        candidateAssignment = assignmentGenesToMatrix(candidate, geneIndex, ...
            taskPresent, K, layoutChoice);
        candidateObjective = evaluateMixedAssignment(candidateAssignment, ...
            taskTime, K, predByModel, activeModels, layoutChoice, cycleLimit);
        if candidateObjective < objValues(selected)
            foods(selected,:) = candidate;
            objValues(selected) = candidateObjective;
            trial(selected) = 0;
        else
            trial(selected) = trial(selected) + 1;
        end
    end

    % Scout bee: uzun suredir iyilesmeyen bir kaynak rastgele yeniden kurulur.
    [maxTrial, scoutIndex] = max(trial);
    if maxTrial > limit
        candidate = randi(maxPosition, 1, nGenes);
        candidate = repairAssignmentGenes(candidate, componentIds, ...
            componentOrder, componentSuccessors);
        candidateAssignment = assignmentGenesToMatrix(candidate, geneIndex, ...
            taskPresent, K, layoutChoice);
        foods(scoutIndex,:) = candidate;
        objValues(scoutIndex) = evaluateMixedAssignment(candidateAssignment, ...
            taskTime, K, predByModel, activeModels, layoutChoice, cycleLimit);
        trial(scoutIndex) = 0;
    end

    % Global best korunur; scout yenilemesi en iyi cozumun kaybolmasina yol acmaz.
    [cycleBest, cycleBestIndex] = min(objValues);
    if cycleBest < bestObjective
        bestObjective = cycleBest;
        bestGenes = foods(cycleBestIndex,:);
    else
        [~, worstIndex] = max(objValues);
        foods(worstIndex,:) = bestGenes;
        objValues(worstIndex) = bestObjective;
        trial(worstIndex) = 0;
    end
    if bestObjective < previousBest - 1e-12 * max(1, abs(previousBest))
        stagnationCount = 0;
    else
        stagnationCount = stagnationCount + 1;
    end

    % ABC'nin normal scout adimina ek olarak, global en iyi cozum 250 cevrim
    % degismediyse en kotu kaynaklar yeni kaynaklarla yenilenir. Elit korunur.
    if stagnationCount >= diversificationWindow && stagnationCount < stagnationLimit
        [~, globalBestIndex] = min(objValues);
        otherIndices = setdiff(1:foodCount, globalBestIndex);
        [~, worstOrder] = sort(objValues(otherIndices), 'descend');
        replaceCount = min(numel(otherIndices), max(1, floor(0.10 * (foodCount - 1))));
        replaceIndices = otherIndices(worstOrder(1:replaceCount));
        randomCount = ceil(replaceCount / 2);
        for r = 1:replaceCount
            if r <= randomCount
                candidate = randi(maxPosition, 1, nGenes);
            else
                candidate = mutateAssignmentGenes(bestGenes, 0.10, maxPosition);
            end
            candidate = repairAssignmentGenes(candidate, componentIds, ...
                componentOrder, componentSuccessors);
            candidateAssignment = assignmentGenesToMatrix(candidate, geneIndex, ...
                taskPresent, K, layoutChoice);
            foods(replaceIndices(r), :) = candidate;
            objValues(replaceIndices(r)) = evaluateMixedAssignment( ...
                candidateAssignment, taskTime, K, predByModel, activeModels, ...
                layoutChoice, cycleLimit);
            trial(replaceIndices(r)) = 0;
        end
        [restartBest, restartIndex] = min(objValues);
        if restartBest < bestObjective
            bestObjective = restartBest;
            bestGenes = foods(restartIndex, :);
            fprintf('ABC scout cesitlendirmesi iyilestirme buldu: %.2f.\n', ...
                bestObjective);
        else
            fprintf('ABC scout cesitlendirmesi uygulandi; elit cozum korundu: %.2f.\n', ...
                bestObjective);
        end
        stagnationCount = 0;
    end
    completedCycles = cycle;
    history(cycle + 1) = bestObjective;

    if showEachIteration
        assignment = assignmentGenesToMatrix(bestGenes, geneIndex, ...
            taskPresent, K, layoutChoice);
        [~, cycleTime, ~, usedStations] = evaluateMixedAssignment(assignment, ...
            taskTime, K, predByModel, activeModels, layoutChoice, cycleLimit);
        fprintf('ABC %s %d/%d | Cevrim: %.2f sn | Dolu istasyon: %d | Amac N x C: %.2f\n', ...
            phaseLabel, cycle, maxCycles, cycleTime, usedStations, ...
            usedStations * cycleTime);
    elseif mod(cycle, max(1, ceil(maxCycles / 20))) == 0 || cycle == maxCycles
        fprintf('ABC %s ilerleme: %d/%d (%.0f%%) | En iyi uygunluk: %.2f\n', ...
            phaseLabel, cycle, maxCycles, 100 * cycle / maxCycles, bestObjective);
    end
    if stagnationCount >= stagnationLimit
        fprintf('ABC %s erken durdu: en iyi uygunluk %d iterasyondur iyilesmedi.\n', ...
            phaseLabel, stagnationLimit);
        break;
    end
end
history = history(1:completedCycles + 1);
end

function candidate = abcDiscreteNeighbor(source, foods, sourceIndex, maxPosition)
% Surekli ABC fark denklemi, tam sayili istasyon-rank alani icin uyarlanir.
foodCount = size(foods, 1);
neighborIndex = randi(foodCount);
while neighborIndex == sourceIndex
    neighborIndex = randi(foodCount);
end
changedGene = randi(numel(source));
phi = 2 * rand - 1;
rankDifference = source(changedGene) - foods(neighborIndex, changedGene);
step = round(phi * rankDifference);
if step == 0
    step = 2 * randi([0, 1]) - 1;
end
candidate = source;
candidate(changedGene) = min(maxPosition, max(1, source(changedGene) + step));
end

function parent = tournamentSelect(population, fitness, tournamentSize)
candidates = randi(size(population, 1), 1, tournamentSize);
[~, localBest] = min(fitness(candidates));
parent = population(candidates(localBest), :);
end

function order = topologicalOrder(pred, n, nodeCodes, modelLabel)
if nargin < 3 || isempty(nodeCodes)
    nodeCodes = string(1:n);
end
if nargin < 4
    modelLabel = "";
end
indegree = zeros(1, n);
successors = cell(1, n);
for e = 1:size(pred, 1)
    u = pred(e, 1); v = pred(e, 2);
    successors{u}(end + 1) = v; %#ok<AGROW>
    indegree(v) = indegree(v) + 1;
end
queue = find(indegree == 0);
order = zeros(1, n);
count = 0;
while ~isempty(queue)
    u = queue(1);
    queue(1) = [];
    count = count + 1;
    order(count) = u;
    for v = successors{u}
        indegree(v) = indegree(v) - 1;
        if indegree(v) == 0, queue(end + 1) = v; end %#ok<AGROW>
    end
end
if count ~= n
    remainingCodes = string(nodeCodes(indegree > 0));
    error('Model %s oncelik aginda cevrim/uyusmazlik bulundu. Kalan gorev kodlari: %s', ...
        char(modelLabel), char(strjoin(remainingCodes, ', ')));
end
end

function lowerBound = stationLowerBound(taskTime, pred, cycleTime)
active = taskTime > 0;
if ~any(active)
    lowerBound = 0;
    return;
end
n = numel(taskTime);
order = topologicalOrder(pred, n);
longestPath = zeros(1, n);
for task = order
    predecessors = pred(pred(:, 2) == task, 1);
    if isempty(predecessors)
        longestPath(task) = taskTime(task);
    else
        longestPath(task) = taskTime(task) + max(longestPath(predecessors));
    end
end
workloadBound = ceil(sum(taskTime) / cycleTime);
pathBound = ceil(max(longestPath) / cycleTime);
lowerBound = max([1, workloadBound, pathBound]);
end

function realCodes = expandVirtualPredecessors(code, predecessorColumn, allCode, dummyNode)
% Sanal baslangic ve sifir sureli gecis dugumlerini oncul zincirinden kaldirir.
% Dugumun gercek oncul operasyonlarini recursively dondurur.
realCodes = expandRecursive(strtrim(string(code)), predecessorColumn, ...
    allCode, dummyNode, strings(0, 1));
realCodes = unique(realCodes, 'stable');
end

function codes = expandRecursive(code, predecessorColumn, allCode, dummyNode, visited)
if strlength(code) == 0 || code == "—" || code == "-"
    codes = strings(0, 1);
    return;
end

dummyIndex = find(dummyNode & allCode == code, 1, 'first');
if isempty(dummyIndex)
    codes = code;
    return;
end
if any(visited == code)
    error('Sanal/gecis dugumlerinde dongu bulundu: %s', char(code));
end

predText = strtrim(string(predecessorColumn(dummyIndex)));
if strlength(predText) == 0 || predText == "—" || predText == "-"
    codes = strings(0, 1);
    return;
end

predList = strtrim(split(predText, ','));
codes = strings(0, 1);
nextVisited = [visited; code];
for i = 1:numel(predList)
    expanded = expandRecursive(predList(i), predecessorColumn, allCode, ...
        dummyNode, nextVisited);
    codes = [codes; expanded(:)]; %#ok<AGROW>
end
end
