function MAKALE_KOD_5_Guncel
% Deney plani: Endustri_5_0_Deney_Girdileri.pdf'deki 12 deney.
% Run'a basildiktan sonra baska girdi istemeden tum kosullar sirayla calisir.
clc; close all;
methods={'GA','ABC'}; layouts={'L','U'}; cycleLimits=[300 400 500];
plan=struct('id',{},'method',{},'layout',{},'cycleLimit',{},'seed',{}, ...
    'maxIter',{},'showEach',{},'maxHumans',{},'maxCobots',{},'population',{}, ...
    'crossover',{},'mutation',{},'abcTrial',{},'stage1Budget',{},'stage2Budget',{});
k=0;
for mi=1:numel(methods)
    for li=1:numel(layouts)
        for ci=1:numel(cycleLimits)
            k=k+1;
            plan(k).id=sprintf('Deney_%02d_%s_%s_C%d',k,methods{mi},layouts{li},cycleLimits(ci));
            plan(k).method=methods{mi}; plan(k).layout=layouts{li};
            plan(k).cycleLimit=cycleLimits(ci); plan(k).seed=42;
            plan(k).maxIter=10000; plan(k).showEach=false;
            plan(k).maxHumans=2; plan(k).maxCobots=2; plan(k).population=30;
            plan(k).crossover=0.80; plan(k).mutation=0.20; plan(k).abcTrial=50;
            plan(k).stage1Budget=5000; plan(k).stage2Budget=5000;
        end
    end
end
fprintf('PDF deney plani: %d deney otomatik calistirilacak.\n',numel(plan));
fprintf('Her deney: en fazla 10000 iterasyon/asama; erken durus uygulanabilir. Toplam butce hedefi 120000 degerlendirmedir.\n');
allSummaries=cell(numel(plan),1); status=strings(numel(plan),1); messages=strings(numel(plan),1);
[outputDir,inputFile]=resolveInputFile('makale_5','MAKALE_5_0_Girdi_C_Guncel_20261206.xlsx');
for k=1:numel(plan)
    fprintf('\n========== %s | %s | %s | C=%d sn ==========\n', ...
        plan(k).id,plan(k).method,plan(k).layout,plan(k).cycleLimit);
    try
        [allSummaries{k},outputDir]=runOneExperiment(plan(k),inputFile,outputDir);
        status(k)="Tamamlandi"; messages(k)="";
    catch ME
        status(k)="Basarisiz"; messages(k)=string(ME.message);
        fprintf(2,'Bu deney hata verdi; kalan deneylere devam ediliyor. %s\n',ME.message);
    end
end
if isempty(outputDir)
    error('Deneyler icin cikti klasoru belirlenemedi. Girdi Excel dosyasini kontrol edin.');
end
ok=~cellfun(@isempty,allSummaries);
if any(ok)
    masterSummary=vertcat(allSummaries{ok});
else
    masterSummary=table();
end
statusTable=table(string({plan.id})',string({plan.method})',string({plan.layout})', ...
    [plan.cycleLimit]',status,messages,'VariableNames', ...
    {'ExperimentID','Method','Layout','CycleUpperBound_s','Status','Message'});
planTable=table(string({plan.id})',string({plan.method})',string({plan.layout})', ...
    [plan.cycleLimit]',[plan.seed]',[plan.maxIter]',[plan.showEach]', ...
    [plan.maxHumans]',[plan.maxCobots]',[plan.population]',[plan.crossover]', ...
    [plan.mutation]',[plan.abcTrial]',[plan.stage1Budget]',[plan.stage2Budget]', ...
    'VariableNames',{'ExperimentID','Method','Layout','CycleUpperBound_s','Seed', ...
    'MaxIterationsPerStage','ShowEveryIteration','MaxHumansPerStation', ...
    'MaxCobotsPerStation','PopulationSize','CrossoverRate','MutationRate', ...
    'ABCTrialLimit','Stage1EvaluationBudget','Stage2EvaluationBudget'});
masterFile=fullfile(outputDir,sprintf('Endustri_5_0_12_Deney_Ozeti_%s.xlsx',datestr(now,'yyyymmdd_HHMMSS')));
if ~isempty(masterSummary), writetable(masterSummary,masterFile,'Sheet','DeneyOzetleri'); end
writetable(statusTable,masterFile,'Sheet','DeneyDurumu');
writetable(planTable,masterFile,'Sheet','DeneyPlani');
fprintf('\n12 deneylik otomatik plan tamamlandi. Ozet: %s\n',masterFile);
end

function [summary,dataDir]=runOneExperiment(cfg,inputFile,dataDir)
% MAKALE_KOD_5_Guncel - Endustri 5.0 HRC montaj hatti dengeleme
% Nourmohammadi vd. (2022) ALBP-HRC modelindeki kaynak uygunlugu, ortak HRC
% gorevleri, paralel is ve istasyon basina coklu operator ozelliklerinden
% uyarlanmistir. Bu kod makalenin birebir tekrar uygulamasi degildir: makalenin
% onerilen cozucusu adaptif Simulated Annealing'dir; burada GA veya ABC secilir.
% Iki asamali amac: once hat etkinligini maksimize etmek; sonra bu etkinligi
% ve cevrim sinirini koruyarak fiziksel istasyon sayisini azaltmak.

runTimer=tic;
global FITNESS_EVALUATIONS FITNESS_EVALUATION_BUDGET FITNESS_OBJECTIVE_PHASE STAGE1_ACTIVITY_UNITS STAGE1_STATION_LIMIT
FITNESS_EVALUATIONS=0; FITNESS_EVALUATION_BUDGET=Inf;
FITNESS_OBJECTIVE_PHASE=1; STAGE1_ACTIVITY_UNITS=0; STAGE1_STATION_LIMIT=Inf;
modelNames={'A','B','C'}; nModels=numel(modelNames);
longTable=readtable(inputFile,'Sheet','Operasyonlar','VariableNamingRule','preserve');
longRequired={'Model','Code','TaskName','Group','HumanTime_s','CobotTime_s', ...
    'HRCtime_s','Predecessors','ModelScope','IsZeroTransition'};
[longTable,missingLong]=canonicalizeHeaders(longTable,longRequired);
if ~isempty(missingLong)
    error('MAKALE_5_0_Girdi_C_Guncel_20261206.xlsx / Operasyonlar eksik sutunlar: %s',strjoin(missingLong,', '));
end
T=convertLongOperations(longTable,modelNames);
J=readtable(inputFile,'Sheet','HRC_EsGorevleri','VariableNamingRule','preserve');
requiredHrcVars={'Model','TaskCode','PairID','HumanSubtaskCode','CobotSubtaskCode', ...
    'HumanSubtaskTime_s','CobotSubtaskTime_s'};
[J,missingHrc]=canonicalizeHeaders(J,requiredHrcVars);
if ~isempty(missingHrc)
    error('MAKALE_5_0_Girdi_C_Guncel_20261206.xlsx / HRC_EsGorevleri eksik sutunlar: %s',strjoin(missingHrc,', '));
end
requiredVars={'Code','TaskName','Group','ModelScope','TimeHumanA_s','TimeCobotA_s', ...
    'TimeHRC_A_s','TimeHumanB_s','TimeCobotB_s','TimeHRC_B_s', ...
    'TimeHumanC_s','TimeCobotC_s','TimeHRC_C_s','PredA','PredB','PredC','IsVirtual'};
missingVars=setdiff(requiredVars,T.Properties.VariableNames,'stable');
if ~isempty(missingVars)
    error('Operasyonlar sayfasinda eksik sutun(lar): %s. Secilen guncel dosya: %s', ...
        strjoin(missingVars,', '),inputFile);
end

 nTasks=height(T);
taskCode=strtrim(string(T.Code)); taskName=string(T.TaskName); taskGroup=string(T.Group);
global TASK_CODE TASK_ZERO_TRANSITION
TASK_CODE=taskCode;
modelScope=upper(erase(strtrim(string(T.ModelScope))," "));
if any(ismissing(taskCode)|strlength(taskCode)==0)||numel(unique(taskCode))~=nTasks
    error('Code sutununda bos veya tekrar eden deger var.');
end
isVirtual=parseLogicalColumn(T.IsVirtual);
taskPresent=false(nTasks,nModels);
for i=1:nTasks
    pieces=split(modelScope(i),'/');
    for m=1:nModels, taskPresent(i,m)=any(pieces==modelNames{m}); end
end

timeColumns={{'TimeHumanA_s','TimeCobotA_s','TimeHRC_A_s'}, ...
    {'TimeHumanB_s','TimeCobotB_s','TimeHRC_B_s'}, ...
    {'TimeHumanC_s','TimeCobotC_s','TimeHRC_C_s'}};
timeData=NaN(nTasks,nModels,3);
for m=1:nModels
    for r=1:3
        timeData(:,m,r)=readNumericColumn(T,timeColumns{m}{r});
        if any(timeData(:,m,r)<0 & isfinite(timeData(:,m,r)))
            error('%s sutununda negatif sure var.',timeColumns{m}{r});
        end
    end
end
zeroColumns={'IsZeroTransitionA','IsZeroTransitionB','IsZeroTransitionC'};
isZeroTransitionByModel=false(nTasks,nModels);
for m=1:nModels
    if ismember(zeroColumns{m},T.Properties.VariableNames)
        isZeroTransitionByModel(:,m)=parseLogicalColumn(T.(zeroColumns{m}));
    else
        isZeroTransitionByModel(:,m)=parseLogicalColumn(T.IsZeroTransition);
    end
    for t=find(isZeroTransitionByModel(:,m))'
        if taskPresent(t,m)&&~isVirtual(t)
            rowTimes=reshape(timeData(t,m,:),1,3);
            if ~any(isfinite(rowTimes)&rowTimes>0)
                timeData(t,m,1)=0; timeData(t,m,2)=0; timeData(t,m,3)=NaN;
            end
        end
    end
end
TASK_ZERO_TRANSITION=isZeroTransitionByModel;

predColumnNames={'PredA','PredB','PredC'};
predByModel=cell(nTasks,nModels);
codeIndex=containers.Map('KeyType','char','ValueType','double');
for i=1:nTasks, codeIndex(char(taskCode(i)))=i; end
global HRC_HUMAN_TIME HRC_COBOT_TIME HRC_PAIR_ID HRC_HUMAN_CODE HRC_COBOT_CODE
HRC_HUMAN_TIME=NaN(nTasks,nModels); HRC_COBOT_TIME=NaN(nTasks,nModels);
HRC_PAIR_ID=strings(nTasks,nModels); HRC_HUMAN_CODE=strings(nTasks,nModels); HRC_COBOT_CODE=strings(nTasks,nModels);
seenPair=false(nTasks,nModels);
pairHuman=readNumericColumn(J,'HumanSubtaskTime_s');
pairCobot=readNumericColumn(J,'CobotSubtaskTime_s');
for q=1:height(J)
    m=find(strcmpi(strtrim(string(J.Model(q))),modelNames),1);
    if isempty(m), error('HRC_EsGorevleri satir %d icin tanimsiz model.',q+1); end
    key=char(strtrim(string(J.TaskCode(q))));
    if ~isKey(codeIndex,key), error('HRC gorevi %s, Operasyonlar sayfasinda bulunamadi.',key); end
    t=codeIndex(key);
    if ~taskPresent(t,m)||isVirtual(t), error('HRC gorevi %s, %s modelinde aktif degil.',key,modelNames{m}); end
    if seenPair(t,m), error('%s/%s icin birden fazla HRC es-gorev kaydi var.',modelNames{m},key); end
    if ~isfinite(pairHuman(q))||pairHuman(q)<=0||~isfinite(pairCobot(q))||pairCobot(q)<=0
        error('%s/%s HRC alt-gorev sureleri pozitif olmali.',modelNames{m},key);
    end
    HRC_HUMAN_TIME(t,m)=pairHuman(q); HRC_COBOT_TIME(t,m)=pairCobot(q);
    HRC_PAIR_ID(t,m)=strtrim(string(J.PairID(q)));
    HRC_HUMAN_CODE(t,m)=strtrim(string(J.HumanSubtaskCode(q)));
    HRC_COBOT_CODE(t,m)=strtrim(string(J.CobotSubtaskCode(q)));
    seenPair(t,m)=true;
end
hrcCandidates=isfinite(timeData(:,:,3))&timeData(:,:,3)>0&taskPresent&~isVirtual;
if any(hrcCandidates(:)~=seenPair(:))
    [missingTask,missingModel]=find(hrcCandidates&~seenPair,1);
    if ~isempty(missingTask)
        error('%s/%s icin HRC suresi var ancak es-gorev verisi bulunamadi.', ...
            char(taskCode(missingTask)),modelNames{missingModel});
    end
    [extraTask,extraModel]=find(seenPair&~hrcCandidates,1);
    error('%s/%s icin HRC es-gorev var ancak Operasyonlar sayfasinda HRC secenegi yok.', ...
        char(taskCode(extraTask)),modelNames{extraModel});
end
hrcMakespan=NaN(nTasks,nModels);
hrcMakespan(seenPair)=max(HRC_HUMAN_TIME(seenPair),HRC_COBOT_TIME(seenPair));
currentHrc=timeData(:,:,3);
if any(hrcCandidates(:) & abs(hrcMakespan(:)-currentHrc(:))>0.02)
    % HRC suresi, iki es-alt-gorevin ayni anda baslayip tamamlanma suresine esit olmali.
    [badTask,badModel]=find(hrcCandidates & abs(hrcMakespan-currentHrc)>0.02,1);
    error('%s/%s HRC suresi ile es-gorev makespan degeri uyusmuyor.', ...
        char(taskCode(badTask)),modelNames{badModel});
end
timeData(:,:,3)=hrcMakespan;
fprintf('HRC es-gorevleri yuklendi: %d model-gorev cifti | kaynak: %s\n',sum(seenPair(:)),inputFile);
for m=1:nModels
    rawPred=strtrim(string(T.(predColumnNames{m})));
    for i=1:nTasks
        predByModel{i,m}=zeros(1,0);
        if ~taskPresent(i,m), continue; end
        txt=rawPred(i);
        if ismissing(txt)||strlength(txt)==0||txt=="—"||txt=="-", continue; end
        % Excel oncul hucrelerinde birden fazla ayirici kullanilabilir:
        % virgul, noktalivirgul veya dikey cizgi (or. G7|G8).
        codes=strtrim(string(regexp(char(txt),'[,;|]','split'))); ids=[];
        for q=1:numel(codes)
            key=char(codes(q));
            if isempty(key)||strcmp(key,'—')||strcmp(key,'-'), continue; end
            if ~isKey(codeIndex,key)
                error('%s gorevinin %s onculu Excel tablosunda yok.',char(taskCode(i)),key);
            end
            p=codeIndex(key);
            if ~taskPresent(p,m)
                if isVirtual(p), continue; end
                error('%s gorevi %s modelinde bulunmayan %s onculune bagli.', ...
                    char(taskCode(i)),modelNames{m},key);
            end
            ids(end+1)=p; %#ok<AGROW>
        end
        predByModel{i,m}=unique(ids);
    end
end
predByModel=collapseVirtualPrecedence(taskPresent,isVirtual,predByModel);

seedPromptTimer=tic;
seedInput=cfg.seed;
seedWaitSeconds=toc(seedPromptTimer);
runSeed=seedInput;
rng(runSeed,'twister');
topoOrder=cell(1,nModels); activeModels=any(taskPresent&~isVirtual,1);
fastestTaskTime=NaN(nTasks,nModels);
for m=1:nModels
    active=find(taskPresent(:,m)&~isVirtual);
    for i=active'
        rowTimes=reshape(timeData(i,m,:),1,3);
        allowed=find(isfinite(rowTimes)&rowTimes>0);
        if isempty(allowed) && isZeroTransitionByModel(i,m)
            fastestTaskTime(i,m)=0;
        elseif isempty(allowed)
            error('%s/%s icin yapilabilir kaynak yok.',char(taskCode(i)),modelNames{m});
        else
            fastestTaskTime(i,m)=min(timeData(i,m,allowed));
        end
    end
    topoOrder{m}=topologicalOrder(active,predByModel(:,m),taskCode,modelNames{m});
    fprintf('Oncelik agi kontrol edildi: Model %s | %d operasyon.\n',modelNames{m},numel(active));
end
% Toplam saatten yalnizca ilk tohum istemindeki kullanici beklemesini cikar.
preprocessSeconds=max(0,toc(runTimer)-seedWaitSeconds);
minPossibleCycle=max(fastestTaskTime(:),[],'omitnan');
operationCountByModel=sum(taskPresent&~isVirtual,1);
K=max(1,max(operationCountByModel(activeModels)));
layout=cfg.layout;
layoutName='Lineer'; if layout=='U', layoutName='U tipi'; end
methodChoice='1'; if strcmp(cfg.method,'ABC'), methodChoice='2'; end
algorithmName=cfg.method;
objectiveStage=2;
objectiveLabel='1. asama: cevrim siniri altinda ortalama hat etkinligi maksimum';
objectiveLabel2='2. asama: cevrim sinirinda etkinlik artisi, istasyon sayisi ikincil';
objectiveLabel1=objectiveLabel;
cycleLimit=cfg.cycleLimit;
if cycleLimit+1e-8<minPossibleCycle
    error('Girilen cevrim %.2f sn; tek gorev alt siniri %.2f sn. Bu cevrimde uygun cozum olamaz.', ...
        cycleLimit,minPossibleCycle);
end
stationCap=K; cycleLimitReport=cycleLimit;
MaxIter=cfg.maxIter;
showEach=cfg.showEach;
global MAX_HUMANS_PER_STATION MAX_COBOTS_PER_STATION
MAX_HUMANS_PER_STATION=cfg.maxHumans;
MAX_COBOTS_PER_STATION=cfg.maxCobots;
autoSource=true;
% Parametreler deney girdileri PDF'sindeki sabit degerlerdir.
psize=cfg.population;
CR=cfg.crossover;
MR=cfg.mutation;
ABCTrialLimit=cfg.abcTrial;
stage1EvaluationBudget=cfg.stage1Budget;
stage2EvaluationBudget=cfg.stage2Budget;
FITNESS_EVALUATION_BUDGET=stage1EvaluationBudget;
stagnationLimit=min(MaxIter,max(250,min(500,ceil(0.10*MaxIter))));
maxPosition=K; if layout=='U', maxPosition=2*K; end
fprintf('%s | istasyon siniri: %d | cevrim siniri: ',objectiveLabel,stationCap);
if isfinite(cycleLimit), fprintf('%.2f sn\n',cycleLimit); else, fprintf('optimizasyonla bulunacak\n'); end
fprintf('HRC gorevinde insan ve cobot ayni isi birlikte yapar; ayri insan/cobot gorevleri istasyonda paralel yurutulebilir.\n');
fprintf('Istasyon basina ust kaynak kapasitesi: %d insan, %d cobot.\n',MAX_HUMANS_PER_STATION,MAX_COBOTS_PER_STATION);
fprintf('Not: Makalenin modeli uyarlaniyor; GA/ABC secimi makaledeki adaptif SA algoritmasiyla ayni degildir.\n');
fprintf('Tohum: %d\n',runSeed);
fprintf('Parametreler: populasyon=%d | CR=%.3f | MR=%.3f | ABC trial=%d | max uygunluk degerlendirmesi=%d\n', ...
    psize,CR,MR,ABCTrialLimit,FITNESS_EVALUATION_BUDGET);

solveTimer=tic;
geneIndex=zeros(nTasks,nModels); geneTask=[]; geneModel=[];
for m=1:nModels
    for t=1:nTasks
        if taskPresent(t,m)&&~isVirtual(t)
            geneIndex(t,m)=numel(geneTask)+1;
            geneTask(end+1)=t; geneModel(end+1)=m; %#ok<AGROW>
        end
    end
end
nGenes=numel(geneTask);
if nGenes==0, error('Atama yapilacak gorev bulunamadi.'); end

initializationTimer=tic;
popPosition=zeros(psize,nGenes); popResource=zeros(psize,nGenes);
popFitness=inf(psize,1); initialSeeds=zeros(psize,5);
seedInserted=false;
if objectiveStage==2
    % Seed stage 2 with a topological priority key derived from a guaranteed
    % one-task-per-station feasible assignment. The GA/ABC then improves it.
    [feasibleSeedPriority,feasibleSeedPreference]=buildSerialFeasibleSeed( ...
        nGenes,geneIndex,geneTask,geneModel,topoOrder,timeData,isZeroTransitionByModel,K);
    [feasibleSeedDecoded,feasibleSeedResource,feasibleSeedOrder]=repairSolution( ...
        feasibleSeedPriority,feasibleSeedPreference,geneIndex,geneTask,geneModel, ...
        taskPresent,isVirtual,topoOrder,predByModel,timeData,maxPosition,K, ...
        layout,stationCap,autoSource,cycleLimit);
    [feasibleSeedFitness,feasibleSeedMetrics]=evaluateSolution( ...
        feasibleSeedDecoded,feasibleSeedResource,geneIndex,geneTask,geneModel, ...
        taskPresent,isVirtual,topoOrder,predByModel,timeData,K,layout, ...
        objectiveStage,cycleLimit,feasibleSeedOrder);
    if feasibleSeedMetrics.violations==0 && feasibleSeedMetrics.cycle<=cycleLimit+1e-8
        popPosition(1,:)=feasibleSeedPriority;
        popResource(1,:)=feasibleSeedPreference;
        popFitness(1)=feasibleSeedFitness;
        initialSeeds(1,:)=[feasibleSeedMetrics.cycle,feasibleSeedMetrics.operators, ...
            feasibleSeedMetrics.stations,feasibleSeedFitness,1];
        seedInserted=true;
        fprintf('Uygun baslangic bireyi eklendi: cevrim %.2f sn | istasyon %d | kaynak %d\n', ...
            feasibleSeedMetrics.cycle,feasibleSeedMetrics.stations,feasibleSeedMetrics.operators);
    else
        fprintf(2,'Uyari: topolojik uygun baslangic bireyi decoder tarafindan dogrulanamadi.\n');
    end
end
for p=1:psize
    if seedInserted && p==1
        if mod(p,5)==0||p==psize, fprintf('Baslangic populasyonu: %d/%d\n',p,psize); end
        continue;
    end
    [priorityKey,resPref]=randomSolution(nTasks,nModels,nGenes,geneIndex,geneTask,geneModel, ...
        taskPresent,isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit);
    [decodedPosition,decodedResource,decodedOrder]=repairSolution(priorityKey,resPref,geneIndex,geneTask, ...
        geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit);
    popPosition(p,:)=priorityKey; popResource(p,:)=resPref;
    [popFitness(p),m0]=evaluateSolution(decodedPosition,decodedResource,geneIndex,geneTask, ...
        geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,K,layout,objectiveStage,cycleLimit,decodedOrder);
    initialSeeds(p,:)=[m0.cycle,m0.operators,m0.stations,popFitness(p),p];
    if mod(p,5)==0||p==psize, fprintf('Baslangic populasyonu: %d/%d\n',p,psize); end
end
[~,idx0]=min(popFitness);
fprintf('Baslangic: en iyi cevrim %.2f sn | kaynak %d | istasyon %d\n', ...
    initialSeeds(idx0,1),initialSeeds(idx0,2),initialSeeds(idx0,3));
initializationSeconds=toc(initializationTimer); initialEvalCount=FITNESS_EVALUATIONS;
if FITNESS_EVALUATION_BUDGET<=initialEvalCount
    error('Uygunluk butcesi (%d), baslangic icin gereken %d degerlendirmeden buyuk olmali.', ...
        FITNESS_EVALUATION_BUDGET,initialEvalCount);
end

searchTimer=tic; searchEvalStart=FITNESS_EVALUATIONS;
if strcmp(algorithmName,'GA')
    [popPosition,popResource,popFitness,bestPosition,bestResource,bestFitness, ...
        history,completed,bestPriority]=runGA(popPosition,popResource,popFitness,MaxIter, ...
        stagnationLimit,CR,MR,3,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
        topoOrder,predByModel,timeData,maxPosition,K,layout,objectiveStage,cycleLimit,showEach, ...
        objectiveLabel,0,MaxIter,stationCap,autoSource);
else
    [popPosition,popResource,popFitness,bestPosition,bestResource,bestFitness, ...
        history,completed,bestPriority]=runABC(popPosition,popResource,popFitness,MaxIter, ...
        stagnationLimit,ABCTrialLimit,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
        topoOrder,predByModel,timeData,maxPosition,K,layout,objectiveStage,cycleLimit,showEach, ...
        objectiveLabel,0,MaxIter,stationCap,autoSource);
end
searchSeconds=toc(searchTimer); searchEvalCount=FITNESS_EVALUATIONS-searchEvalStart;
optimizationEvalCount=initialEvalCount+searchEvalCount;
[bestPosition,bestResourceDecoded,bestScheduleOrder]=repairSolution(bestPriority,bestResource, ...
    geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData, ...
    maxPosition,K,layout,stationCap,autoSource,cycleLimit);
[~,metrics,stationCycle,humanLoads,cobotLoads,stationFlags,station,resource,timeSelected, ...
    humanTaskSlot,cobotTaskSlot]=evaluateSolution(bestPosition,bestResourceDecoded,geneIndex,geneTask,geneModel,taskPresent, ...
    isVirtual,topoOrder,predByModel,timeData,K,layout,objectiveStage,cycleLimit,bestScheduleOrder);
feasible=metrics.violations==0&&metrics.cycle<=cycleLimit+1e-8;
if feasible
    bestPosition=compactPositionGenes(bestPosition,K,layout);
    [bestFitness,metrics,stationCycle,humanLoads,cobotLoads,stationFlags,station,resource,timeSelected, ...
        humanTaskSlot,cobotTaskSlot]=evaluateSolution(bestPosition,bestResourceDecoded,geneIndex,geneTask,geneModel,taskPresent, ...
        isVirtual,topoOrder,predByModel,timeData,K,layout,objectiveStage,cycleLimit,bestScheduleOrder);
    % Sikistirma sonrasinda uygunluk kosullarini yeniden dogrula.
    feasible=metrics.violations==0&&metrics.cycle<=cycleLimit+1e-8;
end

% Search may end without finding a feasible individual. In the fixed-cycle
% profile, use a clearly labelled serial fallback so the exported assignment
% never violates the requested cycle limit. This is a feasibility fallback,
% not a GA/ABC-optimized result.
fallbackUsed=false;
solutionOrigin=string(algorithmName);
if objectiveStage==2 && ~feasible
    [fallbackPosition,fallbackResource]=buildSerialFeasibleSeed( ...
        nGenes,geneIndex,geneTask,geneModel,topoOrder,timeData,isZeroTransitionByModel,K);
    [fallbackFitness,fallbackMetrics,fallbackStationCycle,fallbackHumanLoads, ...
        fallbackCobotLoads,fallbackStationFlags,fallbackStation,fallbackResourceMatrix, ...
        fallbackTime,fallbackHumanSlot,fallbackCobotSlot]=evaluateSolution( ...
        fallbackPosition,fallbackResource,geneIndex,geneTask,geneModel,taskPresent, ...
        isVirtual,topoOrder,predByModel,timeData,K,layout,objectiveStage,cycleLimit,topoOrder);
    if fallbackMetrics.violations==0 && fallbackMetrics.cycle<=cycleLimit+1e-8
        bestPosition=fallbackPosition; bestResource=fallbackResource; bestFitness=fallbackFitness;
        metrics=fallbackMetrics; stationCycle=fallbackStationCycle;
        humanLoads=fallbackHumanLoads; cobotLoads=fallbackCobotLoads;
        stationFlags=fallbackStationFlags; station=fallbackStation; resource=fallbackResourceMatrix;
        timeSelected=fallbackTime; humanTaskSlot=fallbackHumanSlot; cobotTaskSlot=fallbackCobotSlot;
        feasible=true; fallbackUsed=true; solutionOrigin="Tek-gorevli uygun yedek";
        fprintf(2,['GA/ABC aramasi cevrim sinirina uyan cozum bulamadi. ' ...
            'Cevrim sinirini saglayan tek-gorevli yedek cozum kullaniliyor; ' ...
            'bu cozum algoritma tarafindan optimize edilmemistir.\n']);
    end
end

% Phase 2 searches for fewer stations while preserving the best phase-1
% station occupancy and the hard cycle limit. Resources break station-count ties.
stage1MeanOccupancy=meanStationOccupancy(metrics);
stage1StationCount=metrics.stations; stage1ResourceCount=metrics.operators;
stage1CompletedIterations=completed; stage2CompletedIterations=0;
stage2Used=false; stage2SearchSeconds=0; stage2EvaluationCount=0;
stage1SearchSeconds=searchSeconds; history2=zeros(0,size(history,2));
requestedTotalEvaluationBudget=stage1EvaluationBudget+stage2EvaluationBudget;
if feasible && ~fallbackUsed
    stage1Position=bestPosition; stage1ResourceDecoded=bestResourceDecoded;
    stage1ScheduleOrder=bestScheduleOrder; stage1Priority=bestPriority; stage1ResourcePreference=bestResource;
    stage1Fitness=bestFitness; stage1Metrics=metrics; stage1StationCycle=stationCycle;
    stage1HumanLoads=humanLoads; stage1CobotLoads=cobotLoads; stage1StationFlags=stationFlags;
    stage1Station=station; stage1ResourceMatrix=resource; stage1TimeSelected=timeSelected;
    stage1HumanTaskSlot=humanTaskSlot; stage1CobotTaskSlot=cobotTaskSlot;

    FITNESS_OBJECTIVE_PHASE=2;
    STAGE1_ACTIVITY_UNITS=round(stage1MeanOccupancy*1e6);
    STAGE1_STATION_LIMIT=stage1StationCount;
    phase2EvaluationStart=FITNESS_EVALUATIONS;
    FITNESS_EVALUATION_BUDGET=phase2EvaluationStart+stage2EvaluationBudget;
    stage2SearchTimer=tic;
    % Carry the phase-1 winner into phase 2, then re-score the population
    % under the station-minimization objective.
    popPosition(1,:)=stage1Priority; popResource(1,:)=stage1ResourcePreference;
    for p=1:psize
        [phase2Decoded,phase2Resource,phase2Order]=repairSolution(popPosition(p,:),popResource(p,:), ...
            geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData, ...
            maxPosition,K,layout,stationCap,autoSource,cycleLimit);
        [popFitness(p),~]=evaluateSolution(phase2Decoded,phase2Resource,geneIndex,geneTask, ...
            geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,K,layout, ...
            objectiveStage,cycleLimit,phase2Order);
    end
    fprintf('\n2. asama basladi: cevrim en fazla %.2f sn; hat etkinligi ilk asama sonucundan kesin olarak yuksek olmali, istasyon sayisi artmamali.\n', ...
        cycleLimit);
    stage2SearchEvalStart=FITNESS_EVALUATIONS;
    if strcmp(algorithmName,'GA')
        [popPosition,popResource,popFitness,stage2BestPosition,stage2BestResource,stage2BestFitness, ...
            history2,stage2CompletedIterations,stage2BestPriority]=runGA(popPosition,popResource,popFitness, ...
            MaxIter,stagnationLimit,CR,MR,3,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
            topoOrder,predByModel,timeData,maxPosition,K,layout,objectiveStage,cycleLimit,showEach, ...
            objectiveLabel2,stage1CompletedIterations,stage1CompletedIterations+MaxIter,stationCap,autoSource);
    else
        [popPosition,popResource,popFitness,stage2BestPosition,stage2BestResource,stage2BestFitness, ...
            history2,stage2CompletedIterations,stage2BestPriority]=runABC(popPosition,popResource,popFitness, ...
            MaxIter,stagnationLimit,ABCTrialLimit,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
            topoOrder,predByModel,timeData,maxPosition,K,layout,objectiveStage,cycleLimit,showEach, ...
            objectiveLabel2,stage1CompletedIterations,stage1CompletedIterations+MaxIter,stationCap,autoSource);
    end
    stage2SearchSeconds=toc(stage2SearchTimer);
    stage2EvaluationCount=FITNESS_EVALUATIONS-phase2EvaluationStart;

    [phase2Position,phase2DecodedResource,phase2ScheduleOrder]=repairSolution(stage2BestPriority, ...
        stage2BestResource,geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
        timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit);
    [phase2Fitness,phase2Metrics,phase2StationCycle,phase2HumanLoads,phase2CobotLoads, ...
        phase2StationFlags,phase2Station,phase2ResourceMatrix,phase2TimeSelected, ...
        phase2HumanSlot,phase2CobotSlot]=evaluateSolution(phase2Position,phase2DecodedResource, ...
        geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,K, ...
        layout,objectiveStage,cycleLimit,phase2ScheduleOrder);
    phase2Valid=phase2Metrics.violations==0 && phase2Metrics.cycle<=cycleLimit+1e-8 && ...
        round(meanStationOccupancy(phase2Metrics)*1e6)>STAGE1_ACTIVITY_UNITS && ...
        phase2Metrics.stations<=STAGE1_STATION_LIMIT;
    if phase2Valid
        bestPosition=phase2Position; bestResourceDecoded=phase2DecodedResource;
        bestScheduleOrder=phase2ScheduleOrder; bestPriority=stage2BestPriority;
        bestResource=stage2BestResource; bestFitness=phase2Fitness; metrics=phase2Metrics;
        stationCycle=phase2StationCycle; humanLoads=phase2HumanLoads; cobotLoads=phase2CobotLoads;
        stationFlags=phase2StationFlags; station=phase2Station; resource=phase2ResourceMatrix;
        timeSelected=phase2TimeSelected; humanTaskSlot=phase2HumanSlot; cobotTaskSlot=phase2CobotSlot;
        stage2Used=true;
        fprintf('2. asama sonucu kabul edildi: istasyon %d -> %d | etkinlik %.6f%% -> %.6f%%.\n', ...
            stage1StationCount,metrics.stations, ...
            stage1MeanOccupancy,meanStationOccupancy(metrics));
    else
        bestPosition=stage1Position; bestResourceDecoded=stage1ResourceDecoded;
        bestScheduleOrder=stage1ScheduleOrder; bestPriority=stage1Priority;
        bestResource=stage1ResourcePreference; bestFitness=stage1Fitness; metrics=stage1Metrics;
        stationCycle=stage1StationCycle; humanLoads=stage1HumanLoads; cobotLoads=stage1CobotLoads;
        stationFlags=stage1StationFlags; station=stage1Station; resource=stage1ResourceMatrix;
        timeSelected=stage1TimeSelected; humanTaskSlot=stage1HumanTaskSlot; cobotTaskSlot=stage1CobotTaskSlot;
        fprintf(['2. asama cevrim sinirinda ve istasyon sayisini artirmadan ilk asamadan ' ...
            'daha yuksek etkinlik bulamadi; ilk asama sonucu korunuyor.\n']);
    end
else
    fprintf(2,'2. asama atlandi: 1. asamada uygun, GA/ABC ile optimize edilmis cozum yok.\n');
end
FITNESS_OBJECTIVE_PHASE=2;
completed=stage1CompletedIterations+stage2CompletedIterations;
searchSeconds=stage1SearchSeconds+stage2SearchSeconds;
searchEvalCount=FITNESS_EVALUATIONS-initialEvalCount;
optimizationEvalCount=initialEvalCount+searchEvalCount;
FITNESS_EVALUATION_BUDGET=requestedTotalEvaluationBudget;
objectiveLabel=sprintf('%s | 2. asama etkinlik artisi %s',objectiveLabel,yesNo(stage2Used));
if ~isempty(history2), historyCombined=[history;history2]; else, historyCombined=history; end

fprintf('\n--- MAKALE_KOD_5_Guncel | %s | %s ---\n',algorithmName,layoutName);
fprintf('Cevrim ust siniri: %.2f sn | Bulunan cevrim: %.2f sn\n',cycleLimit,metrics.cycle);
fprintf('A/B/C esit agirlikli ortalama hat etkinligi: %.2f%%\n',meanStationOccupancy(metrics));
fprintf('Uygun cozum: %s | Dolu fiziksel istasyon: %d | Kaynak pozisyonu: %d | Oncelik ihlali: %d\n', ...
    yesNo(feasible),metrics.stations,metrics.operators,metrics.violations);
fprintf('Is-icerigi yogunlugu A/B/C: %.2f%% / %.2f%% / %.2f%%\n', ...
    metrics.lineEfficiencyByModel(1),metrics.lineEfficiencyByModel(2), ...
    metrics.lineEfficiencyByModel(3));
fprintf('Istasyon zaman dolulugu A/B/C: %.2f%% / %.2f%% / %.2f%% | Ortalama bos sure: %.1f / %.1f / %.1f sn/istasyon | HRC: %d / %d / %d\n', ...
    metrics.stationOccupancyByModel(1),metrics.stationOccupancyByModel(2), ...
    metrics.stationOccupancyByModel(3),metrics.stationIdleByModel(1), ...
    metrics.stationIdleByModel(2),metrics.stationIdleByModel(3),metrics.hrcTasksByModel(1), ...
    metrics.hrcTasksByModel(2),metrics.hrcTasksByModel(3));
fprintf('Model basina toplam bos istasyon zamani (bir cevrimlik ufuk): A=%.1f | B=%.1f | C=%.1f istasyon-sn\n', ...
    metrics.totalStationIdleByModel(1),metrics.totalStationIdleByModel(2), ...
    metrics.totalStationIdleByModel(3));
fprintf('Fiziksel kaynak: %d insan + %d cobot | Arama: %.1f sn, %d uygunluk degerlendirmesi\n', ...
    metrics.physicalHumans,metrics.physicalCobots,searchSeconds,searchEvalCount);
fprintf('Kaynak bos suresi (insan/cobot; bir cevrim): A=%.1f/%.1f | B=%.1f/%.1f | C=%.1f/%.1f sn\n', ...
    metrics.humanIdleByModel(1),metrics.cobotIdleByModel(1), ...
    metrics.humanIdleByModel(2),metrics.cobotIdleByModel(2), ...
    metrics.humanIdleByModel(3),metrics.cobotIdleByModel(3));
for m=1:nModels
    if activeModels(m)
        fprintf('Model %s: cevrim %.2f sn | istasyon %d | insan %d | cobot %d\n', ...
            modelNames{m},metrics.cycleByModel(m),metrics.stationsByModel(m), ...
            metrics.humansByModel(m),metrics.cobotsByModel(m));
    end
end

assignmentTable=makeAssignmentTable(T,taskPresent,isVirtual,taskCode,taskName,taskGroup, ...
    modelNames,predByModel,station,resource,timeSelected,predColumnNames,timeData,humanTaskSlot,cobotTaskSlot, ...
    metrics.taskStartByModel,metrics.taskFinishByModel,metrics.humanStartByModel, ...
    metrics.humanFinishByModel,metrics.cobotStartByModel,metrics.cobotFinishByModel, ...
    layout,K,HRC_HUMAN_TIME,HRC_COBOT_TIME,HRC_PAIR_ID,HRC_HUMAN_CODE,HRC_COBOT_CODE);
% Ozet ihlal sayisini, Excel'e yazilacak atamalar uzerinden bagimsizca denetle.
exportViolations=auditAssignmentViolations(assignmentTable,K,layout,taskCode(isVirtual));
scheduleViolations=auditSchedule(assignmentTable,cycleLimit,MAX_HUMANS_PER_STATION, ...
    MAX_COBOTS_PER_STATION,timeData,taskCode,modelNames,taskPresent,isVirtual,K,layout);
if scheduleViolations>0
    fprintf(2,'Bagimsiz cizelge denetimi %d ihlal buldu.\n',scheduleViolations);
end
% The schedule audit covers precedence plus timing, eligibility, capacity and
% overlap, so its total is the authoritative independent violation count.
independentViolations=scheduleViolations;
if exportViolations>0&&scheduleViolations==0
    error('Atama ve cizelge denetimleri celisiyor; oncelik cikis denetimi %d ihlal buldu.',exportViolations);
end
if metrics.violations>independentViolations
    error('Degerlendirici %d oncelik ihlali bildirdi ancak bagimsiz cizelge denetimi yalnizca %d buldu.', ...
        metrics.violations,independentViolations);
end
metrics.violations=independentViolations;
feasible=metrics.violations==0&&metrics.cycle<=cycleLimit+1e-8;
if stage2Used, FITNESS_OBJECTIVE_PHASE=2; else, FITNESS_OBJECTIVE_PHASE=1; end
bestFitness=recomputeFinalFitness(metrics,stationCycle,K,objectiveStage,cycleLimit,activeModels);
if ~feasible && objectiveStage==2
    fprintf(2,'UYGUN COZUM BULUNAMADI: bulunan cevrim siniri asiyor veya oncelik/atama kosulu ihlal ediliyor. Excel yalnizca tani amacli kaydedilecek.\n');
end
stationTable=makeStationTable(modelNames,stationCycle,humanLoads,cobotLoads, ...
    stationFlags,station,resource,taskCode,taskPresent,isVirtual,timeSelected,metrics,cycleLimit);
if objectiveStage==2 && ~isempty(stationTable) && ...
        any(stationTable.StationCycle_s>cycleLimit+1e-8)
    error('Disari aktarim denetimi basarisiz: istasyon cevrimi sabit siniri asiyor.');
end
% Keep physical station IDs unchanged in exports. Renumbering can alter the
% route interpretation of zero-time transitions and U-line return stations.
% The occupied-station count is reported separately in metrics.stations.
totalSeconds=preprocessSeconds+toc(solveTimer);
summary=table(string(algorithmName),string(layoutName),string(cfg.id),string(objectiveLabel),runSeed,stationCap, ...
    MAX_HUMANS_PER_STATION,MAX_COBOTS_PER_STATION,cycleLimitReport,metrics.cycle, ...
    metrics.operators,metrics.physicalHumans,metrics.physicalCobots,metrics.stations,metrics.violations,string(yesNo(feasible)), ...
    metrics.cycleByModel(1),metrics.cycleByModel(2),metrics.cycleByModel(3), ...
    metrics.humansByModel(1),metrics.cobotsByModel(1),metrics.humansByModel(2), ...
    metrics.cobotsByModel(2),metrics.humansByModel(3),metrics.cobotsByModel(3), ...
    metrics.efficiencyByModel(1),metrics.efficiencyByModel(2),metrics.efficiencyByModel(3), ...
    metrics.installedResourceUtilByModel(1),metrics.installedResourceUtilByModel(2),metrics.installedResourceUtilByModel(3), ...
    metrics.humanIdleByModel(1),metrics.cobotIdleByModel(1),metrics.humanIdleByModel(2), ...
    metrics.cobotIdleByModel(2),metrics.humanIdleByModel(3),metrics.cobotIdleByModel(3), ...
    metrics.lineEfficiencyByModel(1),metrics.lineEfficiencyByModel(2), ...
    metrics.lineEfficiencyByModel(3),metrics.stationOccupancyByModel(1), ...
    metrics.stationOccupancyByModel(2),metrics.stationOccupancyByModel(3),meanStationOccupancy(metrics), ...
    metrics.stationIdleByModel(1),metrics.stationIdleByModel(2),metrics.stationIdleByModel(3), ...
    metrics.totalStationIdleByModel(1),metrics.totalStationIdleByModel(2),metrics.totalStationIdleByModel(3), ...
    metrics.hrcTasksByModel(1),metrics.hrcTasksByModel(2), ...
    metrics.hrcTasksByModel(3),completed,bestFitness, ...
    sum(hrcCandidates(:,1)),sum(hrcCandidates(:,2)),sum(hrcCandidates(:,3)), ...
    psize,CR,MR,ABCTrialLimit,FITNESS_EVALUATION_BUDGET,FITNESS_EVALUATIONS,initialEvalCount,searchEvalCount, ...
    optimizationEvalCount,FITNESS_EVALUATIONS-optimizationEvalCount, ...
    preprocessSeconds,initializationSeconds,searchSeconds,totalSeconds, ...
    stage1EvaluationBudget,stage2EvaluationBudget,stage2EvaluationCount, ...
    stage1CompletedIterations,stage2CompletedIterations,stage1MeanOccupancy, ...
    stage1StationCount,stage1ResourceCount,string(yesNo(stage2Used)),string(solutionOrigin),'VariableNames', ...
    {'Method','Layout','ExperimentID','ObjectiveProfile','RandomSeed','StationLimit_K','MaxHumansPerStation', ...
    'MaxCobotsPerStation','CycleUpperBound_s','AchievedWorstCycle_s','PhysicalResourceCount', ...
    'PhysicalHumans','PhysicalCobots','OccupiedStations','Violations','Feasible','ModelA_Cycle_s','ModelB_Cycle_s', ...
    'ModelC_Cycle_s','HumanA','CobotA','HumanB','CobotB','HumanC','CobotC', ...
    'ResourceUtilizationActiveA_pct','ResourceUtilizationActiveB_pct','ResourceUtilizationActiveC_pct', ...
    'ResourceUtilizationInstalledA_pct','ResourceUtilizationInstalledB_pct','ResourceUtilizationInstalledC_pct', ...
    'HumanIdleA_s','CobotIdleA_s','HumanIdleB_s','CobotIdleB_s','HumanIdleC_s','CobotIdleC_s', ...
    'WorkContentDensityA_pct','WorkContentDensityB_pct','WorkContentDensityC_pct', ...
    'StationOccupancyA_pct','StationOccupancyB_pct','StationOccupancyC_pct','MeanStationOccupancy_pct', ...
    'AvgStationIdleA_s','AvgStationIdleB_s','AvgStationIdleC_s', ...
    'TotalStationIdleA_station_s','TotalStationIdleB_station_s','TotalStationIdleC_station_s', ...
    'JointTasksA','JointTasksB','JointTasksC','CompletedIterations','Fitness', ...
    'HRCEligibleA','HRCEligibleB','HRCEligibleC','PopulationSize','CrossoverRate','MutationRate', ...
    'ABCTrialLimit','FitnessEvaluationBudget','FitnessEvaluationsTotal','FitnessEvaluationsInitial','FitnessEvaluationsSearch', ...
    'FitnessEvaluationsOptimization','FitnessEvaluationsFinalization', ...
    'Preprocess_s','Initialization_s','Search_s','TotalSolve_s', ...
    'Stage1EvaluationBudget','Stage2EvaluationBudget','Stage2FitnessEvaluations', ...
    'Stage1CompletedIterations','Stage2CompletedIterations','Stage1MeanStationOccupancy_pct', ...
    'Stage1OccupiedStations','Stage1PhysicalResources','Stage2Accepted','SolutionOrigin'});
initialTable=array2table(initialSeeds,'VariableNames', ...
    {'WorstCycle_s','ResourcePositions','OccupiedStations','Fitness','Solution'});
historyTable=[makeHistoryTable(history,objectiveLabel1);makeHistoryTable(history2,objectiveLabel2)];
methodNote=table( ...
    ["HRC kaynak uygunlugu";"HRC gorev semantigi";"Makaledeki ortak gorev modeli"; ...
     "Paralel gorevler";"Karma model istasyon karari";"Coklu kaynak kapasitesi"; ...
     "Optimizasyon hedefi";"Is icerigi yogunlugu";"Istasyon dolulugu";"Kaynak kullanimi ve bos zamani";"Algoritma kapsami"], ...
    ["Bir gorev icin insan, cobot ve HRC surelerinden pozitif olanlar adaydir; kaynak tercih geni uygulanabilir adaylar arasinda decoder kararini etkiler."; ...
     "HRC secilirse tek operasyon bir insan ve bir cobot tarafindan ayni istasyonda eszamanli yapilir; HRC suresi tek kez hat yukune, iki kaynak icin ayri ayri kaynak yukune eklenir."; ...
     "Nourmohammadi vd. (2022) ortak insan-robot gorevlerini eszamanli baslayan alt gorevlerle ele alir. Bu kod HRC_EsGorevleri sayfasindaki PairID, insan/cobot alt-gorev kodu ve surelerini kullanir; iki alt gorev ayni istasyonda ayni anda baslar ve gorev bitisi gec tamamlanan alt-gorevle belirlenir. Model, makaledeki yaklasimin proje verisine uyarlanmis halidir."; ...
     "Ayni istasyondaki bagimsiz insan ve cobot gorevleri paralel calisabilir; oncelik baglari bu eszamanliligi sinirlar."; ...
     "Ayni Code birden fazla modelde ortak olsa da model bazli istasyon genleri bagimsizdir; ortak operasyonlar farkli modellerde farkli istasyonlara atanabilir. Bu, karma model icin secilen proje varsayimidir."; ...
     "Istasyon basina insan/cobot ust kapasitesi decoder ve bagimsiz cikti denetiminde kontrol edilir. Kurulu fiziksel kaynak, istasyon bazinda modellerin maksimum kaynak ihtiyacidir."; ...
     "Cevrim ust siniri kesin kisittir. Ilk asama A/B/C esit agirlikli ortalama istasyon dolulugunu (hat etkinligini) maksimize eder. Ikinci asamada yalnizca ilk asamadan daha yuksek etkinlik ve en fazla ilk asamadaki istasyon sayisina izin verilir; bu kosullarda once etkinlik, esitlikte istasyon sayisi iyilestirilir. Daha iyi uygun cozum bulunamazsa ilk asama sonucu korunur. Urun karmasi agirliklari verilmedigi icin modeller esit agirliklidir."; ...
     "Is icerigi yogunlugu, secilen gorev is iceriginin cevrim x fiziksel istasyon kapasitesine oranidir; paralellik/HRC nedeniyle %100'u asabilir ve amac fonksiyonunda kullanilmaz."; ...
     "Ayni istasyondaki insan/cobot calisma araliklarinin birlesimiyle mesgul sure bulunur; cakisma iki kez sayilmaz. Bos model-istasyon ciftleri tam cevrim bos kabul edilir."; ...
     "Aktif ve kurulu-fiziksel kaynak kullanim oranlari ayri verilir. Insan/cobot bos sureleri ve kurulu fiziksel insan/cobot sayilari model bazinda raporlanir."; ...
     "Makale adaptif SA onerir. Bu uygulama GA veya ABC kullanir ve makalenin modelleme ozelliklerini uyarlarken ayni algoritmayi kullandigini iddia etmez."], ...
    'VariableNames',{'Baslik','ModeldekiUygulama'});
stamp=datestr(now,'yyyymmdd_HHMMSS');
resultTag='Final';
if fallbackUsed, resultTag='FeasibleFallback'; elseif ~feasible, resultTag='NoFeasible_Diagnostic'; end
resultFile=fullfile(dataDir,sprintf('MAKALE_KOD_5_Guncel_%s_%s_%s_%s_%s.xlsx', ...
    cfg.id,algorithmName,layout,resultTag,stamp));
writetable(summary,resultFile,'Sheet','Ozet');
writetable(assignmentTable,resultFile,'Sheet','Atamalar');
writetable(stationTable,resultFile,'Sheet','IstasyonYukleri');
writetable(initialTable,resultFile,'Sheet','BaslangicPopulasyonu');
writetable(historyTable,resultFile,'Sheet','Yakinsama');
writetable(methodNote,resultFile,'Sheet','YontemNotu');
fprintf('Cozum kaynagi: %s | Uygun: %s\n',solutionOrigin,yesNo(feasible));
fprintf('Sonuclar kaydedildi: %s\n',resultFile);
if optimizationEvalCount>requestedTotalEvaluationBudget
    fprintf(2,['Not: Butce kontrolu tam iterasyon sonunda yapildigi icin hedef %d optimizasyon ' ...
        'degerlendirmesi %d degerlendirmeye kadar asilmis olabilir; karsilastirmada Ozet sayfasindaki ' ...
        'FitnessEvaluationsOptimization degerini kullanin.\n'], ...
        requestedTotalEvaluationBudget,optimizationEvalCount);
end
try
    fig=figure('Visible','off');
    plot(historyCombined(:,1),historyCombined(:,2),'LineWidth',1.3);
    if isfinite(cycleLimit), yline(cycleLimit,'--r','Cevrim siniri'); end
    xlabel('Iterasyon'); ylabel('En iyi cevrim (sn)');
    title(sprintf('MAKALE_KOD_5_Guncel yakinsama - %s - %s',algorithmName,layoutName));
    grid on; saveas(fig,fullfile(dataDir,sprintf('MAKALE_KOD_5_Guncel_%s_%s_%s_%s.png', ...
        cfg.id,algorithmName,layout,stamp))); close(fig);
    saveConvergenceFigures(historyCombined,cycleLimit,dataDir,algorithmName,layout,stamp,cfg.id);
catch graphicsError
    close all force;
    fprintf(2,'Grafik kaydedilemedi; Excel sonucu korunuyor. %s\n',graphicsError.message);
end
end

function saveConvergenceFigures(history,cycleLimit,dataDir,algorithmName,layout,stamp,experimentID)
spec={8,'MeanStationOccupancy','Ortalama hat etkinligi (%)'; ...
    4,'OccupiedStations','Dolu fiziksel istasyon'; ...
    3,'PhysicalResources','Fiziksel insan+cobot sayisi'; ...
    2,'Cycle_s','Ortak cevrim suresi (sn)'; ...
    5,'Fitness','Etkinlik-istasyon-kaynak uygunlugu'};
for k=1:size(spec,1)
    col=spec{k,1}; suffix=spec{k,2}; yLabel=spec{k,3};
    fig=figure('Visible','off'); plot(history(:,1),history(:,col),'LineWidth',1.3);
    if col==2&&isfinite(cycleLimit), yline(cycleLimit,'--r','Cevrim siniri'); end
    xlabel('Iterasyon'); ylabel(yLabel);
    title(sprintf('%s yakinsama - %s - %s',algorithmName,layout,yLabel)); grid on;
    saveas(fig,fullfile(dataDir,sprintf('MAKALE_KOD_5_Guncel_%s_%s_%s_%s_%s.png', ...
        experimentID,algorithmName,layout,suffix,stamp)));
    close(fig);
end
end

function out=yesNo(tf)
if tf, out='Evet'; else, out='Hayir'; end
end

function [dataDir,inputFile]=resolveInputFile(folderName,fileName)
home=getenv('USERPROFILE'); oneDrive=getenv('OneDrive'); candidates={};
% Once masaustu/OneDrive; MATLAB Online icin MATLAB Drive alternatifi.
if ~isempty(oneDrive)
    candidates{end+1}=fullfile(oneDrive,'Masaüstü',folderName); %#ok<AGROW>
    candidates{end+1}=fullfile(oneDrive,'Desktop',folderName); %#ok<AGROW>
end
if ~isempty(home)
    candidates{end+1}=fullfile(home,'OneDrive','Masaüstü',folderName); %#ok<AGROW>
    candidates{end+1}=fullfile(home,'OneDrive','Desktop',folderName); %#ok<AGROW>
    candidates{end+1}=fullfile(home,'Masaüstü',folderName); %#ok<AGROW>
    candidates{end+1}=fullfile(home,'Desktop',folderName); %#ok<AGROW>
end
% MATLAB Online'da Drive klasoru calisma dizininin altinda olabilir.
if endsWith(string(pwd),string(folderName),'IgnoreCase',true)
    candidates{end+1}=pwd; %#ok<AGROW>
end
candidates{end+1}=fullfile(pwd,folderName);
candidates=unique(candidates,'stable');
dataDir=''; inputFile='';
for i=1:numel(candidates)
    candidateFile=fullfile(candidates{i},fileName);
    if isfile(candidateFile)
        if isReadableInputWorkbook(candidateFile)
            dataDir=candidates{i}; inputFile=candidateFile; return;
        else
            fprintf(2,'Gecersiz veya acilamayan Excel adayi atlaniyor: %s\n',candidateFile);
        end
    end
end
% Dosya adi degismisse otomatik olarak guncel girdi dosyasini ara; hicbir
% dosya-secme penceresi veya input() acma. Cikti/arsiv dosyalari eslesmez.
fallbackNames={};
for i=1:numel(candidates)
    if isfolder(candidates{i})
        listing=[dir(fullfile(candidates{i},'MAKALE_5_0_Girdi*.xlsx')); ...
            dir(fullfile(candidates{i},'MAKALE_5_0_Girdi*.xls'))];
        if ~isempty(listing)
            [~,ord]=sort([listing.datenum],'descend'); listing=listing(ord);
            for q=1:numel(listing)
                fallbackNames{end+1}=fullfile(listing(q).folder,listing(q).name); %#ok<AGROW>
            end
        end
    end
end
fallbackNames=unique(fallbackNames,'stable');
for i=1:numel(fallbackNames)
    if isReadableInputWorkbook(fallbackNames{i})
        inputFile=fallbackNames{i}; dataDir=fileparts(inputFile); return;
    end
end
error(['Girdi Excel bulunamadi. %s klasorune %s dosyasini koyun. MATLAB Desktop ' ...
    'OneDrive/Masaustu yolunu arar; MATLAB Online kullaniyorsaniz klasoru MATLAB Drive''a yukleyin.'], ...
    folderName,fileName);
end

function ok=isReadableInputWorkbook(filePath)
ok=false;
try
    readtable(filePath,'Sheet','Operasyonlar','VariableNamingRule','preserve');
    readtable(filePath,'Sheet','HRC_EsGorevleri','VariableNamingRule','preserve');
    ok=true;
catch
    ok=false;
end
end

function values=readNumericColumn(T,name)
raw=T.(name);
if isnumeric(raw)||islogical(raw)
    values=double(raw);
elseif iscell(raw)
    values=NaN(numel(raw),1);
    for i=1:numel(raw)
        if isnumeric(raw{i})&&isscalar(raw{i}), values(i)=double(raw{i});
        elseif ischar(raw{i})||isstring(raw{i}), values(i)=str2double(string(raw{i})); end
    end
else
    values=str2double(string(raw));
end
values=values(:);
end

function flags=parseLogicalColumn(raw)
if islogical(raw), flags=raw(:); return; end
if isnumeric(raw), flags=raw(:)~=0; return; end
s=upper(strtrim(string(raw)));
flags=(s=="TRUE"|s=="1"|s=="E"|s=="EVET");
end

function predByModel=collapseVirtualPrecedence(taskPresent,isVirtual,predByModel)
% Sanal dugumler cikarilsa da transitif oncelik baglari gercek gorevler
% arasinda korunur (A -> virtual -> B, yeni bag A -> B olur).
nTasks=size(taskPresent,1); nModels=size(taskPresent,2);
raw=predByModel;
for m=1:nModels
    for t=find(taskPresent(:,m)&~isVirtual(:))'
        stack=raw{t,m}(:)'; expanded=zeros(1,0); seen=false(nTasks,1);
        while ~isempty(stack)
            p=stack(1); stack(1)=[];
            if p<1||p>nTasks||seen(p), continue; end
            seen(p)=true;
            if isVirtual(p)
                stack=[stack,raw{p,m}(:)']; %#ok<AGROW>
            else
                expanded(end+1)=p; %#ok<AGROW>
            end
        end
        predByModel{t,m}=unique(expanded);
    end
    for t=find(isVirtual(:))', predByModel{t,m}=zeros(1,0); end
end
end

function order=topologicalOrder(active,predByModel,taskCode,modelName)
active=active(:)'; n=numel(active); order=zeros(1,n);
if n==0, return; end
isActive=false(numel(taskCode),1); isActive(active)=true;
indegree=zeros(numel(taskCode),1);
% Hücreleri açıkça boş sayısal vektörlerle başlat. MATLAB Online'da
% successors{p}(end+1)=t biçimindeki zincirli hücre ataması hata verebilir.
successors=repmat({zeros(1,0)},numel(taskCode),1);
for t=active
    preds=predByModel{t};
    preds=preds(:);
    for q=1:numel(preds)
        p=preds(q);
        if isempty(p), continue; end
        if ~isActive(p)
            error('%s onculu %s modelinin aktif gorev listesinde yok.',char(taskCode(p)),modelName);
        end
        indegree(t)=indegree(t)+1;
        succ=successors{p};
        succ(end+1)=t; %#ok<AGROW>
        successors{p}=succ;
    end
end
ready=active(indegree(active)==0); k=0;
while ~isempty(ready)
    pick=randi(numel(ready)); t=ready(pick); ready(pick)=[];
    k=k+1; order(k)=t;
    succ=successors{t};
    for s=succ
        indegree(s)=indegree(s)-1;
        if indegree(s)==0, ready(end+1)=s; end %#ok<AGROW>
    end
end
if k~=n
    residual=active(indegree(active)>0);
    error('Model %s oncelik aginda dongu var. Ornek gorev: %s. Excel oncul verilerini kontrol edin.', ...
        modelName,char(taskCode(residual(1))));
end
order=order(1:k);
end

function [position,resource]=randomSolution(nTasks,nModels,nGenes,geneIndex,geneTask,geneModel, ...
    taskPresent,isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit)
% Kromozom yalnizca oncelik anahtarlari ve kaynak tercihlerinden olusur.
% Decoder ciktisi kromozoma geri yazilmaz; fenotip degerlendirmede ayri uretilir.
global TASK_ZERO_TRANSITION TASK_CODE
position=randi(maxPosition,1,nGenes); resource=ones(1,nGenes);
for g=1:nGenes
    t=geneTask(g); m=geneModel(g);
    rowTimes=reshape(timeData(t,m,:),1,3);
    allowed=find(isfinite(rowTimes)&rowTimes>0);
    if isempty(allowed)
        if TASK_ZERO_TRANSITION(t,m)
            resource(g)=0;
        else
            error('%s gorevi icin yapilabilir kaynak yok.',char(TASK_CODE(t)));
        end
    else
        resource(g)=allowed(randi(numel(allowed)));
    end
end
end

function [position,resource,decodedOrder]=repairSolution(position,resource,geneIndex,geneTask,geneModel, ...
    taskPresent,isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit)
global MAX_HUMANS_PER_STATION MAX_COBOTS_PER_STATION HRC_HUMAN_TIME HRC_COBOT_TIME TASK_ZERO_TRANSITION TASK_CODE
priority=max(1,min(maxPosition,round(position)));
position=zeros(size(priority));
resource=round(resource);
stationCap=max(1,min(K,round(stationCap)));
if layout=='L'
    validRouteRanks=1:stationCap;
else
    validRouteRanks=unique([1:stationCap,2*K-stationCap+1:2*K]);
end
globalStationUsed=false(K,1); globalHumanInstalled=zeros(K,1); globalCobotInstalled=zeros(K,1);
decodedOrder=cell(1,numel(topoOrder));
for m=1:numel(topoOrder)
    tasks=topoOrder{m}; done=false(size(taskPresent,1),1);
    pending=zeros(size(taskPresent,1),1);
    successors=repmat({zeros(1,0)},size(taskPresent,1),1);
    for t=tasks
        preds=predByModel{t,m};
        preds=preds(:);
        if ~isempty(preds), preds=preds(~isVirtual(preds)); end
        pending(t)=numel(preds);
        for q=1:numel(preds)
            p=preds(q);
            if isempty(p), continue; end
            succ=successors{p};
            succ(end+1)=t; %#ok<AGROW>
            successors{p}=succ;
        end
    end
    % U hattinda donus kolunun son rota pozisyonuna erken yigilmayi onlemek
    % icin her gorevin kalan en uzun oncelik zinciri hesaplanir. Ayrica ardili
    % bulunan gorevler icin donus kolunun son bolumunde istasyon payi korunur.
    remainingEdges=zeros(size(taskPresent,1),1);
    for q=numel(tasks):-1:1
        t=tasks(q); succ=successors{t};
        if ~isempty(succ)
            remainingEdges(t)=1+max(remainingEdges(succ));
        end
    end
    ready=tasks(pending(tasks)==0);
    humanReady=zeros(K,MAX_HUMANS_PER_STATION); cobotReady=zeros(K,MAX_COBOTS_PER_STATION);
    humanUsedSlot=false(K,MAX_HUMANS_PER_STATION); cobotUsedSlot=false(K,MAX_COBOTS_PER_STATION);
    stationOfTask=zeros(size(taskPresent,1),1); finish=zeros(size(taskPresent,1),1);
    for step=1:numel(tasks)
        if isempty(ready)
            error('Model %s icin oncelik sirasinda uygun gorev bulunamadi.',char(string(m)));
        end
        readyGenes=arrayfun(@(t)geneIndex(t,m),ready);
        [~,ord]=sort(priority(readyGenes),'ascend');
        t=ready(ord(1)); g=geneIndex(t,m);
        decodedOrder{m}(end+1)=t; %#ok<AGROW>

        rowTimes=reshape(timeData(t,m,:),1,3);
        allowed=find(isfinite(rowTimes)&rowTimes>0);
        zeroTransition=isempty(allowed)&&TASK_ZERO_TRANSITION(t,m);
        if isempty(allowed)&&~zeroTransition, error('%s gorevi icin kullanilabilir kaynak yok.',char(TASK_CODE(t))); end
        if zeroTransition
            resource(g)=0;
        elseif ~ismember(resource(g),allowed)
            [~,fast]=min(reshape(timeData(t,m,allowed),1,[])); resource(g)=allowed(fast);
        end
        if resource(g)==0, duration=0; else, duration=timeData(t,m,resource(g)); end
        earliest=1;
        predFinishByStation=zeros(K,1);
        preds=predByModel{t,m}; preds=preds(:);
        for q=1:numel(preds)
            p=preds(q);
            if ~isVirtual(p)
                earliest=max(earliest,position(geneIndex(p,m)));
                predStation=stationOfTask(p);
                if predStation>0
                    predFinishByStation(predStation)=max(predFinishByStation(predStation),finish(p));
                end
            end
        end
        slack=max(10,ceil(sqrt(numel(tasks))));
        latestRank=max(validRouteRanks)-remainingEdges(t);
        % Sabit maxPosition-slack siniri uygulanmaz: bu sinir, oncelik zinciri
        % kisa olan cok sayida gorevi ayni sinir istasyonunda biriktirebilir.
        % Kalan en uzun ardil zinciri icin gereken bosluk yukarida zaten ayrildi.
        latestRank=max(earliest,latestRank);
        candidates=validRouteRanks(validRouteRanks>=earliest & ...
            validRouteRanks<=min(earliest+slack,latestRank));
        if isempty(candidates)
            candidates=validRouteRanks(validRouteRanks>=earliest & validRouteRanks<=latestRank);
        end
        if isempty(candidates)
            candidates=validRouteRanks(validRouteRanks>=earliest);
        end
        if isempty(candidates)
            error('Istasyon siniri %d, %s gorevinin oncelik konumuna uygun degil.', ...
                stationCap,char(geneTask(g)));
        end
        % Yerel penceredeki istasyonlar cevrim sinirini asiyorsa, daha ileride
        % bos kapasite olabilecek istasyonlari da tara. Onceki decoder yalnizca
        % bu pencereye bakip bos istasyonlari atlayarak agir yigilma uretebiliyordu.
        candidateSets={candidates};
        if autoSource
            expandedCandidates=validRouteRanks(validRouteRanks>=earliest & ...
                validRouteRanks<=latestRank);
            if isempty(expandedCandidates)
                expandedCandidates=validRouteRanks(validRouteRanks>=earliest);
            end
            % Local window disinda kalan, zaten fiziksel olarak kullanilan
            % istasyonlari da dene. Yeni istasyon acmaya gore onceliklidir.
            reuseRanks=[];
            for rr=expandedCandidates
                if rr>K, candidateStation=2*K-rr+1; else, candidateStation=rr; end
                if candidateStation>=1&&candidateStation<=K&&globalStationUsed(candidateStation)
                    reuseRanks(end+1)=rr; %#ok<AGROW>
                end
            end
            reuseRanks=setdiff(unique(reuseRanks,'stable'),candidates,'stable');
            % Search a bounded shortlist of low-load/reusable stations to keep
            % large instances tractable while extending beyond the local window.
            if numel(reuseRanks)>25
                reuseKey=zeros(numel(reuseRanks),3);
                for z=1:numel(reuseRanks)
                    rr=reuseRanks(z);
                    if rr>K, stReuse=2*K-rr+1; else, stReuse=rr; end
                    reuseKey(z,:)=[max([humanReady(stReuse,:),cobotReady(stReuse,:)]), ...
                        -(globalHumanInstalled(stReuse)+globalCobotInstalled(stReuse)),rr];
                end
                [~,reuseOrder]=sortrows(reuseKey,[1 2 3]);
                reuseRanks=reuseRanks(reuseOrder(1:25));
            end
            if ~isempty(reuseRanks)
                candidateSets{end+1}=reuseRanks;
            end
        end
        bestRank=candidates(1); bestKey=inf(1,6); bestResourceForTask=resource(g);
        bestCycleExcess=Inf;
        for pass=1:numel(candidateSets)
            for rank=candidateSets{pass}
            if maxPosition>K && rank>K
                st=2*K-rank+1;
            else
                st=rank;
            end
            if st<1||st>K, continue; end
            predFinish=predFinishByStation(st);
            if zeroTransition, resourceOptions=0;
            elseif autoSource, resourceOptions=allowed; else, resourceOptions=resource(g); end
            for resourceOption=resourceOptions
                if resourceOption==0, duration=0; else, duration=timeData(t,m,resourceOption); end
                projectedHuman=humanReady(st,:); projectedCobot=cobotReady(st,:);
                projectedHumanUsed=humanUsedSlot(st,:); projectedCobotUsed=cobotUsedSlot(st,:);
                if resourceOption==0
                    taskFinish=predFinish;
                elseif resourceOption==1
                    hSlot=chooseResourceSlot(projectedHuman,humanUsedSlot(st,:),predFinish);
                    taskFinish=max(predFinish,projectedHuman(hSlot))+duration;
                    projectedHuman(hSlot)=taskFinish;
                    projectedHumanUsed(hSlot)=true;
                elseif resourceOption==2
                    cSlot=chooseResourceSlot(projectedCobot,cobotUsedSlot(st,:),predFinish);
                    taskFinish=max(predFinish,projectedCobot(cSlot))+duration;
                    projectedCobot(cSlot)=taskFinish;
                    projectedCobotUsed(cSlot)=true;
                else
                    hSlot=chooseResourceSlot(projectedHuman,humanUsedSlot(st,:),predFinish);
                    cSlot=chooseResourceSlot(projectedCobot,cobotUsedSlot(st,:),predFinish);
                    jointStart=max([predFinish,projectedHuman(hSlot),projectedCobot(cSlot)]);
                    humanFinish=jointStart+HRC_HUMAN_TIME(t,m);
                    cobotFinish=jointStart+HRC_COBOT_TIME(t,m);
                    taskFinish=max(humanFinish,cobotFinish);
                    projectedHuman(hSlot)=humanFinish; projectedCobot(cSlot)=cobotFinish;
                    projectedHumanUsed(hSlot)=true; projectedCobotUsed(cSlot)=true;
                end
                projectedCycle=max([projectedHuman,projectedCobot]);
                cycleExcess=max(0,projectedCycle-cycleLimit);
                bestCycleExcess=min(bestCycleExcess,cycleExcess);
                if autoSource
                    newStation=duration>0 && ~globalStationUsed(st);
                    newSources=max(0,sum(projectedHumanUsed)-globalHumanInstalled(st))+ ...
                        max(0,sum(projectedCobotUsed)-globalCobotInstalled(st));
                    % Once cevrim uygunlugu ve mevcut istasyon korunur; sonra
                    % kaynak tercih geni (HRC dahil), cizelge suresi ve yeni kaynak sayisi gelir.
                    candidateKey=[cycleExcess,double(newStation), ...
                        double(resourceOption~=resource(g)),projectedCycle,newSources, ...
                        abs(rank-priority(g))];
                else
                    candidateKey=[cycleExcess,0,double(resourceOption~=resource(g)), ...
                        projectedCycle,0,abs(rank-priority(g))];
                end
                if lexicographicallyLess(candidateKey,bestKey)
                    bestKey=candidateKey; bestRank=rank; bestResourceForTask=resourceOption;
                end
            end
            end
        end
        position(g)=bestRank;
        resource(g)=bestResourceForTask;
        % Use the duration of the selected resource, not the final trial.
        if resource(g)==0, duration=0; else, duration=timeData(t,m,resource(g)); end
        if maxPosition>K && bestRank>K, st=2*K-bestRank+1; else, st=bestRank; end
        predFinish=predFinishByStation(st);
        if resource(g)==0
            finish(t)=predFinishByStation(st);
        elseif resource(g)==1
            hSlot=chooseResourceSlot(humanReady(st,:),humanUsedSlot(st,:),predFinish);
            finish(t)=max(predFinish,humanReady(st,hSlot))+duration;
            humanReady(st,hSlot)=finish(t); humanUsedSlot(st,hSlot)=true;
        elseif resource(g)==2
            cSlot=chooseResourceSlot(cobotReady(st,:),cobotUsedSlot(st,:),predFinish);
            finish(t)=max(predFinish,cobotReady(st,cSlot))+duration;
            cobotReady(st,cSlot)=finish(t); cobotUsedSlot(st,cSlot)=true;
        else
            hSlot=chooseResourceSlot(humanReady(st,:),humanUsedSlot(st,:),predFinish);
            cSlot=chooseResourceSlot(cobotReady(st,:),cobotUsedSlot(st,:),predFinish);
            startTime=max([predFinish,humanReady(st,hSlot),cobotReady(st,cSlot)]);
            humanFinish=startTime+HRC_HUMAN_TIME(t,m);
            cobotFinish=startTime+HRC_COBOT_TIME(t,m);
            finish(t)=max(humanFinish,cobotFinish);
            humanReady(st,hSlot)=humanFinish; cobotReady(st,cSlot)=cobotFinish;
            humanUsedSlot(st,hSlot)=true; cobotUsedSlot(st,cSlot)=true;
        end
        if resource(g)>0 && timeData(t,m,resource(g))>0
            globalStationUsed(st)=true;
        end
        stationOfTask(t)=st;
        done(t)=true;
        ready(ready==t)=[];
        for succ=successors{t}
            pending(succ)=pending(succ)-1;
            if pending(succ)==0, ready(end+1)=succ; end %#ok<AGROW>
        end
    end
    globalHumanInstalled=max(globalHumanInstalled,sum(humanUsedSlot,2));
    globalCobotInstalled=max(globalCobotInstalled,sum(cobotUsedSlot,2));
end
end

function tf=lexicographicallyLess(a,b)
% Iki karar vektorunu olcek katsayilarina bagli kalmadan sirayla karsilastir.
tf=false; n=min(numel(a),numel(b));
for q=1:n
    if a(q)<b(q)-1e-10, tf=true; return; end
    if a(q)>b(q)+1e-10, return; end
end
tf=numel(a)<numel(b);
end

function [position,resource]=buildSerialFeasibleSeed(nGenes,geneIndex,geneTask,geneModel, ...
    topoOrder,timeData,isZeroTransitionByModel,K)
% Valid fallback: one task per successive station in each model's topological order.
% This guarantees no station-level accumulation; the caller verifies the cycle bound.
global TASK_CODE
if size(isZeroTransitionByModel,2)<numel(topoOrder)
    error('Baslangic cozumunde sifir-gecis bilgisi her model icin ayri sutun olmali.');
end
position=zeros(1,nGenes); resource=zeros(1,nGenes);
for m=1:numel(topoOrder)
    rank=0;
    for t=topoOrder{m}
        g=geneIndex(t,m);
        if g<1, continue; end
        rank=rank+1;
        if rank>K
            error('Yedek atama icin %s modelinde istasyon siniri yetersiz.',char(string(m)));
        end
        position(g)=rank;
        choices=find(isfinite(reshape(timeData(t,m,:),1,3)) & ...
            reshape(timeData(t,m,:),1,3)>0);
        if isempty(choices)
            if isZeroTransitionByModel(t,m)
                resource(g)=0;
            else
                error('%s gorevi icin yedek atamada kullanilabilir kaynak yok.',char(TASK_CODE(t)));
            end
        else
            values=reshape(timeData(t,m,choices),1,[]);
            [~,j]=min(values);
            resource(g)=choices(j);
        end
    end
end
end

function [fitness,metrics,stationCycle,humanLoads,cobotLoads,stationFlags,station,resource,timeSelected, ...
    humanTaskSlot,cobotTaskSlot]= ...
    evaluateSolution(position,resourceGene,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
    topoOrder,predByModel,timeData,K,layout,stage,cycleLimit,scheduleOrder)
global MAX_HUMANS_PER_STATION MAX_COBOTS_PER_STATION HRC_HUMAN_TIME HRC_COBOT_TIME TASK_CODE TASK_ZERO_TRANSITION
global FITNESS_EVALUATIONS
FITNESS_EVALUATIONS=FITNESS_EVALUATIONS+1;
nTasks=size(taskPresent,1); nModels=size(taskPresent,2);
% Her aday kendi atama vektorunden deterministik bir cizelgeleme sirasi alir.
% Boylece bir aday baska adaydan kalan global sira bilgisini kullanmaz.
if nargin<15||isempty(scheduleOrder)
    scheduleOrder=deriveScheduleOrder(position,geneIndex,geneTask,geneModel,topoOrder,nTasks);
end
if numel(scheduleOrder)~=nModels, scheduleOrder=topoOrder; end
station=zeros(nTasks,nModels); resource=zeros(nTasks,nModels); timeSelected=NaN(nTasks,nModels);
humanTaskSlot=zeros(nTasks,nModels); cobotTaskSlot=zeros(nTasks,nModels);
taskStartByModel=zeros(nTasks,nModels); taskFinishByModel=zeros(nTasks,nModels);
humanStartByModel=zeros(nTasks,nModels); humanFinishByModel=zeros(nTasks,nModels);
cobotStartByModel=zeros(nTasks,nModels); cobotFinishByModel=zeros(nTasks,nModels);
for g=1:numel(geneTask)
    t=geneTask(g); m=geneModel(g); rank=round(position(g));
    if layout=='L'||rank<=K, station(t,m)=rank;
    else, station(t,m)=-(2*K-rank+1); end
    resource(t,m)=round(resourceGene(g));
    if resource(t,m)==0 && TASK_ZERO_TRANSITION(t,m)
        timeSelected(t,m)=0;
    elseif resource(t,m)<1||resource(t,m)>3||~isfinite(timeData(t,m,resource(t,m)))||timeData(t,m,resource(t,m))<=0
        timeSelected(t,m)=NaN;
    else
        timeSelected(t,m)=timeData(t,m,resource(t,m));
    end
end
stationCycle=zeros(K,nModels); stationBusy=zeros(K,nModels);
humanLoads=zeros(K,nModels); cobotLoads=zeros(K,nModels);
stationFlags=false(K,nModels,2); humanCountByStation=zeros(K,nModels); cobotCountByStation=zeros(K,nModels);
violations=0; hrcTasksByModel=zeros(1,nModels);
% Her modelin gorev-istasyon genleri bagimsizdir; ortak operasyonlar farkli
% modellerde farkli istasyonlara atanabilir.
for m=1:nModels
    scheduleTasks=scheduleOrder{m};
    for t=scheduleTasks
        st=abs(station(t,m)); r=resource(t,m); duration=timeSelected(t,m);
        if st<1||st>K||~isfinite(duration), violations=violations+1; continue; end
        if duration<=0, continue; end
        if r==1
            stationFlags(st,m,1)=true; humanLoads(st,m)=humanLoads(st,m)+duration;
        elseif r==2
            stationFlags(st,m,2)=true; cobotLoads(st,m)=cobotLoads(st,m)+duration;
        elseif r==3
            stationFlags(st,m,1)=true; stationFlags(st,m,2)=true;
            humanLoads(st,m)=humanLoads(st,m)+HRC_HUMAN_TIME(t,m);
            cobotLoads(st,m)=cobotLoads(st,m)+HRC_COBOT_TIME(t,m);
        end
        if r==3, hrcTasksByModel(m)=hrcTasksByModel(m)+1; end
    end
    % Kaynak kapasitesi kullanıcı tarafından belirlenir. Her görev uygun türdeki
    % en erken boş operatöre atanır; HRC görevi bir insanı ve bir cobotu eşzamanlı kullanır.
    taskStart=zeros(nTasks,1); finish=zeros(nTasks,1);
    humanReady=zeros(K,MAX_HUMANS_PER_STATION);
    cobotReady=zeros(K,MAX_COBOTS_PER_STATION); humanUsed=false(K,MAX_HUMANS_PER_STATION);
    cobotUsed=false(K,MAX_COBOTS_PER_STATION);
    for t=scheduleTasks
        st=abs(station(t,m)); r=resource(t,m); duration=timeSelected(t,m);
        if st<1||st>K||~isfinite(duration), continue; end
        predFinish=0; preds=predByModel{t,m}; preds=preds(:);
        for q=1:numel(preds)
            p=preds(q); if abs(station(p,m))==st, predFinish=max(predFinish,finish(p)); end
        end
        if r==0
            taskStart(t)=predFinish;
            finish(t)=predFinish;
        elseif r==1
            hSlot=chooseResourceSlot(humanReady(st,:),humanUsed(st,:),predFinish);
            taskStart(t)=max(predFinish,humanReady(st,hSlot));
            finish(t)=taskStart(t)+duration;
            humanStartByModel(t,m)=taskStart(t); humanFinishByModel(t,m)=finish(t);
            humanReady(st,hSlot)=finish(t); humanUsed(st,hSlot)=true; humanTaskSlot(t,m)=hSlot;
        elseif r==2
            cSlot=chooseResourceSlot(cobotReady(st,:),cobotUsed(st,:),predFinish);
            taskStart(t)=max(predFinish,cobotReady(st,cSlot));
            finish(t)=taskStart(t)+duration;
            cobotStartByModel(t,m)=taskStart(t); cobotFinishByModel(t,m)=finish(t);
            cobotReady(st,cSlot)=finish(t); cobotUsed(st,cSlot)=true; cobotTaskSlot(t,m)=cSlot;
        elseif r==3
            hSlot=chooseResourceSlot(humanReady(st,:),humanUsed(st,:),predFinish);
            cSlot=chooseResourceSlot(cobotReady(st,:),cobotUsed(st,:),predFinish);
            jointStart=max([predFinish,humanReady(st,hSlot),cobotReady(st,cSlot)]);
            taskStart(t)=jointStart;
            humanFinish=jointStart+HRC_HUMAN_TIME(t,m);
            cobotFinish=jointStart+HRC_COBOT_TIME(t,m);
            finish(t)=max(humanFinish,cobotFinish);
            humanStartByModel(t,m)=jointStart; humanFinishByModel(t,m)=humanFinish;
            cobotStartByModel(t,m)=jointStart; cobotFinishByModel(t,m)=cobotFinish;
            humanReady(st,hSlot)=humanFinish; cobotReady(st,cSlot)=cobotFinish;
            humanUsed(st,hSlot)=true; cobotUsed(st,cSlot)=true;
            humanTaskSlot(t,m)=hSlot; cobotTaskSlot(t,m)=cSlot;
        end
    end
    humanCountByStation(:,m)=sum(humanUsed,2);
    cobotCountByStation(:,m)=sum(cobotUsed,2);
    stationCycle(:,m)=max([humanReady,cobotReady],[],2);
    for st=find(stationCycle(:,m)>0)'
        ids=find(abs(station(:,m))==st & taskPresent(:,m) & ...
            ~isVirtual & isfinite(timeSelected(:,m)) & timeSelected(:,m)>0);
        stationBusy(st,m)=intervalUnionLength(taskStart(ids),finish(ids));
    end
    taskStartByModel(:,m)=taskStart; taskFinishByModel(:,m)=finish;
end
usedByModel=any(stationCycle>0,1); cycleByModel=max(stationCycle,[],1); cycleByModel(~usedByModel)=0;
active=any(taskPresent&~isVirtual,1); if any(active), worstCycle=max(cycleByModel(active)); else, worstCycle=0; end
usedMask=any(stationCycle>0,2); usedStations=sum(usedMask);
humansByModel=sum(humanCountByStation,1); cobotsByModel=sum(cobotCountByStation,1);
% Hat ortak olduğundan fiziksel kaynak sayısı, modellerdeki en yüksek eşzamanlı ihtiyaca göre sayılır.
operatorCount=sum(max(humanCountByStation,[],2))+sum(max(cobotCountByStation,[],2));
physicalHumans=sum(max(humanCountByStation,[],2));
physicalCobots=sum(max(cobotCountByStation,[],2));
stationsByModel=sum(stationCycle>0,1); efficiency=zeros(1,nModels);
lineEfficiency=zeros(1,nModels); stationOccupancy=zeros(1,nModels); stationIdle=zeros(1,nModels);
totalStationIdle=zeros(1,nModels); humanWorkByModel=zeros(1,nModels);
cobotWorkByModel=zeros(1,nModels); activeResourceUtil=zeros(1,nModels);
installedResourceUtil=zeros(1,nModels); humanIdleByModel=zeros(1,nModels);
cobotIdleByModel=zeros(1,nModels);
stationDenominator=usedStations;
for m=1:nModels
    taskWork=0; resourceWork=0; humanWork=0; cobotWork=0;
    for g=1:numel(geneTask)
        if geneModel(g)~=m, continue; end
        r=resourceGene(g); t=geneTask(g);
        if r==0, continue; end
        val=timeData(t,m,r);
        taskWork=taskWork+val;
        if r==3
            resourceWork=resourceWork+HRC_HUMAN_TIME(t,m)+HRC_COBOT_TIME(t,m);
            humanWork=humanWork+HRC_HUMAN_TIME(t,m);
            cobotWork=cobotWork+HRC_COBOT_TIME(t,m);
        else
            resourceWork=resourceWork+val;
            if r==1, humanWork=humanWork+val; elseif r==2, cobotWork=cobotWork+val; end
        end
    end
    humanWorkByModel(m)=humanWork; cobotWorkByModel(m)=cobotWork;
    resourceSlots=humansByModel(m)+cobotsByModel(m);
    if active(m)&&worstCycle>0&&resourceSlots>0
        efficiency(m)=100*resourceWork/(worstCycle*resourceSlots);
        activeResourceUtil(m)=efficiency(m);
    end
    if active(m)&&worstCycle>0
        physicalSlots=physicalHumans+physicalCobots;
        if physicalSlots>0, installedResourceUtil(m)=100*resourceWork/(worstCycle*physicalSlots); end
        humanIdleByModel(m)=max(0,worstCycle*physicalHumans-humanWork);
        cobotIdleByModel(m)=max(0,worstCycle*physicalCobots-cobotWork);
    end
    % Is icerigi yogunlugu; HRC operasyonunun tamamlanma suresi bir kez sayilir.
    if active(m)&&worstCycle>0&&stationDenominator>0
        lineEfficiency(m)=100*taskWork/(worstCycle*stationDenominator);
        stationOccupancy(m)=100*sum(stationBusy(:,m))/(worstCycle*stationDenominator);
        stationIdle(m)=max(0,worstCycle-sum(stationBusy(:,m))/stationDenominator);
        totalStationIdle(m)=stationIdle(m)*stationDenominator;
    end
    for t=topoOrder{m}
        preds=predByModel{t,m}; preds=preds(:);
        for q=1:numel(preds)
            p=preds(q);
            if routeRank(station(p,m),K,layout)>routeRank(station(t,m),K,layout), violations=violations+1; end
        end
    end
end
metrics=struct('cycle',worstCycle,'cycleByModel',cycleByModel,'operators',operatorCount, ...
    'physicalHumans',physicalHumans,'physicalCobots',physicalCobots, ...
    'stations',usedStations,'stationsByModel',stationsByModel,'humansByModel',humansByModel, ...
    'cobotsByModel',cobotsByModel,'humanCountByStation',humanCountByStation, ...
    'cobotCountByStation',cobotCountByStation,'efficiencyByModel',efficiency, ...
    'lineEfficiencyByModel',lineEfficiency,'stationOccupancyByModel',stationOccupancy, ...
    'stationBusyByStation',stationBusy, ...
    'taskStartByModel',taskStartByModel,'taskFinishByModel',taskFinishByModel, ...
    'humanStartByModel',humanStartByModel,'humanFinishByModel',humanFinishByModel, ...
    'cobotStartByModel',cobotStartByModel,'cobotFinishByModel',cobotFinishByModel, ...
    'stationIdleByModel',stationIdle,'totalStationIdleByModel',totalStationIdle, ...
    'activeResourceUtilByModel',activeResourceUtil,'installedResourceUtilByModel',installedResourceUtil, ...
    'humanWorkByModel',humanWorkByModel,'cobotWorkByModel',cobotWorkByModel, ...
    'humanIdleByModel',humanIdleByModel,'cobotIdleByModel',cobotIdleByModel, ...
    'hrcTasksByModel',hrcTasksByModel,'violations',violations);
metrics.cycle=worstCycle; metrics.operators=operatorCount; metrics.stations=usedStations;
metrics.violations=violations; metrics.totalStationIdleByModel=totalStationIdle;
fitness=projectLexFitness(metrics,cycleLimit,K,active);
if violations>0, fitness=fitness+1e15*violations; end
end

function scheduleOrder=deriveScheduleOrder(position,geneIndex,geneTask,geneModel,topoOrder,nTasks)
% Topolojik sirayi koruyarak gorevleri istasyon rotasina gore siralar.
% Ayni istasyondaki gorevlerde topolojik sira korunur.
nModels=numel(topoOrder); scheduleOrder=cell(1,nModels);
for m=1:nModels
    tasks=topoOrder{m}(:)';
    route=zeros(numel(tasks),1);
    for q=1:numel(tasks)
        t=tasks(q); g=geneIndex(t,m);
        if g>0 && g<=numel(position) && isfinite(position(g))
            route(q)=position(g);
        else
            route(q)=Inf;
        end
    end
    [~,idx]=sortrows([route,(1:numel(tasks))'],[1 2]);
    scheduleOrder{m}=tasks(idx);
end
end

function idx=chooseResourceSlot(ready,used,predFinish)
startTimes=max(ready,predFinish);
earliest=min(startTimes);
candidates=find(startTimes<=earliest+1e-10);
reused=candidates(used(candidates));
if ~isempty(reused)
    [~,j]=min(ready(reused)); idx=reused(j);
else
    idx=candidates(1);
end
end

function busy=intervalUnionLength(starts,finishes)
% Ayni fiziksel istasyonda insan/cobot gorevleri cakissa da istasyon mesgul
% suresini tek kez say. Aralarindaki gercek bosluklar bos sureye dahil edilir.
valid=isfinite(starts)&isfinite(finishes)&finishes>starts;
if ~any(valid), busy=0; return; end
intervals=sortrows([starts(valid),finishes(valid)],1);
left=intervals(1,1); right=intervals(1,2); busy=0;
for k=2:size(intervals,1)
    if intervals(k,1)<=right+1e-10
        right=max(right,intervals(k,2));
    else
        busy=busy+(right-left);
        left=intervals(k,1); right=intervals(k,2);
    end
end
busy=busy+(right-left);
end

function rank=routeRank(signedStation,K,layout)
if layout=='L'||signedStation>=0, rank=abs(signedStation);
else, rank=2*K-abs(signedStation)+1; end
end

function position=compactPositionGenes(position,K,layout)
% Bos fiziksel istasyon numaralarini sikistirir; rota onceligini degistirmez.
oldStation=zeros(size(position)); isExit=false(size(position));
for g=1:numel(position)
    rank=round(position(g));
    if layout=='L'||rank<=K
        oldStation(g)=rank;
    else
        oldStation(g)=2*K-rank+1; isExit(g)=true;
    end
end
occupied=unique(oldStation);
if isempty(occupied), return; end
map=zeros(K,1); map(occupied)=1:numel(occupied);
for g=1:numel(position)
    newStation=map(oldStation(g));
    if layout=='L'||~isExit(g)
        position(g)=newStation;
    else
        % Donus kolu rota sirasi, fiziksel istasyon numarasi K uzerinden
        % kodlanir. Burada dolu istasyon adedini kullanmak istasyon etiketini
        % bozup ozetteki sayi ile Atamalar sayfasini tutarsiz hale getiriyordu.
        position(g)=2*K-newStation+1;
    end
end
end

function [popP,popR,popF,bestP,bestR,bestF,history,completed,bestPriority]=runGA(popP,popR,popF, ...
    maxIter,stagnationLimit,CR,MR,tournamentSize,geneIndex,geneTask,geneModel,taskPresent, ...
    isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stage,cycleLimit,showEach,label, ...
    iterationOffset,totalIterations,stationCap,autoSource)
global FITNESS_EVALUATIONS FITNESS_EVALUATION_BUDGET FITNESS_OBJECTIVE_PHASE STAGE1_ACTIVITY_UNITS STAGE1_STATION_LIMIT
psize=size(popP,1); history=zeros(maxIter,8); completed=0; searchClock=tic;
[bestF,bestIdx]=min(popF); bestP=popP(bestIdx,:); bestR=popR(bestIdx,:); stale=0;
displayEvery=max(1,ceil(totalIterations/20));
for it=1:maxIter
    newP=zeros(size(popP)); newR=zeros(size(popR)); newF=zeros(size(popF));
    [~,elite]=min(popF); newP(1,:)=popP(elite,:); newR(1,:)=popR(elite,:); newF(1)=popF(elite);
    row=2;
    while row<=psize
        p1=tournamentSelect(popF,tournamentSize); p2=tournamentSelect(popF,tournamentSize);
        c1p=popP(p1,:); c2p=popP(p2,:); c1r=popR(p1,:); c2r=popR(p2,:);
        if rand<CR
            mask=rand(1,size(popP,2))<0.5;
            tmp=c1p(mask); c1p(mask)=c2p(mask); c2p(mask)=tmp;
            tmp=c1r(mask); c1r(mask)=c2r(mask); c2r(mask)=tmp;
        end
        [c1p,c1r]=mutateSolution(c1p,c1r,MR,maxPosition,geneTask,geneModel,timeData);
        c1Preference=c1r;
        [c1Decoded,c1DecodedR,c1Order]=repairSolution(c1p,c1Preference,geneIndex,geneTask,geneModel,taskPresent, ...
            isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit);
        [newF(row),candidateMetrics,candidateStationCycle,~,~,~,candidateStation]= ...
            evaluateSolution(c1Decoded,c1DecodedR,geneIndex,geneTask,geneModel,taskPresent, ...
            isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit,c1Order);
        doBottleneckSearch=mod(iterationOffset+it,25)==0;
        c1PreferenceForStorage=c1Preference;
        if doBottleneckSearch
            beforeRelocationFitness=newF(row);
            basePriority=c1p; baseResource=c1Preference; baseDecodedResource=c1DecodedR;
            [c1Decoded,c1DecodedR,newF(row)]=bottleneckBlockRelocation(c1Decoded,c1DecodedR,newF(row), ...
                candidateMetrics,candidateStationCycle,candidateStation,geneIndex,geneTask, ...
                geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit);
            if newF(row)<beforeRelocationFitness-1e-10
                [encodedDecoded,encodedResource,encodedOrder]=repairSolution(c1Decoded,c1DecodedR,geneIndex,geneTask, ...
                    geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,maxPosition,K, ...
                    layout,stationCap,autoSource,cycleLimit);
                [encodedFitness,~]=evaluateSolution(encodedDecoded,encodedResource,geneIndex,geneTask, ...
                    geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit,encodedOrder);
                if encodedFitness<beforeRelocationFitness-1e-10
                    c1p=c1Decoded; c1PreferenceForStorage=encodedResource; newF(row)=encodedFitness;
                else
                    c1p=basePriority; c1PreferenceForStorage=baseResource; c1DecodedR=baseDecodedResource;
                    newF(row)=beforeRelocationFitness;
                end
            end
        end
        newP(row,:)=c1p; newR(row,:)=c1PreferenceForStorage; row=row+1;
        if row<=psize
            [c2p,c2r]=mutateSolution(c2p,c2r,MR,maxPosition,geneTask,geneModel,timeData);
            c2Preference=c2r;
            [c2Decoded,c2DecodedR,c2Order]=repairSolution(c2p,c2Preference,geneIndex,geneTask,geneModel,taskPresent, ...
                isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit);
            [newF(row),candidateMetrics,candidateStationCycle,~,~,~,candidateStation]= ...
                evaluateSolution(c2Decoded,c2DecodedR,geneIndex,geneTask,geneModel,taskPresent, ...
                isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit,c2Order);
            newP(row,:)=c2p; newR(row,:)=c2Preference; row=row+1;
        end
    end
    popP=newP; popR=newR; popF=newF;
    [iterBest,idx]=min(popF);
    if iterBest<bestF-1e-10
        bestF=iterBest; bestP=popP(idx,:); bestR=popR(idx,:); stale=0;
    else
        stale=stale+1;
    end
    [bestDecoded,bestDecodedResource,bestOrder]=repairSolution(bestP,bestR,geneIndex,geneTask,geneModel, ...
        taskPresent,isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap, ...
        autoSource,cycleLimit);
    [bestF,m]=evaluateSolution(bestDecoded,bestDecodedResource,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
        topoOrder,predByModel,timeData,K,layout,stage,cycleLimit,bestOrder);
    globalIter=iterationOffset+it;
    history(it,:)=[globalIter,m.cycle,m.operators,m.stations,bestF,FITNESS_EVALUATIONS,toc(searchClock), ...
        meanStationOccupancy(m)]; completed=it;
    if showEach||mod(globalIter,displayEvery)==0||it==maxIter
        fprintf('%s %d/%d | Cevrim: %.2f/%.2f sn | Etkinlik: %.2f%% | Kaynak: %d | Istasyon: %d/%d sinir\n', ...
            label,globalIter,totalIterations,m.cycle,cycleLimit,meanStationOccupancy(m),m.operators,m.stations,stationCap);
    end
    if FITNESS_EVALUATIONS>=FITNESS_EVALUATION_BUDGET
        fprintf('%s: uygunluk degerlendirme butcesi (%d) doldu.\n',label,FITNESS_EVALUATION_BUDGET);
        break;
    end
    if stale>=stagnationLimit
        phase2TargetMiss=FITNESS_OBJECTIVE_PHASE==2 && ...
            (round(meanStationOccupancy(m)*1e6)<=STAGE1_ACTIVITY_UNITS || m.stations>STAGE1_STATION_LIMIT);
        if stage==2 && (m.violations>0 || m.cycle>cycleLimit+1e-8 || phase2TargetMiss) && it<maxIter
            % Strict phase-2 improvement has not been found: keep searching via restart.
            fprintf('%s: hedef iyilesme henuz yok; durgunluk sonrasi populasyon yenileniyor.\n',label);
            popP(1,:)=bestP; popR(1,:)=bestR; popF(1)=bestF;
            for rp=2:psize
                [restartP,restartR]=randomSolution(size(taskPresent,1),size(taskPresent,2), ...
                    size(popP,2),geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder, ...
                    predByModel,timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit);
                restartPreference=restartR;
                [restartDecoded,restartDecodedR,restartOrder]=repairSolution(restartP,restartPreference,geneIndex,geneTask, ...
                    geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,maxPosition,K, ...
                    layout,stationCap,autoSource,cycleLimit);
                [restartF,~]=evaluateSolution(restartDecoded,restartDecodedR,geneIndex,geneTask,geneModel, ...
                    taskPresent,isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit,restartOrder);
                popP(rp,:)=restartP; popR(rp,:)=restartPreference; popF(rp)=restartF;
            end
            stale=0;
        else
            fprintf('%s erken durdu: %d iterasyondur iyilesme yok.\n',label,stagnationLimit);
            break;
        end
    end
end
history=history(1:completed,:);
bestPriority=bestP;
end

function [popP,popR,popF,bestP,bestR,bestF,history,completed,bestPriority]=runABC(popP,popR,popF, ...
    maxIter,stagnationLimit,trialLimit,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
    topoOrder,predByModel,timeData,maxPosition,K,layout,stage,cycleLimit,showEach,label, ...
    iterationOffset,totalIterations,stationCap,autoSource)
global FITNESS_EVALUATIONS FITNESS_EVALUATION_BUDGET FITNESS_OBJECTIVE_PHASE STAGE1_ACTIVITY_UNITS STAGE1_STATION_LIMIT
psize=size(popP,1); nGenes=size(popP,2); trials=zeros(psize,1);
history=zeros(maxIter,8); completed=0; searchClock=tic;
[bestF,bestIdx]=min(popF); bestP=popP(bestIdx,:); bestR=popR(bestIdx,:); stale=0;
displayEvery=max(1,ceil(totalIterations/20));
for it=1:maxIter
    % Employed bees: her kaynak icin ayrik komsu cozum.
    for i=1:psize
        [candP,candR]=abcNeighbor(popP,popR,i,maxPosition,geneTask,geneModel,timeData);
        candPreference=candR;
        [candDecoded,candDecodedR,candOrder]=repairSolution(candP,candPreference,geneIndex,geneTask,geneModel,taskPresent, ...
            isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit);
        [candF,candidateMetrics,candidateStationCycle,~,~,~,candidateStation]= ...
            evaluateSolution(candDecoded,candDecodedR,geneIndex,geneTask,geneModel,taskPresent, ...
            isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit,candOrder);
        doBottleneckSearch=mod(iterationOffset+it,25)==0;
        candPreferenceForStorage=candPreference;
        if i==1 && doBottleneckSearch
            beforeRelocationFitness=candF;
            basePriority=candP; baseResource=candPreference; baseDecodedResource=candDecodedR;
            [candDecoded,candDecodedR,candF]=bottleneckBlockRelocation(candDecoded,candDecodedR,candF, ...
                candidateMetrics,candidateStationCycle,candidateStation,geneIndex,geneTask, ...
                geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit);
            if candF<beforeRelocationFitness-1e-10
                [encodedDecoded,encodedResource,encodedOrder]=repairSolution(candDecoded,candDecodedR,geneIndex,geneTask, ...
                    geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,maxPosition,K, ...
                    layout,stationCap,autoSource,cycleLimit);
                [encodedFitness,~]=evaluateSolution(encodedDecoded,encodedResource,geneIndex,geneTask, ...
                    geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit,encodedOrder);
                if encodedFitness<beforeRelocationFitness-1e-10
                    candP=candDecoded; candPreferenceForStorage=encodedResource; candF=encodedFitness;
                else
                    candP=basePriority; candPreferenceForStorage=baseResource; candDecodedR=baseDecodedResource;
                    candF=beforeRelocationFitness;
                end
            end
        end
        if candF<popF(i), popP(i,:)=candP; popR(i,:)=candPreferenceForStorage; popF(i)=candF; trials(i)=0;
        else, trials(i)=trials(i)+1; end
    end
    scaled=max(popF)-popF; probability=(scaled+1e-9)/sum(scaled+1e-9);
    % Onlooker bees: fitness olasiligina gore kaynak secip komsuluk arar.
    for k=1:psize
        i=rouletteSelect(probability);
        [candP,candR]=abcNeighbor(popP,popR,i,maxPosition,geneTask,geneModel,timeData);
        candPreference=candR;
        [candDecoded,candDecodedR,candOrder]=repairSolution(candP,candPreference,geneIndex,geneTask,geneModel,taskPresent, ...
            isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit);
        [candF,candidateMetrics,candidateStationCycle,~,~,~,candidateStation]= ...
            evaluateSolution(candDecoded,candDecodedR,geneIndex,geneTask,geneModel,taskPresent, ...
            isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit,candOrder);
        if candF<popF(i), popP(i,:)=candP; popR(i,:)=candPreference; popF(i)=candF; trials(i)=0;
        else, trials(i)=trials(i)+1; end
    end
    % Scout bee: uzun sure gelismeyen kaynak rastgele uygun cozumle yenilenir.
    scouts=find(trials>=trialLimit);
    for i=scouts'
        [popP(i,:),popR(i,:)]=randomSolution(size(taskPresent,1),size(taskPresent,2),nGenes, ...
            geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
            timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit);
        scoutPreference=popR(i,:);
        [decodedPosition,decodedResource,scoutOrder]=repairSolution(popP(i,:),scoutPreference,geneIndex,geneTask,geneModel, ...
            taskPresent,isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout, ...
            stationCap,autoSource,cycleLimit);
        [popF(i),~]=evaluateSolution(decodedPosition,decodedResource,geneIndex,geneTask,geneModel, ...
            taskPresent,isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit,scoutOrder);
        trials(i)=0;
    end
    [iterBest,idx]=min(popF);
    if iterBest<bestF-1e-10, bestF=iterBest; bestP=popP(idx,:); bestR=popR(idx,:); stale=0;
    else, stale=stale+1; end
    [bestDecoded,bestDecodedResource,bestOrder]=repairSolution(bestP,bestR,geneIndex,geneTask,geneModel, ...
        taskPresent,isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap, ...
        autoSource,cycleLimit);
    [bestF,m]=evaluateSolution(bestDecoded,bestDecodedResource,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
        topoOrder,predByModel,timeData,K,layout,stage,cycleLimit,bestOrder);
    globalIter=iterationOffset+it;
    history(it,:)=[globalIter,m.cycle,m.operators,m.stations,bestF,FITNESS_EVALUATIONS,toc(searchClock), ...
        meanStationOccupancy(m)]; completed=it;
    if showEach||mod(globalIter,displayEvery)==0||it==maxIter
        fprintf('ABC %s %d/%d | Cevrim: %.2f/%.2f sn | Etkinlik: %.2f%% | Kaynak: %d | Istasyon: %d/%d sinir\n', ...
            label,globalIter,totalIterations,m.cycle,cycleLimit,meanStationOccupancy(m),m.operators,m.stations,stationCap);
    end
    if FITNESS_EVALUATIONS>=FITNESS_EVALUATION_BUDGET
        fprintf('%s: uygunluk degerlendirme butcesi (%d) doldu.\n',label,FITNESS_EVALUATION_BUDGET);
        break;
    end
    if stale>=stagnationLimit
        phase2TargetMiss=FITNESS_OBJECTIVE_PHASE==2 && ...
            (round(meanStationOccupancy(m)*1e6)<=STAGE1_ACTIVITY_UNITS || m.stations>STAGE1_STATION_LIMIT);
        if stage==2 && (m.violations>0 || m.cycle>cycleLimit+1e-8 || phase2TargetMiss) && it<maxIter
            fprintf('%s: hedef iyilesme henuz yok; durgunluk sonrasi populasyon yenileniyor.\n',label);
            popP(1,:)=bestP; popR(1,:)=bestR; popF(1)=bestF; trials(1)=0;
            for rp=2:psize
                [restartP,restartR]=randomSolution(size(taskPresent,1),size(taskPresent,2),nGenes, ...
                    geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
                    timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit);
                restartPreference=restartR;
                [restartDecoded,restartDecodedR,restartOrder]=repairSolution(restartP,restartPreference,geneIndex,geneTask, ...
                    geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,maxPosition,K, ...
                    layout,stationCap,autoSource,cycleLimit);
                [restartF,~]=evaluateSolution(restartDecoded,restartDecodedR,geneIndex,geneTask,geneModel, ...
                    taskPresent,isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit,restartOrder);
                popP(rp,:)=restartP; popR(rp,:)=restartPreference; popF(rp)=restartF; trials(rp)=0;
            end
            stale=0;
        else
            fprintf('%s erken durdu: %d iterasyondur iyilesme yok.\n',label,stagnationLimit);
            break;
        end
    end
end
history=history(1:completed,:);
bestPriority=bestP;
end

function [position,resource,fitness]=bottleneckBlockRelocation(position,resource,fitness, ...
    metrics,stationCycle,station,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
    topoOrder,predByModel,timeData,K,layout,stage,cycleLimit)
% Darbogaz istasyonundaki gorevleri, gerekli oncul zinciriyle birlikte rota
% uzerinde geriye kaydirir. Yalnizca oncelik ihlali yaratmayan ve amac
% fonksiyonunu iyilestiren tasimalar kabul edilir.
active=find(metrics.cycleByModel>0);
if isempty(active), return; end
[~,ix]=max(metrics.cycleByModel(active)); m=active(ix);
[~,bottleneckStation]=max(stationCycle(:,m));
block=find(abs(station(:,m))==bottleneckStation & ~isVirtual);
if isempty(block), return; end

inBlock=false(size(isVirtual)); stack=block(:)';
while ~isempty(stack)
    t=stack(end); stack(end)=[];
    if inBlock(t), continue; end
    inBlock(t)=true;
    preds=predByModel{t,m}; preds=preds(:);
    for q=1:numel(preds)
        p=preds(q);
        if ~isVirtual(p) && ~inBlock(p), stack(end+1)=p; end %#ok<AGROW>
    end
end
genes=geneIndex(inBlock,m); genes=genes(genes>0);
if isempty(genes), return; end

bestPosition=position; bestResource=resource; bestFitness=fitness;
% Kisa kaydirmalar, darboğaz zincirini uygun onceki istasyonlara tasimayi dener.
for shift=[1 2 4 8]
    trialPosition=position;
    trialPosition(genes)=max(1,round(trialPosition(genes))-shift);
    [trialFitness,trialMetrics]=evaluateSolution(trialPosition,resource,geneIndex, ...
        geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,K, ...
        layout,stage,cycleLimit);
    if trialMetrics.violations==0 && trialFitness<bestFitness-1e-10
        bestFitness=trialFitness; bestPosition=trialPosition; bestResource=resource;
    end
end

% 2. asamada darbogaz istasyonundaki agir gorevleri, oncul/ardil sirasini
% koruyarak daha az yuklu mevcut istasyonlara dogrudan tasimayi dene.
if stage==2 && isfinite(cycleLimit)
    maxRoute=K; if layout=='U', maxRoute=2*K; end
    [~,~,baseStationCycle,~,~,~,baseStation]=evaluateSolution(bestPosition,bestResource, ...
        geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
        timeData,K,layout,2,cycleLimit);
    currentRoute=zeros(size(isVirtual));
    for t=1:size(station,1)
        if taskPresent(t,m)&&~isVirtual(t)
            currentRoute(t)=routeRank(baseStation(t,m),K,layout);
        end
    end
    taskDuration=zeros(numel(block),1);
    for q=1:numel(block)
        g=geneIndex(block(q),m);
        if g>0
            selectedResource=round(bestResource(g));
            if selectedResource>=1 && selectedResource<=size(timeData,3)
                taskDuration(q)=timeData(block(q),m,selectedResource);
            end
        end
    end
    [~,taskOrder]=sort(taskDuration,'descend');
    taskOrder=taskOrder(1:min(4,numel(taskOrder)));
    [~,destOrder]=sort(baseStationCycle(:,m),'ascend');
    destOrder=destOrder(1:min(5,numel(destOrder)));
    for q=taskOrder(:)'
        t=block(q); g=geneIndex(t,m); if g<=0||bestResource(g)<=0, continue; end
        preds=predByModel{t,m}; preds=preds(~isVirtual(preds));
        if isempty(preds), predRank=1; else, predRank=max(currentRoute(preds)); end
        succ=find(cellfun(@(x)any(x==t),predByModel(:,m)));
        succ=succ(taskPresent(succ,m)&~isVirtual(succ));
        if isempty(succ), succRank=maxRoute; else, succRank=min(currentRoute(succ)); end
        for dest=destOrder(:)'
            if dest==bottleneckStation, continue; end
            if layout=='L', targetRanks=dest;
            else, targetRanks=unique([dest,2*K-dest+1]); end
            for targetRank=targetRanks
                if targetRank<predRank||targetRank>succRank||targetRank==round(bestPosition(g))
                    continue;
                end
                trialPosition=bestPosition; trialPosition(g)=targetRank;
                [trialFitness,trialMetrics]=evaluateSolution(trialPosition,bestResource, ...
                    geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder, ...
                    predByModel,timeData,K,layout,2,cycleLimit);
                if trialMetrics.violations==0 && trialMetrics.cycle<=cycleLimit+1e-8 && ...
                        trialFitness<bestFitness-1e-10
                    bestFitness=trialFitness; bestPosition=trialPosition;
                end
            end
        end
    end
    [bestPosition,bestResource,bestFitness]=removeLightStations(bestPosition,bestResource, ...
        bestFitness,geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder, ...
        predByModel,timeData,K,layout,cycleLimit);
    [bestPosition,bestResource,bestFitness]=reduceResourceSlots(bestPosition,bestResource, ...
        bestFitness,geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder, ...
        predByModel,timeData,K,layout,stage,cycleLimit);
end
position=bestPosition; resource=bestResource; fitness=bestFitness;
end

function [bestPosition,bestResource,bestFitness]=removeLightStations(position,resource,fitness, ...
    geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,K,layout,cycleLimit)
% En az gorevli fiziksel istasyonlari bosaltip gorevleri zaten kullanilan
% istasyonlara aktararak sabit cevrimde hat istasyon sayisini azaltmayi dener.
[~,baseMetrics,baseCycle,~,~,~,baseStation]=evaluateSolution(position,resource, ...
    geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
    timeData,K,layout,2,cycleLimit);
bestPosition=position; bestResource=resource; bestFitness=fitness;
if baseMetrics.violations>0||baseMetrics.cycle>cycleLimit+1e-8, return; end

stationTaskCount=zeros(K,1); totalLoad=sum(baseCycle,2);
for g=1:numel(geneTask)
    if round(resource(g))<=0, continue; end
    t=geneTask(g); m=geneModel(g); st=abs(baseStation(t,m));
    if st>=1&&st<=K, stationTaskCount(st)=stationTaskCount(st)+1; end
end
occupied=find(stationTaskCount>0);
if numel(occupied)<2, return; end
[~,order]=sortrows([stationTaskCount(occupied),totalLoad(occupied)],[1 2]);
sourceStations=occupied(order(1:min(3,numel(order))));
maxRoute=K; if layout=='U', maxRoute=2*K; end

for source=sourceStations(:)'
    trialPosition=position; trialResource=resource; feasible=true;
    % Per source station, process only small groups to keep this local search bounded.
    taskPairs=zeros(0,2);
    for g=1:numel(geneTask)
        if round(resource(g))<=0, continue; end
        t=geneTask(g); m=geneModel(g);
        if abs(baseStation(t,m))==source, taskPairs(end+1,:)=[t m]; end %#ok<AGROW>
    end
    if isempty(taskPairs)||size(taskPairs,1)>3, continue; end

    for q=1:size(taskPairs,1)
        t=taskPairs(q,1); m=taskPairs(q,2); g=geneIndex(t,m);
        [~,~,curCycle,~,~,~,curStation]=evaluateSolution(trialPosition,trialResource, ...
            geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
            timeData,K,layout,2,cycleLimit);
        usedTargets=find(any(curCycle>0,2)); usedTargets(usedTargets==source)=[];
        if isempty(usedTargets), feasible=false; break; end
        [~,targetOrder]=sort(curCycle(usedTargets,m),'ascend');
        usedTargets=usedTargets(targetOrder(1:min(6,numel(targetOrder))));

        currentRoute=zeros(size(isVirtual));
        for z=1:size(taskPresent,1)
            if taskPresent(z,m)&&~isVirtual(z)
                currentRoute(z)=routeRank(curStation(z,m),K,layout);
            end
        end
        preds=predByModel{t,m}; preds=preds(~isVirtual(preds));
        if isempty(preds), predRank=1; else, predRank=max(currentRoute(preds)); end
        succ=find(cellfun(@(x)any(x==t),predByModel(:,m)));
        succ=succ(taskPresent(succ,m)&~isVirtual(succ));
        if isempty(succ), succRank=maxRoute; else, succRank=min(currentRoute(succ)); end

        bestMoveFitness=Inf; bestMove=[];
        for dest=usedTargets(:)'
            if layout=='L', targetRanks=dest;
            else, targetRanks=unique([dest,2*K-dest+1]); end
            for targetRank=targetRanks
                if targetRank<predRank||targetRank>succRank||targetRank==round(trialPosition(g))
                    continue;
                end
                candidate=trialPosition; candidate(g)=targetRank;
                [candidateFitness,candidateMetrics]=evaluateSolution(candidate,trialResource, ...
                    geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder, ...
                    predByModel,timeData,K,layout,2,cycleLimit);
                if candidateMetrics.violations==0&&candidateMetrics.cycle<=cycleLimit+1e-8&& ...
                        candidateFitness<bestMoveFitness
                    bestMoveFitness=candidateFitness; bestMove=candidate;
                end
            end
        end
        if isempty(bestMove), feasible=false; break; end
        trialPosition=bestMove;
    end
    if feasible
        [trialFitness,trialMetrics]=evaluateSolution(trialPosition,trialResource, ...
            geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
            timeData,K,layout,2,cycleLimit);
        if trialMetrics.violations==0&&trialMetrics.cycle<=cycleLimit+1e-8&& ...
                trialFitness<bestFitness-1e-10
            bestFitness=trialFitness; bestPosition=trialPosition; bestResource=trialResource;
        end
    end
end
end

function [bestPosition,bestResource,bestFitness]=reduceResourceSlots(position,resource,fitness, ...
    geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit)
% Cevrim sinirini koruyarak ayni fiziksel istasyonda zaten bulunan kaynak
% turune gecilebilen gorevleri dener; boylece gereksiz kaynak konumlarini azaltir.
[~,baseMetrics,~,~,~,~,baseStation]=evaluateSolution(position,resource,geneIndex,geneTask, ...
    geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit);
bestPosition=position; bestResource=resource; bestFitness=fitness;
if baseMetrics.violations>0||baseMetrics.cycle>cycleLimit+1e-8, return; end

% Gercek fiziksel slot sayisi, gorev adedi degil model bazindaki maksimum
% eszamanli kaynak ihtiyacidir.
slotUse=[max(baseMetrics.humanCountByStation,[],2), ...
    max(baseMetrics.cobotCountByStation,[],2)];

candidateGenes=zeros(0,1); candidatePriority=zeros(0,1);
for g=1:numel(geneTask)
    t=geneTask(g); m=geneModel(g); r=round(bestResource(g));
    if r<1||r>size(timeData,3), continue; end
    if timeData(t,m,r)<=0, continue; end
    st=abs(baseStation(t,m)); if st<1||st>K, continue; end
    rowTimes=reshape(timeData(t,m,:),1,3);
    allowed=find(isfinite(rowTimes)&rowTimes>0);
    canFree=false;
    if r==1 && slotUse(st,1)==1 && slotUse(st,2)>0
        canFree=ismember(2,allowed);
    elseif r==2 && slotUse(st,2)==1 && slotUse(st,1)>0
        canFree=ismember(1,allowed);
    elseif r==3
        canFree=(slotUse(st,1)==1&&ismember(2,allowed)) || ...
                (slotUse(st,2)==1&&ismember(1,allowed));
    end
    if canFree
        candidateGenes(end+1,1)=g; %#ok<AGROW>
        candidatePriority(end+1,1)=timeData(t,m,r); %#ok<AGROW>
    end
end
if isempty(candidateGenes), return; end
[~,ord]=sort(candidatePriority,'descend');
candidateGenes=candidateGenes(ord(1:min(12,numel(ord))));

for g=candidateGenes(:)'
    t=geneTask(g); m=geneModel(g); current=round(bestResource(g));
    st=abs(baseStation(t,m));
    rowTimes=reshape(timeData(t,m,:),1,3);
    allowed=find(isfinite(rowTimes)&rowTimes>0);
    alternatives=zeros(0,1);
    if current==1 && slotUse(st,1)==1 && slotUse(st,2)>0 && ismember(2,allowed)
        alternatives(end+1)=2;
    elseif current==2 && slotUse(st,2)==1 && slotUse(st,1)>0 && ismember(1,allowed)
        alternatives(end+1)=1;
    elseif current==3
        if slotUse(st,2)==1&&ismember(1,allowed), alternatives(end+1)=1; end
        if slotUse(st,1)==1&&ismember(2,allowed), alternatives(end+1)=2; end
    end
    for newResource=alternatives(:)'
        trialResource=bestResource; trialResource(g)=newResource;
        [trialFitness,trialMetrics]=evaluateSolution(bestPosition,trialResource,geneIndex, ...
            geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData, ...
            K,layout,stage,cycleLimit);
        if trialMetrics.violations==0&&trialMetrics.cycle<=cycleLimit+1e-8&& ...
                trialFitness<bestFitness-1e-10
            if current==1||current==3, slotUse(st,1)=slotUse(st,1)-1; end
            if current==2||current==3, slotUse(st,2)=slotUse(st,2)-1; end
            if newResource==1||newResource==3, slotUse(st,1)=slotUse(st,1)+1; end
            if newResource==2||newResource==3, slotUse(st,2)=slotUse(st,2)+1; end
            bestFitness=trialFitness; bestResource=trialResource;
            current=newResource;
            [~,~,~,~,~,~,baseStation]=evaluateSolution(bestPosition,bestResource,geneIndex, ...
                geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData, ...
                K,layout,stage,cycleLimit);
        end
    end
end
end

function [p,r]=mutateSolution(p,r,rate,maxPosition,geneTask,geneModel,timeData)
global TASK_ZERO_TRANSITION TASK_CODE
if isempty(p), return; end
% Rate, buyuk kromozomda yuzlerce geni degistirmek yerine en fazla 50 gen
% uzerinden degisiklik sayisina donusturulur.
nChange=max(1,min(numel(p),ceil(rate*min(numel(p),50))));
genes=randperm(numel(p),nChange);
for g=genes
    if rand<0.70, p(g)=randi(maxPosition);
    else, p(g)=max(1,min(maxPosition,p(g)+randi([-4,4]))); end
    if rand<0.50
        t=geneTask(g); m=geneModel(g); rowTimes=reshape(timeData(t,m,:),1,3);
        allowed=find(isfinite(rowTimes)&rowTimes>0);
        if isempty(allowed)&&TASK_ZERO_TRANSITION(t,m)
            r(g)=0;
        elseif isempty(allowed)
            error('%s gorevi icin mutasyonda yapilabilir kaynak yok.',char(TASK_CODE(t)));
        else
            r(g)=allowed(randi(numel(allowed)));
        end
    end
end
end

function [p,r]=abcNeighbor(popP,popR,i,maxPosition,geneTask,geneModel,timeData)
global TASK_ZERO_TRANSITION TASK_CODE
p=popP(i,:); r=popR(i,:); n=numel(p);
if n==0, return; end
j=randi(size(popP,1)); while j==i&&size(popP,1)>1, j=randi(size(popP,1)); end
nChange=max(1,min(20,ceil(0.05*n))); genes=randperm(n,min(nChange,n));
for g=genes
    if rand<0.55
        delta=sign(rand-0.5)*max(1,round(rand*abs(popP(i,g)-popP(j,g))));
        p(g)=max(1,min(maxPosition,round(p(g)+delta)));
    else
        p(g)=randi(maxPosition);
    end
    if rand<0.5, r(g)=popR(j,g);
    else
        t=geneTask(g); m=geneModel(g); rowTimes=reshape(timeData(t,m,:),1,3);
        allowed=find(isfinite(rowTimes)&rowTimes>0);
        if isempty(allowed)&&TASK_ZERO_TRANSITION(t,m)
            r(g)=0;
        elseif isempty(allowed)
            error('%s gorevi icin ABC komsulugunda yapilabilir kaynak yok.',char(TASK_CODE(t)));
        elseif ~isempty(allowed)
            r(g)=allowed(randi(numel(allowed)));
        end
    end
end
end

function idx=tournamentSelect(fitness,k)
pool=randi(numel(fitness),k,1); [~,j]=min(fitness(pool)); idx=pool(j);
end

function idx=rouletteSelect(p)
c=cumsum(p); x=rand; idx=find(x<=c,1,'first');
if isempty(idx), idx=numel(p); end
end

function fitness=recomputeFinalFitness(metrics,stationCycle,K,stage,cycleLimit,activeModels)
fitness=projectLexFitness(metrics,cycleLimit,K,activeModels);
end

function value=meanStationOccupancy(metrics,activeMask)
% Urun karmasi oranlari girilmediginden aktif modeller esit agirlikla ele alinir.
if nargin<2||isempty(activeMask)
    active=metrics.cycleByModel>0;
else
    active=logical(activeMask(:)');
end
active=active & isfinite(metrics.stationOccupancyByModel);
if any(active)
    value=mean(metrics.stationOccupancyByModel(active));
else
    value=0;
end
value=max(0,min(100,value));
end

function fitness=projectLexFitness(metrics,cycleLimit,K,activeModels)
% Phase 1: maximize mean station occupancy; then minimize stations/resources.
% Phase 2: require a strict phase-1 occupancy improvement without adding
% stations; maximize occupancy first and use station count only as tie-break.
global MAX_HUMANS_PER_STATION MAX_COBOTS_PER_STATION FITNESS_OBJECTIVE_PHASE STAGE1_ACTIVITY_UNITS STAGE1_STATION_LIMIT
efficiencyScale=1e6; % 1e-6 percentage-point comparison resolution.
maxEfficiencyUnits=100*efficiencyScale;
phase2StationWeight=K+1;
phase2MaxFeasible=maxEfficiencyUnits*phase2StationWeight+K;
if metrics.violations==0 && metrics.cycle<=cycleLimit+1e-8
    efficiencyUnits=round(meanStationOccupancy(metrics,activeModels)*efficiencyScale);
    efficiencyUnits=max(0,min(maxEfficiencyUnits,efficiencyUnits));
    if FITNESS_OBJECTIVE_PHASE==2
        activityImproved=efficiencyUnits>STAGE1_ACTIVITY_UNITS;
        stationLimitMet=metrics.stations<=STAGE1_STATION_LIMIT;
        if activityImproved && stationLimitMet
            fitness=(maxEfficiencyUnits-efficiencyUnits)*phase2StationWeight+metrics.stations;
        else
            activityGap=max(0,STAGE1_ACTIVITY_UNITS+1-efficiencyUnits);
            stationExcess=max(0,metrics.stations-STAGE1_STATION_LIMIT);
            fitness=phase2MaxFeasible+1+activityGap+stationExcess+metrics.violations;
        end
    else
        maxResources=K*(MAX_HUMANS_PER_STATION+MAX_COBOTS_PER_STATION);
        resourceWeight=maxResources+1;
        stationWeight=resourceWeight;
        lowerOrderMax=K*stationWeight+maxResources;
        efficiencyWeight=lowerOrderMax+1;
        maxFeasible=maxEfficiencyUnits*efficiencyWeight+lowerOrderMax;
        efficiencyPenalty=maxEfficiencyUnits-efficiencyUnits;
        fitness=efficiencyPenalty*efficiencyWeight+metrics.stations*stationWeight+metrics.operators;
    end
else
    if FITNESS_OBJECTIVE_PHASE==2
        activityGap=max(0,STAGE1_ACTIVITY_UNITS+1-round(meanStationOccupancy(metrics,activeModels)*efficiencyScale));
        cycleExcess=ceil(max(0,metrics.cycle-cycleLimit)*1000);
        stationExcess=max(0,metrics.stations-STAGE1_STATION_LIMIT);
        fitness=phase2MaxFeasible+1+activityGap+cycleExcess+stationExcess+metrics.violations;
    else
        maxResources=K*(MAX_HUMANS_PER_STATION+MAX_COBOTS_PER_STATION);
        resourceWeight=maxResources+1;
        lowerOrderMax=K*resourceWeight+maxResources;
        efficiencyWeight=lowerOrderMax+1;
        maxFeasible=maxEfficiencyUnits*efficiencyWeight+lowerOrderMax;
        excessMilli=ceil(max(0,metrics.cycle-cycleLimit)*1000);
        fitness=maxFeasible+1+excessMilli*(maxResources+1)+metrics.violations;
    end
end
end

function violations=auditAssignmentViolations(T,K,layout,virtualCodes)
% Excel'e yazilacak atamalardaki istasyon/rota onceligini dogrudan denetler.
violations=0;
if isempty(T), return; end
models=unique(string(T.Model),'stable');
virtualCodes=string(virtualCodes(:));
for mi=1:numel(models)
    model=models(mi); rows=find(string(T.Model)==model);
    codeToRow=containers.Map('KeyType','char','ValueType','double');
    route=zeros(height(T),1);
    for q=rows(:)'
        code=strtrim(string(T.Code(q))); codeToRow(char(code))=q;
        station=double(T.Station(q)); side=strtrim(string(T.LineSide(q)));
        if ~isfinite(station)||station<1||station>K
            violations=violations+1; continue;
        end
        if layout=='U'&&strcmpi(char(side),'Cikis')
            route(q)=2*K-station+1;
        else
            route(q)=station;
        end
    end
    for q=rows(:)'
        predText=strtrim(string(T.Predecessors(q)));
        if ismissing(predText)||strlength(predText)==0||predText=="-"||predText=="—", continue; end
        predCodes=regexp(char(predText),'[,;|]','split');
        for z=1:numel(predCodes)
            pred=strtrim(string(predCodes{z}));
            if strlength(pred)==0||any(virtualCodes==pred), continue; end
            key=char(pred);
            if ~isKey(codeToRow,key)
                violations=violations+1;
            elseif route(codeToRow(key))>route(q)
                violations=violations+1;
            end
        end
    end
end
end

function violations=auditSchedule(T,cycleLimit,maxHumans,maxCobots,timeData,taskCode,modelNames, ...
    taskPresent,isVirtual,K,layout)
% Excel cikisindaki atama/zaman verisini evaluator'dan bagimsiz denetler.
violations=0; if isempty(T), return; end
key=string(T.Model)+"|"+string(T.Code);
violations=violations+sum(duplicatedKeys(key));
start=double(T.OperationStart_s); finish=double(T.OperationFinish_s);
violations=violations+sum(~isfinite(start)|~isfinite(finish)|start< -1e-8|finish<start-1e-8);
if isfinite(cycleLimit), violations=violations+sum(finish>cycleLimit+1e-7); end
stationValues=double(T.Station); routeValues=double(T.RouteRank); sides=string(T.LineSide);
violations=violations+sum(~isfinite(stationValues)|stationValues<1|stationValues>K| ...
    abs(stationValues-round(stationValues))>1e-8|~isfinite(routeValues));
for mi=1:numel(modelNames)
    expected=string(taskCode(taskPresent(:,mi)&~isVirtual));
    rows=find(string(T.Model)==modelNames{mi}); actual=string(T.Code(rows));
    violations=violations+sum(~ismember(expected,actual));
end
models=unique(string(T.Model),'stable');
humanInstalledByModelStation=zeros(K,numel(modelNames));
cobotInstalledByModelStation=zeros(K,numel(modelNames));
for mi=1:numel(models)
    rows=find(string(T.Model)==models(mi));
    for q=rows(:)'
        kind=string(T.AssignedResource(q));
        if kind=="Insan"
            if ismissing(string(T.HumanOperatorID(q)))||strlength(string(T.HumanOperatorID(q)))==0|| ...
                    T.HumanFinish_s(q)<=T.HumanStart_s(q), violations=violations+1; end
        elseif kind=="Cobot"
            if ismissing(string(T.CobotOperatorID(q)))||strlength(string(T.CobotOperatorID(q)))==0|| ...
                    T.CobotFinish_s(q)<=T.CobotStart_s(q), violations=violations+1; end
        elseif kind=="Insan-Cobot"
            if abs(T.HumanStart_s(q)-T.CobotStart_s(q))>1e-7|| ...
                    abs(T.HumanStart_s(q)-T.OperationStart_s(q))>1e-7|| ...
                    strlength(strtrim(string(T.HRC_PairID(q))))==0|| ...
                    strlength(strtrim(string(T.HumanSubtaskCode(q))))==0|| ...
                    strlength(strtrim(string(T.CobotSubtaskCode(q))))==0|| ...
                    T.HumanFinish_s(q)<=T.HumanStart_s(q)||T.CobotFinish_s(q)<=T.CobotStart_s(q)|| ...
                    abs((T.HumanFinish_s(q)-T.HumanStart_s(q))-T.HumanSubtaskTime_s(q))>1e-6|| ...
                    abs((T.CobotFinish_s(q)-T.CobotStart_s(q))-T.CobotSubtaskTime_s(q))>1e-6
                violations=violations+1;
            end
        elseif kind=="Kaynak yok (0 sn)"
            if abs(T.ChosenTime_s(q))>1e-8, violations=violations+1; end
        else
            violations=violations+1;
        end
        m=find(strcmpi(char(string(T.Model(q))),modelNames),1);
        t=find(taskCode==string(T.Code(q)),1);
        if isempty(m)||isempty(t)
            violations=violations+1;
            continue;
        end
        if layout=='L'
            expectedRank=stationValues(q);
            if sides(q)~="Giris", violations=violations+1; end
        elseif sides(q)=="Cikis"
            expectedRank=2*K-stationValues(q)+1;
        else
            expectedRank=stationValues(q);
        end
        if abs(routeValues(q)-expectedRank)>1e-8, violations=violations+1; end
        resourceColumn=0;
        if kind=="Insan", resourceColumn=1; elseif kind=="Cobot", resourceColumn=2;
        elseif kind=="Insan-Cobot", resourceColumn=3; end
        if resourceColumn>0
            expected=timeData(t,m,resourceColumn);
            if ~isfinite(expected)||expected<=0||abs(expected-T.ChosenTime_s(q))>1e-6
                violations=violations+1;
            end
        end
    end
    for s=unique(double(T.Station(rows)))'
        sr=rows(double(T.Station(rows))==s);
        h=unique(string(T.HumanOperatorID(sr))); h=h(~ismissing(h)&strlength(h)>0);
        c=unique(string(T.CobotOperatorID(sr))); c=c(~ismissing(c)&strlength(c)>0);
        modelIndex=find(strcmpi(char(models(mi)),modelNames),1);
        if isempty(modelIndex)||s<1||s>K||fix(s)~=s
            violations=violations+1;
        else
            humanInstalledByModelStation(s,modelIndex)=numel(h);
            cobotInstalledByModelStation(s,modelIndex)=numel(c);
        end
        if numel(h)>maxHumans||numel(c)>maxCobots, violations=violations+1; end
    end
    violations=violations+auditResourceOverlap(T,rows,'HumanOperatorID','HumanStart_s','HumanFinish_s');
    violations=violations+auditResourceOverlap(T,rows,'CobotOperatorID','CobotStart_s','CobotFinish_s');
    codeRow=containers.Map('KeyType','char','ValueType','double');
    for q=rows(:)', codeRow(char(string(T.Code(q))))=q; end
    for q=rows(:)'
        preds=regexp(char(string(T.Predecessors(q))),'[,;|]','split');
        for z=1:numel(preds)
            pred=strtrim(preds{z}); if isempty(pred)||strcmp(pred,'-')||strcmp(pred,'—'), continue; end
            if isKey(codeRow,pred)
                p=codeRow(pred);
                if T.RouteRank(p)>T.RouteRank(q)+1e-8, violations=violations+1; end
                if T.Station(p)==T.Station(q)&&T.OperationStart_s(q)<T.OperationFinish_s(p)-1e-7
                    violations=violations+1;
                end
            else
                violations=violations+1;
            end
        end
    end
end
if sum(max(humanInstalledByModelStation,[],2))~=numel(unique(string(T.HumanOperatorID(strlength(string(T.HumanOperatorID))>0))))
    violations=violations+1;
end
if sum(max(cobotInstalledByModelStation,[],2))~=numel(unique(string(T.CobotOperatorID(strlength(string(T.CobotOperatorID))>0))))
    violations=violations+1;
end
end

function bad=auditResourceOverlap(T,rows,idColumn,startColumn,finishColumn)
bad=0; idValues=T.(idColumn); startValues=T.(startColumn); finishValues=T.(finishColumn);
ids=strtrim(string(idValues(rows))); uniqueIDs=unique(ids(ids~=""&~ismissing(ids)));
for k=1:numel(uniqueIDs)
    ix=rows(ids==uniqueIDs(k)); a=double(startValues(ix)); b=double(finishValues(ix));
    valid=isfinite(a)&isfinite(b)&b>a+1e-10; intervals=sortrows([a(valid),b(valid)],1);
    for j=2:size(intervals,1)
        if intervals(j,1)<intervals(j-1,2)-1e-8, bad=bad+1; end
    end
end
end

function dup=duplicatedKeys(keys)
[~,~,g]=unique(keys); counts=accumarray(g,1); dup=sum(max(0,counts-1));
end

function T=makeAssignmentTable(inputTable,present,virtual,codes,names,groups,models, ...
    predByModel,station,resource,timeSelected,predColumns,timeData,humanTaskSlot,cobotTaskSlot, ...
    taskStart,taskFinish,humanStart,humanFinish,cobotStart,cobotFinish,layout,K, ...
    hrcHumanTime,hrcCobotTime,hrcPairID,hrcHumanCode,hrcCobotCode)
rows=cell(0,30); labels={'','Insan','Cobot','Insan-Cobot'};
optional={'JointTaskDescription','AssignmentClass','TimeBasis','SourceLinks'};
for m=1:numel(models)
    for i=1:numel(codes)
        if ~present(i,m)||virtual(i), continue; end
        if station(i,m)<0, side='Cikis'; else, side='Giris'; end
        predIds=predByModel{i,m};
        if isempty(predIds), pred=""; else, pred=strjoin(cellstr(codes(predIds)),','); end
        hrcTime=timeData(i,m,3); hrcAllowed=isfinite(hrcTime)&&hrcTime>0;
        humanID=''; cobotID='';
        stationID=abs(station(i,m));
        if humanTaskSlot(i,m)>0, humanID=sprintf('H_S%03d_%02d',stationID,humanTaskSlot(i,m)); end
        if cobotTaskSlot(i,m)>0, cobotID=sprintf('R_S%03d_%02d',stationID,cobotTaskSlot(i,m)); end
        extra=cell(1,numel(optional));
        for q=1:numel(optional), extra{q}=optionalText(inputTable,optional{q},i); end
        rows(end+1,:)={models{m},char(codes(i)),char(names(i)),char(groups(i)), ...
            abs(station(i,m)),side,resourceLabel(labels,resource(i,m),timeSelected(i,m)), ...
            timeSelected(i,m),char(string(inputTable.ModelScope(i))),char(pred), ...
            yesNo(hrcAllowed),hrcTime,humanID,cobotID, ...
            char(hrcPairID(i,m)),char(hrcHumanCode(i,m)),char(hrcCobotCode(i,m)), ...
            hrcHumanTime(i,m),hrcCobotTime(i,m),extra{1},extra{2},extra{3},extra{4}, ...
            taskStart(i,m),taskFinish(i,m),humanStart(i,m),humanFinish(i,m), ...
            cobotStart(i,m),cobotFinish(i,m),routeRank(station(i,m),K,layout)}; %#ok<AGROW>
    end
end
T=cell2table(rows,'VariableNames',{'Model','Code','TaskName','Group','Station','LineSide', ...
    'AssignedResource','ChosenTime_s','ModelScope','Predecessors','HRC_OptionAvailable', ...
    'HRC_CandidateTime_s','HumanOperatorID','CobotOperatorID','HRC_PairID', ...
    'HumanSubtaskCode','CobotSubtaskCode','HumanSubtaskTime_s','CobotSubtaskTime_s', ...
    'JointTaskDescription','AssignmentClass','TimeBasis','SourceLinks', ...
    'OperationStart_s','OperationFinish_s','HumanStart_s','HumanFinish_s', ...
    'CobotStart_s','CobotFinish_s','RouteRank'});
end

function value=optionalText(T,name,row)
if ismember(name,T.Properties.VariableNames)
    raw=T.(name); value=raw(row);
    if iscell(value), value=value{1}; end
    if ismissing(string(value)), value=''; else, value=char(string(value)); end
else
    value='';
end
end

function label=resourceLabel(labels,resource,duration)
if duration<=0
    label='Kaynak yok (0 sn)';
else
    label=labels{resource+1};
end
end

function T=makeStationTable(models,stationCycle,humanLoads,cobotLoads,stationFlags, ...
    station,resource,codes,present,virtual,timeSelected,metrics,cycleLimit)
rows=cell(0,16);
% Her model icin yalnizca is yuklu istasyonlari degil, fiziksel hatta baska
% modellerce kullanilan tum istasyonlari yaz. Model-ozel bosluklar boylece
% sifir yuk ve tam cevrim bos suresi olarak Excel'de gorunur.
physicalStations=find(any(stationCycle>0,2));
for s=physicalStations(:)'
    for m=1:numel(models)
        ids=find(abs(station(:,m))==s & present(:,m) & ~virtual & timeSelected(:,m)>0);
        hrcCount=sum(resource(ids,m)==3);
        busyTime=metrics.stationBusyByStation(s,m);
        stationUtil=100*busyTime/max(metrics.cycle,eps);
        cycleLimitUse=NaN;
        if isfinite(cycleLimit), cycleLimitUse=100*stationCycle(s,m)/max(cycleLimit,eps); end
        rows(end+1,:)={models{m},s,humanLoads(s,m),cobotLoads(s,m), ...
            metrics.humanCountByStation(s,m),metrics.cobotCountByStation(s,m), ...
            stationCycle(s,m),busyTime,max(0,metrics.cycle-busyTime),stationUtil, ...
            cycleLimitUse,metrics.lineEfficiencyByModel(m),sum(ids>0),hrcCount, ...
            strjoin(cellstr(codes(ids)),', '),stationCycle(s,m)>0}; %#ok<AGROW>
    end
end
T=cell2table(rows,'VariableNames',{'Model','Station','HumanWorkload_s','CobotWorkload_s', ...
    'HumanCount','CobotCount','StationCycle_s','StationBusy_s','StationIdle_s','StationUtilization_pct', ...
    'CycleLimitLoad_pct','WorkContentDensity_pct','TaskCount','JointTaskCount','TaskCodes','ActiveInModel'});
end

function T=makeHistoryTable(history,stageName)
if isempty(history)
    T=table(strings(0,1),zeros(0,1),zeros(0,1),zeros(0,1),zeros(0,1),zeros(0,1),zeros(0,1),zeros(0,1),zeros(0,1), ...
        'VariableNames',{'Stage','Iteration','BestCycle_s','PhysicalResources','OccupiedStations','Fitness', ...
        'FitnessEvaluations','ElapsedSearch_s','MeanStationOccupancy_pct'});
else
    T=table(repmat(string(stageName),size(history,1),1),history(:,1),history(:,2), ...
        history(:,3),history(:,4),history(:,5),history(:,6),history(:,7),history(:,8),'VariableNames', ...
        {'Stage','Iteration','BestCycle_s','PhysicalResources','OccupiedStations','Fitness', ...
        'FitnessEvaluations','ElapsedSearch_s','MeanStationOccupancy_pct'});
end
end

function [T,missing]=canonicalizeHeaders(T,requiredNames)
raw=T.Properties.VariableNames;
key=lower(regexprep(raw,'[^a-zA-Z0-9]',''));
missing={};
for q=1:numel(requiredNames)
    wanted=lower(regexprep(requiredNames{q},'[^a-zA-Z0-9]',''));
    hit=find(strcmp(key,wanted),1);
    if isempty(hit)
        missing{end+1}=requiredNames{q}; %#ok<AGROW>
    else
        T.Properties.VariableNames{hit}=requiredNames{q};
    end
end
end

function T=convertLongOperations(L,models)
% MAKALE_5_0_Girdi.xlsx satir-bazli (model/gorev) tablosunu ana algoritmanin
% kullandigi gorev-bazli genis tablo bicimine donusturur.
code=strtrim(string(L.Code)); model=upper(strtrim(string(L.Model)));
if any(ismissing(code)|strlength(code)==0), error('Operasyonlar tablosunda bos Code var.'); end
if any(~ismember(model,models)), error('Model sutununda A, B veya C disinda deger var.'); end
codes=unique(code,'stable'); n=numel(codes);
taskName=strings(n,1); group=strings(n,1); scope=strings(n,1);
timeHuman=NaN(n,numel(models)); timeCobot=NaN(n,numel(models)); timeHrc=NaN(n,numel(models));
pred=strings(n,numel(models)); zeroTransition=false(n,1); zeroTransitionByModel=false(n,numel(models)); isVirtual=false(n,1);
humanValues=readNumericColumn(L,'HumanTime_s'); cobotValues=readNumericColumn(L,'CobotTime_s');
hrcValues=readNumericColumn(L,'HRCtime_s'); zeroValues=parseLogicalColumn(L.IsZeroTransition);
for i=1:n
    rows=find(code==codes(i)); first=rows(1);
    taskName(i)=strtrim(string(L.TaskName(first))); group(i)=strtrim(string(L.Group(first)));
    presentModels={};
    for m=1:numel(models)
        modelRows=rows(model(rows)==models{m});
        if isempty(modelRows), continue; end
        if numel(modelRows)>1, error('%s/%s icin Operasyonlar sayfasinda tekrar eden satir var.',models{m},char(codes(i))); end
        q=modelRows(1); presentModels{end+1}=models{m}; %#ok<AGROW>
        timeHuman(i,m)=humanValues(q); timeCobot(i,m)=cobotValues(q); timeHrc(i,m)=hrcValues(q);
        zeroTransitionByModel(i,m)=any(zeroValues(modelRows));
        p=strtrim(string(L.Predecessors(q)));
        if ismissing(p)||p=="—"||p=="-", p=""; end
        p=replace(p,[";","|"],","); pred(i,m)=p;
        zeroTransition(i)=zeroTransition(i)||zeroValues(q);
        if ismember('IsVirtual',L.Properties.VariableNames)
            isVirtual(i)=isVirtual(i)||parseLogicalColumn(L.IsVirtual(q));
        end
    end
    scope(i)=strjoin(presentModels,'/');
end
% Eski girdi dosyalarinda IsVirtual sutunu yoktur; sanal grup baslangiclarini
% kodlarindan tanir ve fiziksel gorev/istasyon atamasindan cikarir.
isVirtual=isVirtual|ismember(upper(strtrim(codes)),["B0","T0","S0","F0"]);
T=table(codes,taskName,group,scope, ...
    timeHuman(:,1),timeCobot(:,1),timeHrc(:,1), ...
    timeHuman(:,2),timeCobot(:,2),timeHrc(:,2), ...
    timeHuman(:,3),timeCobot(:,3),timeHrc(:,3), ...
    pred(:,1),pred(:,2),pred(:,3),isVirtual,zeroTransition, ...
    zeroTransitionByModel(:,1),zeroTransitionByModel(:,2),zeroTransitionByModel(:,3), ...
    'VariableNames',{'Code','TaskName','Group','ModelScope', ...
    'TimeHumanA_s','TimeCobotA_s','TimeHRC_A_s', ...
    'TimeHumanB_s','TimeCobotB_s','TimeHRC_B_s', ...
    'TimeHumanC_s','TimeCobotC_s','TimeHRC_C_s', ...
    'PredA','PredB','PredC','IsVirtual','IsZeroTransition', ...
    'IsZeroTransitionA','IsZeroTransitionB','IsZeroTransitionC'});
end


