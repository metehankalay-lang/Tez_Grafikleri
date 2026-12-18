function GA_ABC_5_0
% GA_ABC_5_0 - Endustri 5.0 karma modelli montaj hatti dengeleme
% GA/ABC ile gorev-istasyon ve insan/cobot/HRC kaynak secimi yapar.
% Excel oncelik iliskileri degistirilmeden model bazinda kontrol edilir.
% HRC, Excel'deki tek gorevlik ortak sure secenegi olarak temsil edilir.

clc;
close all;
cycleTolerance=0.01; % 2. ve 3. asamada 1. asama cevrimine izin verilen tolerans

[dataDir,inputFile] = resolveInputFile('GA_ABC_5.0_veri_sonuc','GA_ABC_5.0_girdi.xlsx');
T = readtable(inputFile,'Sheet','Operasyonlar','VariableNamingRule','preserve');

requiredVars = {'Code','TaskName','Group','ModelScope','TimeHumanA_s','TimeCobotA_s', ...
    'TimeHRC_A_s','TimeHumanB_s','TimeCobotB_s','TimeHRC_B_s', ...
    'TimeHumanC_s','TimeCobotC_s','TimeHRC_C_s','PredA','PredB','PredC','IsVirtual'};
if ~all(ismember(requiredVars,T.Properties.VariableNames))
    error('Excel Operasyonlar sayfasinda gerekli sutunlar eksik. Beklenen sutunlar: %s', ...
        strjoin(requiredVars,', '));
end

modelNames = {'A','B','C'};
nModels = numel(modelNames);
taskCode = strtrim(string(T.Code));
taskName = string(T.TaskName);
taskGroup = string(T.Group);
modelScope = upper(erase(strtrim(string(T.ModelScope))," "));
nTasks = height(T);
if any(ismissing(taskCode) | strlength(taskCode)==0) || numel(unique(taskCode))~=nTasks
    error('Code sutunu bos deger veya tekrar eden gorev kodu iceriyor.');
end

isVirtual = parseLogicalColumn(T.IsVirtual);
taskPresent = false(nTasks,nModels);
for i = 1:nTasks
    scopeParts = split(modelScope(i),'/');
    for m = 1:nModels
        taskPresent(i,m) = any(scopeParts==modelNames{m});
    end
end

% Time(:,:,r): kaynak r=1 insan, r=2 cobot, r=3 insan-cobot ortak.
timeColumnNames = {{'TimeHumanA_s','TimeCobotA_s','TimeHRC_A_s'}, ...
    {'TimeHumanB_s','TimeCobotB_s','TimeHRC_B_s'}, ...
    {'TimeHumanC_s','TimeCobotC_s','TimeHRC_C_s'}};
taskTimeByResource = NaN(nTasks,nModels,3);
for m = 1:nModels
    for r = 1:3
        values = readNumericColumn(T,timeColumnNames{m}{r});
        if any(values < 0 & isfinite(values))
            error('%s sutununda negatif sure var.',timeColumnNames{m}{r});
        end
        taskTimeByResource(:,m,r) = values;
    end
end

predColumnNames = {'PredA','PredB','PredC'};
predByModel = cell(nTasks,nModels);
codeIndex = containers.Map('KeyType','char','ValueType','double');
for i=1:nTasks, codeIndex(char(taskCode(i)))=i; end
for m = 1:nModels
    predColumn = string(T.(predColumnNames{m}));
    for i = 1:nTasks
        predByModel{i,m} = zeros(1,0);
        if ~taskPresent(i,m) || isVirtual(i), continue; end
        predText = strtrim(predColumn(i));
        if ismissing(predText) || strlength(predText)==0 || predText=="—" || predText=="-"
            continue;
        end
        predCodes = strtrim(split(predText,','));
        predIndices = zeros(1,0);
        for p = 1:numel(predCodes)
            key = char(predCodes(p));
            if isempty(key) || strcmp(key,'—') || strcmp(key,'-'), continue; end
            if ~isKey(codeIndex,key)
                error('%s gorevinin %s onculu Excel tablosunda bulunamadi.', ...
                    char(taskCode(i)),key);
            end
            j = codeIndex(key);
            if ~taskPresent(j,m)
                if isVirtual(j)
                    continue;
                end
                error('%s gorevi, %s modelinde bulunmayan %s gorevine oncul olarak tanimlanmis.', ...
                    key,modelNames{m},char(taskCode(i)));
            end
            if ~isVirtual(j), predIndices(end+1)=j; end %#ok<AGROW>
        end
        predByModel{i,m} = unique(predIndices);
    end
end

% Her modelin kaynak secenekleri ve oncelik agi ayri dogrulanir.
topoOrder = cell(1,nModels);
activeModels = any(taskPresent & ~isVirtual,1);
bestTaskTime = NaN(nTasks,nModels);
for m = 1:nModels
    active = find(taskPresent(:,m) & ~isVirtual);
    if isempty(active), continue; end
    for i = active'
        feasibleResources = find(isfinite(reshape(taskTimeByResource(i,m,:),1,3)));
        if isempty(feasibleResources)
            error('%s gorevinin %s modelinde yapilabilir kaynak ve sure secenegi yok.', ...
                char(taskCode(i)),modelNames{m});
        end
        bestTaskTime(i,m) = min(taskTimeByResource(i,m,feasibleResources));
    end
    topoOrder{m} = topologicalOrder(active,predByModel(:,m),taskCode,modelNames{m});
    fprintf('Oncelik agi kontrol edildi: Model %s | %d operasyon | dongu yok.\n', ...
        modelNames{m},numel(active));
end

% Sanal dugum G0 oncelik aginda tutulur, ancak istasyon/kaynak tuketmez.
% Her model-gorev ciftinin genleri korunur; ancak uc modelde ortak olan
% operasyonlar decoder sonrasinda ayni fiziksel istasyon/rota sirasina eslenir.
% Kaynak uygunlugu ve model bazli oncelik sutunlari Excel'den okunur.
minimumCycleTime = max(bestTaskTime(:),[],'omitnan');
if isempty(minimumCycleTime) || ~isfinite(minimumCycleTime) || minimumCycleTime<=0
    error('Pozitif sureli, atanabilir operasyon bulunamadi.');
end
% Guvenli istasyon ust siniri, toplam is yukunun en kisa gorev suresine
% bolunmesiyle bulunmaz; bu ifade istasyon alt sinirina benzer bir deger verir.
% Her modelde her operasyon ayri istasyona yerlestirilebileceginden, model
% basina operasyon sayisi hem L hem U tipi icin guvenli fiziksel istasyon ust
% siniridir. U tipinde K fiziksel istasyon iki rota kolunu da kapsar.
operationCountByModel = sum(taskPresent & ~isVirtual,1);
maxModelOperationCount = max(operationCountByModel(activeModels));
K = max(1,maxModelOperationCount);
fprintf('Tek operasyon cevrim alt siniri: %.2f sn (%.2f dk)\n',minimumCycleTime,minimumCycleTime/60);
fprintf('Guvenli fiziksel istasyon ust siniri: L/U=%d (model basina operasyon sayisina gore).\n',K);

psize = 20;
CR = 0.80;
MR = 0.20;
ABCTrialLimit = 50;
methodChoice=readChoice('Yontem secin: 1) GA  2) ABC: ',{'1','2'});
if strcmp(methodChoice,'1'), algorithmName='GA'; else, algorithmName='ABC'; end
layoutChoice=readChoice('Hat tipi secin: L) Lineer  U) U tipi: ',{'L','U'});
if layoutChoice=='L'
    layoutName='Lineer'; K=max(1,maxModelOperationCount); maxPosition=K;
else
    layoutName='U tipi'; K=max(1,maxModelOperationCount); maxPosition=2*K;
end
MaxIter = readPositiveInteger('Her asama icin toplam iterasyon sayisi?: ');
stagnationLimit = min(MaxIter,max(550,min(500,ceil(0.10*MaxIter))));
checkpointInterval = 5000;
batchStamp = datestr(now,'yyyymmdd_HHMMSS');
showChoice = readChoice('Her iterasyon gosterilsin mi? (E/H): ',{'E','H'});
showEachIteration = strcmp(showChoice,'E');
rng('shuffle');
runNumber=1; repeatNo=1; runSeed=randi(2^31-1); rng(runSeed,'twister');
fprintf('Tek deney: %s | %s | tohum %d.\n',algorithmName,layoutName,runSeed);
fprintf('Her asamada %d iterasyonda bir Excel kontrol noktasi kaydedilecek.\n',checkpointInterval);
fprintf('Not: Ortak operasyonlar A/B/C icin ayni istasyon ve uygun ortak kaynak turunu kullanir; modele ozgu gorevler model bazinda atanir. Paketleme adimi kullanilmaz.\n');
fprintf('HRC secenegi bir insan ve bir cobotu ayni goreve birlikte atar.\n');

% Genler: her model-gorev ciftine bir rota pozisyonu ve kaynak secenegi.
geneIndex = zeros(nTasks,nModels);
geneTask = zeros(1,0);
geneModel = zeros(1,0);
for m=1:nModels
    for i=1:nTasks
        if taskPresent(i,m) && ~isVirtual(i)
            geneIndex(i,m)=numel(geneTask)+1;
            geneTask(end+1)=i; %#ok<AGROW>
            geneModel(end+1)=m; %#ok<AGROW>
        end
    end
end
nGenes=numel(geneTask);
if nGenes==0, error('Atama yapilacak gen bulunamadi.'); end
ctx=struct();
ctx.dataDir=dataDir; ctx.T=T; ctx.taskPresent=taskPresent; ctx.isVirtual=isVirtual;
ctx.taskCode=taskCode; ctx.taskName=taskName; ctx.taskGroup=taskGroup;
ctx.modelNames=modelNames; ctx.predColumnNames=predColumnNames; ctx.geneIndex=geneIndex;
ctx.geneTask=geneTask; ctx.geneModel=geneModel; ctx.topoOrder=topoOrder;
ctx.predByModel=predByModel; ctx.timeData=taskTimeByResource;
ctx.K=K;
fprintf('\nDeney 1/1: %s | %s | tohum %d\n',algorithmName,layoutName,runSeed);

%% Baslangic populasyonu
popPosition=zeros(psize,nGenes);
popResource=zeros(psize,nGenes);
popFitness=zeros(psize,1);
initialMetrics=cell(psize,1);
initialSeeds=zeros(psize,5);
for p=1:psize
    [popPosition(p,:),popResource(p,:)]=randomSolution(nTasks,nModels,nGenes,geneIndex, ...
        geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
        taskTimeByResource,maxPosition,K,layoutChoice,K,false,Inf);
    [decodedPosition,decodedResource]=repairSolution(popPosition(p,:),popResource(p,:), ...
        geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
        taskTimeByResource,maxPosition,K,layoutChoice,K,false,Inf);
    popResource(p,:)=decodedResource;
    [popFitness(p),initialMetrics{p}]=evaluateSolution(decodedPosition,popResource(p,:), ...
        geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
        taskTimeByResource,K,layoutChoice,1,Inf);
    initialSeeds(p,:)=[initialMetrics{p}.cycle,initialMetrics{p}.operators, ...
        initialMetrics{p}.stations,popFitness(p),p];
    if mod(p,5)==0 || p==psize
        fprintf('Baslangic populasyonu: %d/%d cozum hazirlandi.\n',p,psize);
    end
end
[~,bestInitialIdx]=min(popFitness);
initialCycles=initialSeeds(:,1);
fprintf('\nBaslangic populasyonu ozeti (%d cozum):\n',psize);
fprintf('En iyi: %.2f sn | Kaynak sayisi: %d | Dolu istasyon: %d\n', ...
    min(initialCycles),initialSeeds(bestInitialIdx,2),initialSeeds(bestInitialIdx,3));
fprintf('Ortanca: %.2f sn | En kotu: %.2f sn\n',median(initialCycles),max(initialCycles));

%% 1. asama: ortak model cevrim suresini kucult; esitlikte kaynak sayisini azalt
history1=zeros(0,6); completed1=0;
while completed1<MaxIter
    chunkIter=min(checkpointInterval,MaxIter-completed1);
    if strcmp(algorithmName,'GA')
        [popPosition,popResource,popFitness,bestPosition,bestResource,bestFitness, ...
            chunkHistory,chunkCompleted,bestPriority]=runGA(popPosition,popResource,popFitness,chunkIter, ...
            stagnationLimit,CR,MR,3,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
            topoOrder,predByModel,taskTimeByResource,maxPosition,K,layoutChoice, ...
            1,Inf,showEachIteration,'1. asama',completed1,MaxIter,K,false);
    else
        [popPosition,popResource,popFitness,bestPosition,bestResource,bestFitness, ...
            chunkHistory,chunkCompleted,bestPriority]=runABC(popPosition,popResource,popFitness,chunkIter, ...
            stagnationLimit,ABCTrialLimit,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
            topoOrder,predByModel,taskTimeByResource,maxPosition,K,layoutChoice, ...
            1,Inf,showEachIteration,'1. asama',completed1,MaxIter,K,false);
    end
    if chunkCompleted==0, error('1. asamada iterasyon tamamlanmadi.'); end
    history1=[history1;chunkHistory]; %#ok<AGROW>
    completed1=completed1+chunkCompleted;
    [~,stage1Metrics]=evaluateSolution(bestPosition,bestResource,geneIndex,geneTask,geneModel, ...
        taskPresent,isVirtual,topoOrder,predByModel,taskTimeByResource,K,layoutChoice,1,Inf);
    writeBatchCheckpoint(ctx,algorithmName,layoutChoice,layoutName,repeatNo,runNumber, ...
        runSeed,batchStamp,bestPosition,bestResource,completed1,0,stage1Metrics.cycle, ...
        false,initialSeeds,history1,zeros(0,6),'Asama1',completed1,0,zeros(0,6),cycleTolerance);
    if chunkCompleted<chunkIter
        fprintf('1. asama durgunluk nedeniyle %d iterasyonda sonlandirildi.\n',completed1);
        break;
    end
end
[~,stage1Metrics]=evaluateSolution(bestPosition,bestResource,geneIndex,geneTask,geneModel, ...
    taskPresent,isVirtual,topoOrder,predByModel,taskTimeByResource,K,layoutChoice,1,Inf);
fprintf('\n1. asama tamamlandi: cevrim=%.2f sn | kaynak=%d | dolu istasyon=%d\n', ...
    stage1Metrics.cycle,stage1Metrics.operators,stage1Metrics.stations);
cycleLimit=stage1Metrics.cycle*(1+cycleTolerance);
fprintf('2. ve 3. asama cevrim siniri: %.2f sn (%.1f%% tolerans)\n',cycleLimit,100*cycleTolerance);

stage2Ran=true;
history2=zeros(0,6);
completed2=0;
bestPosition=compactPositionGenes(bestPosition,K,layoutChoice);
stage1BestPosition=bestPosition;
stage1BestResource=bestResource;
stage1BestPriority=bestPriority;
stage2BestCap=stage1Metrics.stations;
stage2BestPosition=stage1BestPosition;
stage2BestResource=stage1BestResource;
stage2BestPriority=stage1BestPriority;
[stage2BestFitness,stage2BestMetrics]=evaluateSolution(stage2BestPosition, ...
    stage2BestResource,geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder, ...
    predByModel,taskTimeByResource,K,layoutChoice,2,cycleLimit);
minWorkBound=max(1,ceil(max(sum(bestTaskTime,1,'omitnan'))/(2*cycleLimit)));
% Her denemede yalnizca bir istasyon azalt. Bir sinirda uygun cozum bulunamazsa
% bunun matematiksel olarak imkansiz oldugu varsayilmaz; kalan iterasyon butcesi
% cesitlendirilmis yeniden baslatmalarla ayni sinirda kullanilir.
capStep=1;
iterPerCap=max(50,min(250,ceil(MaxIter/8)));
fprintf('\n2. asama decoder aramasi basladi: cevrim siniri %.2f sn | ilk istasyon siniri %d | alt sinir %d.\n', ...
    cycleLimit,stage2BestCap-1,minWorkBound);
while completed2<MaxIter && stage2BestCap>minWorkBound
    stationCap=max(minWorkBound,stage2BestCap-capStep);
    if stationCap>=stage2BestCap, break; end
    fprintf('\nDecoder denemesi: istasyon siniri=%d | sabit cevrim<=%.2f sn\n', ...
        stationCap,cycleLimit);
    % Her aday istasyon siniri icin kromozomdaki oncelik tercihleri decoder ile
    % oncelik-uyumlu istasyon/kaynak atamasina cevrilir.
    for p=1:psize
        if p==1
            seedPosition=stage2BestPriority; seedResource=stage2BestResource;
        else
            seedPosition=popPosition(p,:); seedResource=popResource(p,:);
        end
        [decodedPosition,popResource(p,:)]=repairSolution(seedPosition,seedResource, ...
            geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
            taskTimeByResource,maxPosition,K,layoutChoice,stationCap,true,cycleLimit);
        popPosition(p,:)=seedPosition;
        [popFitness(p),~]=evaluateSolution(decodedPosition,popResource(p,:),geneIndex, ...
            geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
            taskTimeByResource,K,layoutChoice,2,cycleLimit);
    end
    chunkIter=min([iterPerCap,MaxIter-completed2]);
    if strcmp(algorithmName,'GA')
        [popPosition,popResource,popFitness,bestPosition,bestResource,bestFitness, ...
            chunkHistory,chunkCompleted,bestPriority]=runGA(popPosition,popResource,popFitness,chunkIter, ...
            stagnationLimit,CR,MR,3,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
            topoOrder,predByModel,taskTimeByResource,maxPosition,K,layoutChoice, ...
            2,cycleLimit,showEachIteration,'2. asama',completed2,MaxIter, ...
            stationCap,true);
    else
        [popPosition,popResource,popFitness,bestPosition,bestResource,bestFitness, ...
            chunkHistory,chunkCompleted,bestPriority]=runABC(popPosition,popResource,popFitness,chunkIter, ...
            stagnationLimit,ABCTrialLimit,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
            topoOrder,predByModel,taskTimeByResource,maxPosition,K,layoutChoice, ...
            2,cycleLimit,showEachIteration,'2. asama',completed2,MaxIter, ...
            stationCap,true);
    end
    if chunkCompleted==0, break; end
    history2=[history2;chunkHistory]; %#ok<AGROW>
    completed2=completed2+chunkCompleted;
    [candidateFitness,candidateMetrics]=evaluateSolution(bestPosition,bestResource, ...
        geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
        taskTimeByResource,K,layoutChoice,2,cycleLimit);
    feasible=candidateMetrics.violations==0 && ...
        candidateMetrics.cycle<=cycleLimit+1e-8 && ...
        candidateMetrics.stations<stage2BestCap && candidateFitness<stage2BestFitness;
    if feasible
        stage2BestFitness=candidateFitness;
        stage2BestMetrics=candidateMetrics;
        stage2BestPosition=bestPosition;
        stage2BestResource=bestResource;
        stage2BestPriority=bestPriority;
        stage2BestCap=stage2BestMetrics.stations;
        capStep=1;
        fprintf('Uygun iyilestirme: %d istasyon | %d kaynak konumu | cevrim %.2f sn.\n', ...
            stage2BestMetrics.stations,stage2BestMetrics.operators,stage2BestMetrics.cycle);
    else
        fprintf('Bu denemede cevrim sinirini saglayan iyilestirme bulunamadi; ayni %d istasyon sinirinda yeni populasyon deneniyor.\n',stationCap);
        % Birebir ayni GA popülasyonundan devam etmek erken durgunluga yol
        % acabilecegi icin elit disindaki bireyleri yeni oncelik anahtarlariyla
        % yeniden kur. Birinci asamanin sonucu stage2Best* icinde korunur.
        for p=2:psize
            [popPosition(p,:),popResource(p,:)]=randomSolution(nTasks,nModels,nGenes, ...
                geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
                taskTimeByResource,maxPosition,K,layoutChoice,stationCap,true,cycleLimit);
            [decodedPosition,popResource(p,:)]=repairSolution(popPosition(p,:),popResource(p,:), ...
                geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
                taskTimeByResource,maxPosition,K,layoutChoice,stationCap,true,cycleLimit);
            [popFitness(p),~]=evaluateSolution(decodedPosition,popResource(p,:), ...
                geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
                taskTimeByResource,K,layoutChoice,2,cycleLimit);
        end
    end
    % Her istasyon-kapasitesi denemesi icin aday cevrimleri degil, o ana kadar
    % bulunan en iyi uygun 2. asama cozumunu yakinsama kaydina yaz.
    if chunkCompleted>0
        history2(end-chunkCompleted+1:end,2:6)=repmat([stage2BestMetrics.cycle, ...
            stage2BestMetrics.operators,stage2BestMetrics.stations,stage2BestFitness,1], ...
            chunkCompleted,1);
    end
    bestPosition=stage2BestPosition;
    bestResource=stage2BestResource;
    bestFitness=stage2BestFitness;
    writeBatchCheckpoint(ctx,algorithmName,layoutChoice,layoutName,repeatNo,runNumber, ...
        runSeed,batchStamp,bestPosition,bestResource,completed1,completed2, ...
        stage1Metrics.cycle,true,initialSeeds,history1,history2,'Asama2',completed2,0,zeros(0,6),cycleTolerance);
    if chunkCompleted<chunkIter
        fprintf('2. asama bu sinirda durgunluga ulasti; ayni istasyon siniri icin yeni baslangic kurulacak.\n');
    end
end
bestPosition=stage2BestPosition;
bestResource=stage2BestResource;
fprintf('\n2. asama tamamlandi: en iyi istasyon=%d | kaynak konumu=%d | cevrim=%.2f sn | toplam iterasyon=%d\n', ...
    stage2BestMetrics.stations,stage2BestMetrics.operators,stage2BestMetrics.cycle,completed2);

%% 3. asama: cevrim ve istasyon sinirlarini koruyarak kaynak sayisini kucult
history3=zeros(0,6); completed3=0;
stage3BestPosition=stage2BestPosition;
stage3BestResource=stage2BestResource;
stage3BestPriority=stage2BestPriority;
[stage3BestFitness,stage3BestMetrics]=evaluateSolution(stage3BestPosition, ...
    stage3BestResource,geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder, ...
    predByModel,taskTimeByResource,K,layoutChoice,3,cycleLimit);
stage3StationCap=stage2BestMetrics.stations;
fprintf('\n3. asama kaynak azaltma aramasi: cevrim<=%.2f sn | istasyon<=%d | baslangic kaynak=%d.\n', ...
    cycleLimit,stage3StationCap,stage3BestMetrics.operators);
for p=1:psize
    if p==1
        popPosition(p,:)=stage3BestPriority;
        popResource(p,:)=stage3BestResource;
    else
        seedPosition=popPosition(p,:);
        [decodedPosition,popResource(p,:)]=repairSolution(seedPosition,popResource(p,:), ...
            geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
            taskTimeByResource,maxPosition,K,layoutChoice,stage3StationCap,true,cycleLimit);
        popPosition(p,:)=seedPosition;
        [popFitness(p),~]=evaluateSolution(decodedPosition,popResource(p,:),geneIndex, ...
            geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
            taskTimeByResource,K,layoutChoice,3,cycleLimit);
        continue;
    end
    if p==1
        [popFitness(p),~]=evaluateSolution(stage3BestPosition,popResource(p,:),geneIndex, ...
            geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
            taskTimeByResource,K,layoutChoice,3,cycleLimit);
    end
end
while completed3<MaxIter
    chunkIter=min(checkpointInterval,MaxIter-completed3);
    popPosition(1,:)=stage3BestPriority;
    popResource(1,:)=stage3BestResource;
    [popFitness(1),~]=evaluateSolution(stage3BestPosition,popResource(1,:),geneIndex, ...
        geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
        taskTimeByResource,K,layoutChoice,3,cycleLimit);
    if strcmp(algorithmName,'GA')
        [popPosition,popResource,popFitness,bestPosition,bestResource,bestFitness, ...
            chunkHistory,chunkCompleted,bestPriority]=runGA(popPosition,popResource,popFitness,chunkIter, ...
            stagnationLimit,CR,MR,3,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
            topoOrder,predByModel,taskTimeByResource,maxPosition,K,layoutChoice, ...
            3,cycleLimit,showEachIteration,'3. asama',completed3,MaxIter, ...
            stage3StationCap,true);
    else
        [popPosition,popResource,popFitness,bestPosition,bestResource,bestFitness, ...
            chunkHistory,chunkCompleted,bestPriority]=runABC(popPosition,popResource,popFitness,chunkIter, ...
            stagnationLimit,ABCTrialLimit,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
            topoOrder,predByModel,taskTimeByResource,maxPosition,K,layoutChoice, ...
            3,cycleLimit,showEachIteration,'3. asama',completed3,MaxIter, ...
            stage3StationCap,true);
    end
    if chunkCompleted==0, break; end
    history3=[history3;chunkHistory]; %#ok<AGROW>
    completed3=completed3+chunkCompleted;
    [bestPosition,bestResource,bestFitness]=reduceResourceSlots(bestPosition,bestResource, ...
        bestFitness,geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder, ...
        predByModel,taskTimeByResource,K,layoutChoice,3,cycleLimit);
    [candidateFitness,candidateMetrics]=evaluateSolution(bestPosition,bestResource, ...
        geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
        taskTimeByResource,K,layoutChoice,3,cycleLimit);
    feasible=candidateMetrics.violations==0 && ...
        candidateMetrics.cycle<=cycleLimit+1e-8 && ...
        candidateMetrics.stations<=stage3StationCap && ...
        candidateFitness<stage3BestFitness-1e-10;
    if feasible
        stage3BestFitness=candidateFitness;
        stage3BestMetrics=candidateMetrics;
        stage3BestPosition=bestPosition;
        stage3BestResource=bestResource;
        stage3BestPriority=bestPriority;
        if ~isempty(history3)
            history3(end,2:6)=[candidateMetrics.cycle,candidateMetrics.operators, ...
                candidateMetrics.stations,candidateFitness,1];
        end
        fprintf('Kaynak iyilestirmesi: %d kaynak | %d istasyon | cevrim %.2f sn.\n', ...
            stage3BestMetrics.operators,stage3BestMetrics.stations,stage3BestMetrics.cycle);
    end
    % Yakinsama kaydinda mevcut istasyon sinirinda olusmus uygunsuz adaylar
    % degil, 3. asamanin en iyi uygun cozumunun degerleri tutulur.
    if chunkCompleted>0
        history3(end-chunkCompleted+1:end,2:6)=repmat([stage3BestMetrics.cycle, ...
            stage3BestMetrics.operators,stage3BestMetrics.stations,stage3BestFitness,1], ...
            chunkCompleted,1);
    end
    writeBatchCheckpoint(ctx,algorithmName,layoutChoice,layoutName,repeatNo,runNumber, ...
        runSeed,batchStamp,stage3BestPosition,stage3BestResource,completed1,completed2, ...
        stage1Metrics.cycle,true,initialSeeds,history1,history2,'Asama3',completed3, ...
        completed3,history3,cycleTolerance);
    if chunkCompleted<chunkIter
        fprintf('3. asama durgunluk nedeniyle %d iterasyonda sonlandi.\n',completed3);
        break;
    end
end
bestPosition=stage3BestPosition;
bestResource=stage3BestResource;
fprintf('3. asama tamamlandi: kaynak=%d | istasyon=%d | cevrim=%.2f sn | iterasyon=%d\n', ...
    stage3BestMetrics.operators,stage3BestMetrics.stations,stage3BestMetrics.cycle,completed3);

[~,metrics,stationCycle,humanLoads,cobotLoads,stationFlags,station,resource,timeSelected] = ...
    evaluateSolution(bestPosition,bestResource,geneIndex,geneTask,geneModel,taskPresent, ...
    isVirtual,topoOrder,predByModel,taskTimeByResource,K,layoutChoice,1,Inf);
if metrics.violations>0
    error('Son atamada %d oncelik ihlali var; gecerli sonuc raporlanmadi.',metrics.violations);
end
if metrics.cycle>cycleLimit+1e-8
    warning('Son atama cevrim sinirini koruyamadi. Birinci asama cozumune geri donuluyor.');
    bestPosition=stage1BestPosition;
    bestResource=stage1BestResource;
    [~,metrics,stationCycle,humanLoads,cobotLoads,stationFlags,station,resource,timeSelected] = ...
        evaluateSolution(bestPosition,bestResource,geneIndex,geneTask,geneModel,taskPresent, ...
        isVirtual,topoOrder,predByModel,taskTimeByResource,K,layoutChoice,1,Inf);
end
bestPosition=compactPositionGenes(bestPosition,K,layoutChoice);
[~,metrics,stationCycle,humanLoads,cobotLoads,stationFlags,station,resource,timeSelected] = ...
    evaluateSolution(bestPosition,bestResource,geneIndex,geneTask,geneModel,taskPresent, ...
    isVirtual,topoOrder,predByModel,taskTimeByResource,K,layoutChoice,1,Inf);
assignedStations=unique(abs(station(timeSelected>0 & station~=0)));
if numel(assignedStations)~=metrics.stations || max(assignedStations)>metrics.stations
    error(['Istasyon atamasi ve ozet sayisi tutarsiz: dolu=%d, atamalardaki benzersiz=%d, ' ...
        'en buyuk istasyon etiketi=%d. Sonuc dosyasi yazilmadi.'], ...
        metrics.stations,numel(assignedStations),max(assignedStations));
end

%% Sonuc ekrana ve Excel'e yazilir
fprintf('\n--- Endustri 5.0 %s sonucu | %s ---\n',algorithmName,layoutName);
fprintf('Iterasyonlar: 1. asama=%d | 2. asama=%d | 3. asama=%d | K ust siniri=%d | Dolu istasyon=%d\n', ...
    completed1,completed2,completed3,K,metrics.stations);
fprintf('En kotu model cevrimi: %.2f sn (%.2f dk) | Toplam kaynak pozisyonu: %d | Oncelik ihlali: %d\n', ...
    metrics.cycle,metrics.cycle/60,metrics.operators,metrics.violations);
for m=1:nModels
    if activeModels(m)
        fprintf(['Model %s: cevrim %.2f sn | istasyon %d | insan %d | cobot %d | ' ...
            'kaynak kullanimi %.2f%% | hat etkinligi %.2f%%\n'], ...
            modelNames{m},metrics.cycleByModel(m),metrics.stationsByModel(m), ...
            metrics.humansByModel(m),metrics.cobotsByModel(m),metrics.efficiencyByModel(m), ...
            metrics.lineEfficiencyByModel(m));
    end
end

resultFile=writeBatchCheckpoint(ctx,algorithmName,layoutChoice,layoutName,repeatNo, ...
    runNumber,runSeed,batchStamp,bestPosition,bestResource,completed1,completed2, ...
    stage1Metrics.cycle,true,initialSeeds,history1,history2,'Final',MaxIter, ...
    completed3,history3,cycleTolerance);
fprintf('Nihai deney sonuclari kaydedildi: %s\n',resultFile);

fig=figure('Visible','off');
plot(history1(:,1),history1(:,2),'LineWidth',1.3); hold on;
if ~isempty(history2), plot(history2(:,1),history2(:,2),'LineWidth',1.3); end
if ~isempty(history3), plot(history3(:,1),history3(:,2),'LineWidth',1.3); end
xlabel('Iterasyon'); ylabel('En iyi uygun cozumun cevrim suresi (sn)');
title(sprintf('Endustri 5.0 %s yakinsama - %s',algorithmName,layoutName));
legendEntries={'1. asama'};
if ~isempty(history2), legendEntries{end+1}='2. asama'; end
if ~isempty(history3), legendEntries{end+1}='3. asama'; end
legend(legendEntries,'Location','best'); grid on;
saveas(fig,fullfile(dataDir,sprintf('GA_ABC_5.0_%s_%s_R%d_yakinsama_%s.png', ...
    algorithmName,layoutChoice,repeatNo,batchStamp)));
close(fig);
end

function resultFile=writeBatchCheckpoint(ctx,method,layout,layoutName,repeatNo,runNumber, ...
    runSeed,batchStamp,bestPosition,bestResource,completed1,completed2,stage1Cycle, ...
    stage2Ran,initialSeeds,history1,history2,phaseName,checkpointIteration, ...
    completed3,history3,cycleTolerance)
snapshotPosition=compactPositionGenes(bestPosition,ctx.K,layout);
[~,metrics,stationCycle,humanLoads,cobotLoads,stationFlags,station,resource,timeSelected]= ...
    evaluateSolution(snapshotPosition,bestResource,ctx.geneIndex,ctx.geneTask,ctx.geneModel, ...
    ctx.taskPresent,ctx.isVirtual,ctx.topoOrder,ctx.predByModel,ctx.timeData, ...
    ctx.K,layout,1,Inf);
if metrics.violations~=0
    error('Deney %d kontrol noktasinda %d oncelik ihlali var; Excel kaydi yapilmadi.', ...
        runNumber,metrics.violations);
end
assigned=unique(abs(station(timeSelected>0 & station~=0)));
if numel(assigned)~=metrics.stations || max(assigned)>metrics.stations
    error('Deney %d kontrol noktasinda istasyon ozeti ile atamalar tutarsiz.',runNumber);
end

summaryTable=makeSummaryTable(method,layoutName,completed1,completed2,completed3,ctx.K, ...
    metrics,stage2Ran,stage1Cycle,cycleTolerance);
metaMetric=["DeneyNo";"Tekrar";"RNGTohumu";"KayitAsamasi";"KayitIterasyonu"];
metaValue=[string(runNumber);string(repeatNo);string(runSeed);string(phaseName); ...
    string(checkpointIteration)];
metaUnit=["adet";"adet";"tohum";"";"iterasyon"];
summaryTable=[summaryTable;table(metaMetric,metaValue,metaUnit, ...
    'VariableNames',{'Metric','Value','Unit'})];
assignmentTable=makeAssignmentTable(ctx.T,ctx.taskPresent,ctx.isVirtual,ctx.taskCode, ...
    ctx.taskName,ctx.taskGroup,ctx.modelNames,station,resource,timeSelected,ctx.predColumnNames);
stationTable=makeStationTable(ctx.modelNames,stationCycle,humanLoads,cobotLoads, ...
    stationFlags,station,ctx.taskCode,ctx.taskPresent,ctx.isVirtual,timeSelected);
initialTable=array2table(initialSeeds,'VariableNames', ...
    {'WorstCycle_s','ResourcePositions','OccupiedStations','Fitness','Solution'});
historyTable=[makeHistoryTable(history1,'1. asama');makeHistoryTable(history2,'2. asama'); ...
    makeHistoryTable(history3,'3. asama')];
fileName=sprintf('GA_ABC_5.0_%s_%s_R%d_%s_%05d_%s.xlsx',method,layout, ...
    repeatNo,phaseName,checkpointIteration,batchStamp);
resultFile=fullfile(ctx.dataDir,fileName);
writetable(summaryTable,resultFile,'Sheet','Ozet');
writetable(assignmentTable,resultFile,'Sheet','Atamalar');
writetable(stationTable,resultFile,'Sheet','IstasyonYukleri');
writetable(initialTable,resultFile,'Sheet','BaslangicPopulasyonu');
writetable(historyTable,resultFile,'Sheet','Yakinsama');
fprintf('Kontrol noktasi kaydedildi: %s\n',resultFile);
end

function choice=readChoice(prompt,allowed)
choice=upper(strtrim(input(prompt,'s')));
while ~any(strcmp(choice,allowed))
    choice=upper(strtrim(input(sprintf('Gecerli secenekler: %s. Tekrar girin: ',strjoin(allowed,'/')),'s')));
end
end

function value=readPositiveInteger(prompt)
value=str2double(input(prompt,'s'));
while ~isfinite(value)||value<1||fix(value)~=value
    value=str2double(input('Pozitif bir tam sayi girin: ','s'));
end
end

function [dataDir,inputFile]=resolveInputFile(folderName,fileName)
home=getenv('USERPROFILE'); candidates={};
if ~isempty(home)
    candidates{end+1}=fullfile(home,'OneDrive','Masaüstü',folderName); %#ok<AGROW>
    candidates{end+1}=fullfile(home,'OneDrive','Desktop',folderName); %#ok<AGROW>
end
candidates{end+1}=fullfile(pwd,folderName);
candidates{end+1}=fullfile(pwd,'OneDrive','Masaüstü',folderName);
candidates{end+1}=fullfile(pwd,'OneDrive','Desktop',folderName);
codeDir=fileparts(mfilename('fullpath'));
candidates{end+1}=fullfile(codeDir,folderName);
candidates{end+1}=codeDir;
dataDir=''; inputFile='';
for i=1:numel(candidates)
    candidateFile=fullfile(candidates{i},fileName);
    if isfile(candidateFile), dataDir=candidates{i}; inputFile=candidateFile; return; end
end
error(['Girdi Excel dosyasi bulunamadi. %s dosyasini GA_ABC_5.0_veri_sonuc ' ...
    'klasorune koyun. Denenen ilk konum: %s'],fileName,fullfile(candidates{1},fileName));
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

function order=topologicalOrder(active,predByModel,taskCode,modelName)
active=active(:)'; n=numel(active); order=zeros(1,n);
if n==0, return; end
isActive=false(numel(taskCode),1); isActive(active)=true;
indegree=zeros(numel(taskCode),1); successors=cell(numel(taskCode),1);
for t=active
    preds=predByModel{t};
    for p=preds
        if ~isActive(p)
            error('%s onculu %s modelinin aktif gorev listesinde yok.',char(taskCode(p)),modelName);
        end
        indegree(t)=indegree(t)+1;
        successors{p}(end+1)=t; %#ok<AGROW>
    end
end
ready=active(indegree(active)==0); k=0;
while ~isempty(ready)
    pick=randi(numel(ready)); t=ready(pick); ready(pick)=[];
    k=k+1; order(k)=t;
    for s=successors{t}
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
position=randi(maxPosition,1,nGenes); resource=ones(1,nGenes);
for g=1:nGenes
    t=geneTask(g); m=geneModel(g);
    allowed=find(isfinite(reshape(timeData(t,m,:),1,3)));
    resource(g)=allowed(randi(numel(allowed)));
end
end

function [position,resource]=repairSolution(position,resource,geneIndex,geneTask,geneModel, ...
    taskPresent,isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit)
priority=max(1,min(maxPosition,round(position)));
position=zeros(size(priority));
resource=round(resource);
stationCap=max(1,min(K,round(stationCap)));
if layout=='L'
    validRouteRanks=1:stationCap;
else
    validRouteRanks=unique([1:stationCap,2*K-stationCap+1:2*K]);
end
globalStationUsed=false(K,1); globalSourceUsed=false(K,2);
for m=1:numel(topoOrder)
    tasks=topoOrder{m}; done=false(size(taskPresent,1),1);
    pending=zeros(size(taskPresent,1),1); successors=cell(size(taskPresent,1),1);
    for t=tasks
        preds=predByModel{t,m}; preds=preds(~isVirtual(preds));
        pending(t)=numel(preds);
        for p=preds, successors{p}(end+1)=t; end %#ok<AGROW>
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
    humanReady=zeros(K,1); cobotReady=zeros(K,1);
    stationOfTask=zeros(size(taskPresent,1),1); finish=zeros(size(taskPresent,1),1);
    for step=1:numel(tasks)
        if isempty(ready)
            error('Model %s icin oncelik sirasinda uygun gorev bulunamadi.',char(string(m)));
        end
        readyGenes=arrayfun(@(t)geneIndex(t,m),ready);
        [~,ord]=sort(priority(readyGenes),'ascend');
        t=ready(ord(1)); g=geneIndex(t,m);

        allowed=find(isfinite(reshape(timeData(t,m,:),1,3)));
        if isempty(allowed), error('%s gorevi icin kullanilabilir kaynak yok.',char(geneTask(g))); end
        if ~ismember(resource(g),allowed)
            [~,fast]=min(reshape(timeData(t,m,allowed),1,[])); resource(g)=allowed(fast);
        end
        duration=timeData(t,m,resource(g)); earliest=1;
        predFinishByStation=zeros(K,1);
        for p=predByModel{t,m}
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
            if ~isequal(expandedCandidates,candidates)
                candidateSets{end+1}=expandedCandidates;
            end
        end
        bestRank=candidates(1); bestScore=Inf; bestResourceForTask=resource(g);
        bestCycleExcess=Inf;
        for pass=1:numel(candidateSets)
            % Uygun yerel istasyon bulunduysa aramayi genisletmeye gerek yok.
            if pass>1 && bestCycleExcess<=1e-8, break; end
            for rank=candidateSets{pass}
            if maxPosition>K && rank>K
                st=2*K-rank+1;
            else
                st=rank;
            end
            if st<1||st>K, continue; end
            predFinish=predFinishByStation(st);
            if autoSource, resourceOptions=allowed; else, resourceOptions=resource(g); end
            for resourceOption=resourceOptions
                duration=timeData(t,m,resourceOption);
                if resourceOption==1
                    taskFinish=max(predFinish,humanReady(st))+duration;
                    projectedHuman=taskFinish; projectedCobot=cobotReady(st);
                elseif resourceOption==2
                    taskFinish=max(predFinish,cobotReady(st))+duration;
                    projectedHuman=humanReady(st); projectedCobot=taskFinish;
                else
                    taskFinish=max([predFinish,humanReady(st),cobotReady(st)])+duration;
                    projectedHuman=taskFinish; projectedCobot=taskFinish;
                end
                projectedCycle=max(projectedHuman,projectedCobot);
                if autoSource
                    newStation=duration>0 && ~globalStationUsed(st);
                    newSources=0;
                    if duration>0
                        if (resourceOption==1||resourceOption==3)&&~globalSourceUsed(st,1), newSources=newSources+1; end
                        if (resourceOption==2||resourceOption==3)&&~globalSourceUsed(st,2), newSources=newSources+1; end
                    end
                    cycleExcess=max(0,projectedCycle-cycleLimit);
                    bestCycleExcess=min(bestCycleExcess,cycleExcess);
                    score=cycleExcess*1e9+double(newStation)*1e6+newSources*1e3+ ...
                        projectedCycle+1e-6*abs(rank-priority(g));
                else
                    score=projectedCycle+1e-6*abs(rank-priority(g));
                end
                if score<bestScore
                    bestScore=score; bestRank=rank; bestResourceForTask=resourceOption;
                end
            end
            end
        end
        position(g)=bestRank;
        resource(g)=bestResourceForTask;
        % Use the duration of the selected resource, not the final trial.
        duration=timeData(t,m,resource(g));
        if maxPosition>K && bestRank>K, st=2*K-bestRank+1; else, st=bestRank; end
        predFinish=predFinishByStation(st);
        if resource(g)==1
            finish(t)=max(predFinish,humanReady(st))+duration;
            humanReady(st)=finish(t);
        elseif resource(g)==2
            finish(t)=max(predFinish,cobotReady(st))+duration;
            cobotReady(st)=finish(t);
        else
            finish(t)=max([predFinish,humanReady(st),cobotReady(st)])+duration;
            humanReady(st)=finish(t); cobotReady(st)=finish(t);
        end
        if timeData(t,m,resource(g))>0
            globalStationUsed(st)=true;
            if resource(g)==1||resource(g)==3, globalSourceUsed(st,1)=true; end
            if resource(g)==2||resource(g)==3, globalSourceUsed(st,2)=true; end
        end
        stationOfTask(t)=st;
        done(t)=true;
        ready(ready==t)=[];
        for succ=successors{t}
            pending(succ)=pending(succ)-1;
            if pending(succ)==0, ready(end+1)=succ; end %#ok<AGROW>
        end
    end
end
% Ayni fiziksel karma-model hattindaki ortak operasyonlar, her modelde
% bagimsiz istasyonlara atanamaz. Ortak gorevlerin rota sirasini esitle ve
% bu degisiklikten etkilenebilecek ardil gorevleri oncelik sirasinda ileri tasi.
[position,resource]=synchronizeCommonAssignments(position,resource,geneIndex,geneTask, ...
    taskPresent,isVirtual,topoOrder,predByModel,validRouteRanks,timeData);
end

function [position,resource]=synchronizeCommonAssignments(position,resource,geneIndex, ...
    geneTask,taskPresent,isVirtual,topoOrder,predByModel,validRouteRanks,timeData)
% Ortak gorev kopyalari ayni istasyon/rota sirasina ve modellerin tumunde
% yapilabilir olan ayni kaynak turune atanir. Oncelik baglantilari monoton yayilir.
nGenes=numel(geneTask); nTasks=size(taskPresent,1); nModels=size(taskPresent,2);
successors=cell(nGenes,1); commonLinks=cell(nGenes,1);
for m=1:nModels
    for t=topoOrder{m}
        g=geneIndex(t,m);
        for p=predByModel{t,m}
            pg=geneIndex(p,m);
            if pg>0
                successors{pg}(end+1)=g; %#ok<AGROW>
            end
        end
    end
end
for t=1:nTasks
    if isVirtual(t)||~all(taskPresent(t,:)), continue; end
    genes=geneIndex(t,:);
    genes=genes(genes>0);
    if numel(genes)<2, continue; end
    commonResources=1:3;
    for m=1:nModels
        commonResources=intersect(commonResources, ...
            find(isfinite(reshape(timeData(t,m,:),1,3))));
    end
    if ~isempty(commonResources)
        votes=arrayfun(@(r)sum(round(resource(genes))==r),commonResources);
        preferred=commonResources(votes==max(votes));
        if numel(preferred)>1
            totalTime=zeros(size(preferred));
            for q=1:numel(preferred)
                for m=1:nModels
                    totalTime(q)=totalTime(q)+timeData(t,m,preferred(q));
                end
            end
            [~,q]=min(totalTime); preferred=preferred(q);
        end
        resource(genes)=preferred(1);
    end
    for q=2:numel(genes)
        commonLinks{genes(1)}(end+1)=genes(q); %#ok<AGROW>
        commonLinks{genes(q)}(end+1)=genes(1); %#ok<AGROW>
    end
end
queue=1:nGenes; head=1; inQueue=true(1,nGenes);
while head<=numel(queue)
    g=queue(head); head=head+1; inQueue(g)=false;
    % Esitlik baglantilari ayni rota sirasini butun model kopyalarina yayar.
    for q=commonLinks{g}
        if position(q)<position(g)
            position(q)=position(g);
            if ~inQueue(q), queue(end+1)=q; inQueue(q)=true; end %#ok<AGROW>
        end
    end
    % Oncelik baglantilari ardil gorevi gerekli en erken gecerli siraya tasir.
    for q=successors{g}
        if position(q)<position(g)
            next=find(validRouteRanks>=position(g),1,'first');
            if isempty(next), continue; end
            newRank=validRouteRanks(next);
            if position(q)<newRank
                position(q)=newRank;
                if ~inQueue(q), queue(end+1)=q; inQueue(q)=true; end %#ok<AGROW>
            end
        end
    end
end
end

function [fitness,metrics,stationCycle,humanLoads,cobotLoads,stationFlags,station,resource,timeSelected]= ...
    evaluateSolution(position,resourceGene,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
    topoOrder,predByModel,timeData,K,layout,stage,cycleLimit)
nTasks=size(taskPresent,1); nModels=size(taskPresent,2);
station=zeros(nTasks,nModels); resource=zeros(nTasks,nModels); timeSelected=NaN(nTasks,nModels);
for g=1:numel(geneTask)
    t=geneTask(g); m=geneModel(g); rank=round(position(g));
    if layout=='L'||rank<=K
        station(t,m)=rank;
    else
        station(t,m)=-(2*K-rank+1);
    end
    resource(t,m)=round(resourceGene(g));
    timeSelected(t,m)=timeData(t,m,resource(t,m));
end
stationCycle=zeros(K,nModels); humanLoads=zeros(K,nModels); cobotLoads=zeros(K,nModels);
stationFlags=false(K,nModels,2); violations=0;
% Ortak gorevlerin tek bir fiziksel hatta ayni istasyon/rota sirasinda
% bulunmasi gerekir; bu kosul saglanmiyorsa cozum uygun sayilmaz.
for t=1:nTasks
    if isVirtual(t)||~all(taskPresent(t,:)), continue; end
    genes=geneIndex(t,:);
    if any(genes<=0), continue; end
    taskRanks=round(position(genes));
    if any(taskRanks~=taskRanks(1))
        violations=violations+1;
    end
    taskResources=round(resourceGene(genes));
    if any(taskResources~=taskResources(1))
        violations=violations+1;
    end
end
for m=1:nModels
    for t=topoOrder{m}
        st=abs(station(t,m));
        if st<1||st>K, violations=violations+1; continue; end
        r=resource(t,m);
        duration=timeSelected(t,m);
        % Sifir sureli baglanti/gecis gorevleri oncelik aginda kalir ancak
        % fiziksel insan/cobot kaynagi veya istasyon yukü tuketmez.
        if duration>0
            if r==1||r==3, stationFlags(st,m,1)=true; end
            if r==2||r==3, stationFlags(st,m,2)=true; end
            if r==1, humanLoads(st,m)=humanLoads(st,m)+duration; end
            if r==2, cobotLoads(st,m)=cobotLoads(st,m)+duration; end
            if r==3
                humanLoads(st,m)=humanLoads(st,m)+duration;
                cobotLoads(st,m)=cobotLoads(st,m)+duration;
            end
        end
    end
    % Ayni istasyondaki insan, cobot ve HRC gorevlerini oncelige uygun olarak
    % en erken baslatir. Insan/cobot paralel calisir; HRC ikisini birlikte kullanir.
    finish=zeros(nTasks,1); humanReady=zeros(K,1); cobotReady=zeros(K,1);
    for t=topoOrder{m}
        st=abs(station(t,m)); r=resource(t,m);
        if st<1||st>K, continue; end
        predFinish=0;
        for p=predByModel{t,m}
            if abs(station(p,m))==st, predFinish=max(predFinish,finish(p)); end
        end
        if r==1
            start=max(predFinish,humanReady(st));
            finish(t)=start+timeSelected(t,m); humanReady(st)=finish(t);
        elseif r==2
            start=max(predFinish,cobotReady(st));
            finish(t)=start+timeSelected(t,m); cobotReady(st)=finish(t);
        else
            start=max([predFinish,humanReady(st),cobotReady(st)]);
            finish(t)=start+timeSelected(t,m);
            humanReady(st)=finish(t); cobotReady(st)=finish(t);
        end
    end
    stationCycle(:,m)=max([humanReady,cobotReady],[],2);
end
usedByModel=any(stationCycle>0,1);
cycleByModel=max(stationCycle,[],1);
cycleByModel(~usedByModel)=0;
active=any(taskPresent&~isVirtual,1);
if any(active), worstCycle=max(cycleByModel(active)); else, worstCycle=0; end
usedMask=any(stationCycle>0,2); usedStations=sum(usedMask);
humanUnion=any(stationFlags(:,:,1),2); cobotUnion=any(stationFlags(:,:,2),2);
operatorCount=sum(humanUnion)+sum(cobotUnion);
humansByModel=sum(stationFlags(:,:,1),1); cobotsByModel=sum(stationFlags(:,:,2),1);
stationsByModel=sum(stationCycle>0,1);
efficiency=zeros(1,nModels); lineEfficiency=zeros(1,nModels);
for m=1:nModels
    resourceWork=0; taskWork=0;
    for g=1:numel(geneTask)
        if geneModel(g)~=m, continue; end
        r=resourceGene(g); t=geneTask(g); val=timeData(t,m,r);
        taskWork=taskWork+val;
        if r==3, resourceWork=resourceWork+2*val; else, resourceWork=resourceWork+val; end
    end
    resourceSlots=humansByModel(m)+cobotsByModel(m);
    if active(m)&&worstCycle>0&&resourceSlots>0
        efficiency(m)=100*resourceWork/(worstCycle*resourceSlots);
    end
    % Hat etkinligi: operasyon is icerigi / (ortak fiziksel istasyon sayisi x ortak cevrim).
    % HRC gorevi istasyon is iceriginde bir kez sayilir; kaynak kullanimi ise iki kaynagi sayar.
    if active(m)&&worstCycle>0&&usedStations>0
        lineEfficiency(m)=100*taskWork/(worstCycle*usedStations);
    end
    for t=topoOrder{m}
        for p=predByModel{t,m}
            if routeRank(station(p,m),K,layout)>routeRank(station(t,m),K,layout)
                violations=violations+1;
            end
        end
    end
end
metrics=struct('cycle',worstCycle,'cycleByModel',cycleByModel,'operators',operatorCount, ...
    'stations',usedStations,'stationsByModel',stationsByModel,'humansByModel',humansByModel, ...
    'cobotsByModel',cobotsByModel,'efficiencyByModel',efficiency, ...
    'lineEfficiencyByModel',lineEfficiency,'violations',violations);
if stage==1
    fitness=worstCycle+1e-5*operatorCount+1e-7*usedStations;
elseif stage==2
    maxBalance=nModels*K;
    resourceWeight=maxBalance+1;
    stationWeight=(2*K+1)*resourceWeight+maxBalance+1;
    if worstCycle<=cycleLimit+1e-8
        balancePenalty=sum((stationCycle(:)/max(cycleLimit,eps)).^2);
        % Sabit cevrimde once hat etkinligini artiracak istasyon sayisi,
        % sonra kaynak sayisi, esitlikte yuk dagilimi iyilestirilir.
        fitness=usedStations*stationWeight+operatorCount*resourceWeight+balancePenalty;
    else
        maxSecondary=K*stationWeight+2*K*resourceWeight+maxBalance;
        fitness=maxSecondary+1+(worstCycle-cycleLimit)*(maxSecondary+1)*100;
    end
else
    % 3. asamada istasyon sayisi decoder siniriyle korunur; uygun cevrim
    % icinde once kaynak konumlari, esitlikte yuk dagilimi iyilestirilir.
    maxBalance=nModels*K;
    resourceWeight=maxBalance+1;
    maxSecondary=2*K*resourceWeight+maxBalance;
    if worstCycle<=cycleLimit+1e-8
        balancePenalty=sum((stationCycle(:)/max(cycleLimit,eps)).^2);
        fitness=operatorCount*resourceWeight+balancePenalty;
    else
        fitness=maxSecondary+1+(worstCycle-cycleLimit)*(maxSecondary+1)*100;
    end
end
if violations>0
    fitness=fitness+1e15*violations;
end
stationFlags=stationFlags;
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
psize=size(popP,1); history=zeros(maxIter,6); completed=0;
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
        [c1Decoded,c1r]=repairSolution(c1p,c1r,geneIndex,geneTask,geneModel,taskPresent, ...
            isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit);
        [newF(row),candidateMetrics,candidateStationCycle,~,~,~,candidateStation]= ...
            evaluateSolution(c1Decoded,c1r,geneIndex,geneTask,geneModel,taskPresent, ...
            isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit);
        % Birinci asamada arama hizini koru; ikinci asamada darboğaz tasimasini siklastir.
        doBottleneckSearch=stage==1 && mod(iterationOffset+it,50)==0;
        if doBottleneckSearch
            beforeRelocationFitness=newF(row);
            originalPriority=c1p; originalResource=c1r; originalDecoded=c1Decoded;
            [c1Decoded,c1r,newF(row)]=bottleneckBlockRelocation(c1Decoded,c1r,newF(row), ...
                candidateMetrics,candidateStationCycle,candidateStation,geneIndex,geneTask, ...
                geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit);
            if newF(row)<beforeRelocationFitness-1e-10
                relocatedPriority=encodePriorityFromStations(c1Decoded,geneIndex,topoOrder, ...
                    numel(geneTask),maxPosition);
                [encodedPosition,encodedResource]=repairSolution(relocatedPriority,c1r,geneIndex, ...
                    geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData, ...
                    maxPosition,K,layout,stationCap,autoSource,cycleLimit);
                [encodedFitness,encodedMetrics]=evaluateSolution(encodedPosition,encodedResource, ...
                    geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
                    timeData,K,layout,stage,cycleLimit);
                if encodedFitness<beforeRelocationFitness-1e-10 && encodedMetrics.violations==0
                    c1p=relocatedPriority; c1r=encodedResource;
                    c1Decoded=encodedPosition; newF(row)=encodedFitness;
                else
                    c1p=originalPriority; c1r=originalResource;
                    c1Decoded=originalDecoded; newF(row)=beforeRelocationFitness;
                end
            end
        end
        newP(row,:)=c1p; newR(row,:)=c1r; row=row+1;
        if row<=psize
            [c2p,c2r]=mutateSolution(c2p,c2r,MR,maxPosition,geneTask,geneModel,timeData);
            [c2Decoded,c2r]=repairSolution(c2p,c2r,geneIndex,geneTask,geneModel,taskPresent, ...
                isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit);
            [newF(row),candidateMetrics,candidateStationCycle,~,~,~,candidateStation]= ...
                evaluateSolution(c2Decoded,c2r,geneIndex,geneTask,geneModel,taskPresent, ...
                isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit);
            newP(row,:)=c2p; newR(row,:)=c2r; row=row+1;
        end
    end
    popP=newP; popR=newR; popF=newF;
    [iterBest,idx]=min(popF);
    if iterBest<bestF-1e-10
        bestF=iterBest; bestP=popP(idx,:); bestR=popR(idx,:); stale=0;
    else
        stale=stale+1;
    end
    [bestDecoded,bestDecodedResource]=repairSolution(bestP,bestR,geneIndex,geneTask,geneModel, ...
        taskPresent,isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap, ...
        autoSource,cycleLimit);
    [bestF,m]=evaluateSolution(bestDecoded,bestDecodedResource,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
        topoOrder,predByModel,timeData,K,layout,stage,cycleLimit);
    feasible=isFeasibleCandidate(m,stage,cycleLimit,stationCap);
    globalIter=iterationOffset+it;
    history(it,:)=[globalIter,m.cycle,m.operators,m.stations,bestF,double(feasible)]; completed=it;
    if showEach||mod(globalIter,displayEvery)==0||it==maxIter
        if stage==1
            fprintf('%s %d/%d | En iyi cevrim: %.2f sn | Kaynak: %d | Istasyon: %d/%d\n', ...
                label,globalIter,totalIterations,m.cycle,m.operators,m.stations,K);
        else
            fprintf('%s %d/%d | Cevrim: %.2f/%.2f sn | Kaynak: %d | Istasyon: %d/%d sinir\n', ...
                label,globalIter,totalIterations,m.cycle,cycleLimit,m.operators,m.stations,stationCap);
        end
    end
    if stale>=stagnationLimit
        fprintf('%s erken durdu: %d iterasyondur iyilesme yok.\n',label,stagnationLimit);
        break;
    end
end
history=history(1:completed,:);
bestPriority=bestP;
[bestP,bestR]=repairSolution(bestPriority,bestR,geneIndex,geneTask,geneModel,taskPresent, ...
    isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit);
[bestF,~]=evaluateSolution(bestP,bestR,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
    topoOrder,predByModel,timeData,K,layout,stage,cycleLimit);
end

function [popP,popR,popF,bestP,bestR,bestF,history,completed,bestPriority]=runABC(popP,popR,popF, ...
    maxIter,stagnationLimit,trialLimit,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
    topoOrder,predByModel,timeData,maxPosition,K,layout,stage,cycleLimit,showEach,label, ...
    iterationOffset,totalIterations,stationCap,autoSource)
psize=size(popP,1); nGenes=size(popP,2); trials=zeros(psize,1);
history=zeros(maxIter,6); completed=0;
[bestF,bestIdx]=min(popF); bestP=popP(bestIdx,:); bestR=popR(bestIdx,:); stale=0;
displayEvery=max(1,ceil(totalIterations/20));
for it=1:maxIter
    % Employed bees: her kaynak icin ayrik komsu cozum.
    for i=1:psize
        [candP,candR]=abcNeighbor(popP,popR,i,maxPosition,geneTask,geneModel,timeData);
        [candDecoded,candR]=repairSolution(candP,candR,geneIndex,geneTask,geneModel,taskPresent, ...
            isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit);
        [candF,candidateMetrics,candidateStationCycle,~,~,~,candidateStation]= ...
            evaluateSolution(candDecoded,candR,geneIndex,geneTask,geneModel,taskPresent, ...
            isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit);
        doBottleneckSearch=stage==1 && mod(iterationOffset+it,50)==0;
        if i==1 && doBottleneckSearch
            beforeRelocationFitness=candF;
            originalPriority=candP; originalResource=candR; originalDecoded=candDecoded;
            [candDecoded,candR,candF]=bottleneckBlockRelocation(candDecoded,candR,candF, ...
                candidateMetrics,candidateStationCycle,candidateStation,geneIndex,geneTask, ...
                geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit);
            if candF<beforeRelocationFitness-1e-10
                relocatedPriority=encodePriorityFromStations(candDecoded,geneIndex,topoOrder,nGenes,maxPosition);
                [encodedPosition,encodedResource]=repairSolution(relocatedPriority,candR,geneIndex, ...
                    geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel,timeData, ...
                    maxPosition,K,layout,stationCap,autoSource,cycleLimit);
                [encodedFitness,encodedMetrics]=evaluateSolution(encodedPosition,encodedResource, ...
                    geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
                    timeData,K,layout,stage,cycleLimit);
                if encodedFitness<beforeRelocationFitness-1e-10 && encodedMetrics.violations==0
                    candP=relocatedPriority; candR=encodedResource;
                    candDecoded=encodedPosition; candF=encodedFitness;
                else
                    candP=originalPriority; candR=originalResource;
                    candDecoded=originalDecoded; candF=beforeRelocationFitness;
                end
            end
        end
        if candF<popF(i), popP(i,:)=candP; popR(i,:)=candR; popF(i)=candF; trials(i)=0;
        else, trials(i)=trials(i)+1; end
    end
    scaled=max(popF)-popF; probability=(scaled+1e-9)/sum(scaled+1e-9);
    % Onlooker bees: fitness olasiligina gore kaynak secip komsuluk arar.
    for k=1:psize
        i=rouletteSelect(probability);
        [candP,candR]=abcNeighbor(popP,popR,i,maxPosition,geneTask,geneModel,timeData);
        [candDecoded,candR]=repairSolution(candP,candR,geneIndex,geneTask,geneModel,taskPresent, ...
            isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit);
        [candF,candidateMetrics,candidateStationCycle,~,~,~,candidateStation]= ...
            evaluateSolution(candDecoded,candR,geneIndex,geneTask,geneModel,taskPresent, ...
            isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit);
        if candF<popF(i), popP(i,:)=candP; popR(i,:)=candR; popF(i)=candF; trials(i)=0;
        else, trials(i)=trials(i)+1; end
    end
    % Scout bee: uzun sure gelismeyen kaynak rastgele uygun cozumle yenilenir.
    scouts=find(trials>=trialLimit);
    for i=scouts'
        [popP(i,:),popR(i,:)]=randomSolution(size(taskPresent,1),size(taskPresent,2),nGenes, ...
            geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
            timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit);
        [decodedPosition,decodedResource]=repairSolution(popP(i,:),popR(i,:),geneIndex,geneTask,geneModel, ...
            taskPresent,isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout, ...
            stationCap,autoSource,cycleLimit);
        popR(i,:)=decodedResource;
        [popF(i),~]=evaluateSolution(decodedPosition,popR(i,:),geneIndex,geneTask,geneModel, ...
            taskPresent,isVirtual,topoOrder,predByModel,timeData,K,layout,stage,cycleLimit);
        trials(i)=0;
    end
    [iterBest,idx]=min(popF);
    if iterBest<bestF-1e-10, bestF=iterBest; bestP=popP(idx,:); bestR=popR(idx,:); stale=0;
    else, stale=stale+1; end
    [bestDecoded,bestDecodedResource]=repairSolution(bestP,bestR,geneIndex,geneTask,geneModel, ...
        taskPresent,isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap, ...
        autoSource,cycleLimit);
    [bestF,m]=evaluateSolution(bestDecoded,bestDecodedResource,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
        topoOrder,predByModel,timeData,K,layout,stage,cycleLimit);
    feasible=isFeasibleCandidate(m,stage,cycleLimit,stationCap);
    globalIter=iterationOffset+it;
    history(it,:)=[globalIter,m.cycle,m.operators,m.stations,bestF,double(feasible)]; completed=it;
    if showEach||mod(globalIter,displayEvery)==0||it==maxIter
        if stage==1
            fprintf('ABC %s %d/%d | En iyi cevrim: %.2f sn | Kaynak: %d | Istasyon: %d/%d\n', ...
                label,globalIter,totalIterations,m.cycle,m.operators,m.stations,K);
        else
            fprintf('ABC %s %d/%d | Cevrim: %.2f/%.2f sn | Kaynak: %d | Istasyon: %d/%d sinir\n', ...
                label,globalIter,totalIterations,m.cycle,cycleLimit,m.operators,m.stations,stationCap);
        end
    end
    if stale>=stagnationLimit
        fprintf('%s erken durdu: %d iterasyondur iyilesme yok.\n',label,stagnationLimit);
        break;
    end
end
history=history(1:completed,:);
bestPriority=bestP;
[bestP,bestR]=repairSolution(bestPriority,bestR,geneIndex,geneTask,geneModel,taskPresent, ...
    isVirtual,topoOrder,predByModel,timeData,maxPosition,K,layout,stationCap,autoSource,cycleLimit);
[bestF,~]=evaluateSolution(bestP,bestR,geneIndex,geneTask,geneModel,taskPresent,isVirtual, ...
    topoOrder,predByModel,timeData,K,layout,stage,cycleLimit);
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
    preds=predByModel{t,m};
    for p=preds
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

% 1. asamada darboğazdaki uzun görevleri, öncelik ihlali oluşturmadan daha
% boş istasyonlara taşımayı dene. Ortak görev kopyaları birlikte taşınır.
if stage==1
    [~,baseMetrics,baseCycle,~,~,~,baseStation]=evaluateSolution(bestPosition,bestResource, ...
        geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder,predByModel, ...
        timeData,K,layout,stage,cycleLimit);
    active=find(baseMetrics.cycleByModel>0);
    if ~isempty(active)
        [~,ix]=max(baseMetrics.cycleByModel(active)); m=active(ix);
        [~,hotStation]=max(baseCycle(:,m));
        hotTasks=find(abs(baseStation(:,m))==hotStation & taskPresent(:,m) & ~isVirtual);
        durations=zeros(numel(hotTasks),1);
        for q=1:numel(hotTasks)
            t=hotTasks(q); g=geneIndex(t,m);
            if g>0, durations(q)=timeData(t,m,bestResource(g)); end
        end
        [~,taskOrder]=sort(durations,'descend');
        hotTasks=hotTasks(taskOrder(1:min(3,numel(taskOrder))));
        [~,destOrder]=sort(baseCycle(:,m),'ascend');
        destOrder=destOrder(destOrder~=hotStation);
        destOrder=destOrder(1:min(3,numel(destOrder)));
        for t=hotTasks(:)'
            g=geneIndex(t,m);
            if g<=0, continue; end
            taskGenes=geneIndex(t,:);
            if all(taskPresent(t,:)) && all(taskGenes>0)
                moveGenes=taskGenes;
            else
                moveGenes=g;
            end
            for dest=destOrder(:)'
                if layout=='L', targetRanks=dest;
                else, targetRanks=unique([dest,2*K-dest+1]); end
                for targetRank=targetRanks
                    if targetRank==round(bestPosition(g)), continue; end
                    trialPosition=bestPosition;
                    trialPosition(moveGenes)=targetRank;
                    [trialFitness,trialMetrics]=evaluateSolution(trialPosition,bestResource, ...
                        geneIndex,geneTask,geneModel,taskPresent,isVirtual,topoOrder, ...
                        predByModel,timeData,K,layout,stage,cycleLimit);
                    if trialMetrics.violations==0 && trialFitness<bestFitness-1e-10
                        bestFitness=trialFitness; bestPosition=trialPosition;
                    end
                end
            end
        end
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
        if g>0, taskDuration(q)=timeData(block(q),m,bestResource(g)); end
    end
    [~,taskOrder]=sort(taskDuration,'descend');
    taskOrder=taskOrder(1:min(4,numel(taskOrder)));
    [~,destOrder]=sort(baseStationCycle(:,m),'ascend');
    destOrder=destOrder(1:min(5,numel(destOrder)));
    for q=taskOrder(:)'
        t=block(q); g=geneIndex(t,m); if g<=0, continue; end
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

slotUse=zeros(K,2);
for g=1:numel(geneTask)
    t=geneTask(g); m=geneModel(g); r=round(bestResource(g));
    if timeData(t,m,r)<=0, continue; end
    st=abs(baseStation(t,m));
    if st<1||st>K, continue; end
    if r==1||r==3, slotUse(st,1)=slotUse(st,1)+1; end
    if r==2||r==3, slotUse(st,2)=slotUse(st,2)+1; end
end

candidateGenes=zeros(0,1); candidatePriority=zeros(0,1);
for g=1:numel(geneTask)
    t=geneTask(g); m=geneModel(g); r=round(bestResource(g));
    if timeData(t,m,r)<=0, continue; end
    st=abs(baseStation(t,m)); if st<1||st>K, continue; end
    allowed=find(isfinite(reshape(timeData(t,m,:),1,3)));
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
    allowed=find(isfinite(reshape(timeData(t,m,:),1,3)));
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
for g=1:numel(p)
    if rand<rate
        if rand<0.7, p(g)=randi(maxPosition);
        else, p(g)=max(1,min(maxPosition,p(g)+randi([-4,4]))); end
    end
    if rand<rate
        t=geneTask(g); m=geneModel(g);
        allowed=find(isfinite(reshape(timeData(t,m,:),1,3)));
        r(g)=allowed(randi(numel(allowed)));
    end
end
end

function [p,r]=abcNeighbor(popP,popR,i,maxPosition,geneTask,geneModel,timeData)
p=popP(i,:); r=popR(i,:); n=numel(p);
if n==0, return; end
j=randi(size(popP,1)); while j==i&&size(popP,1)>1, j=randi(size(popP,1)); end
nChange=max(1,ceil(0.05*n)); genes=randperm(n,min(nChange,n));
for g=genes
    if rand<0.55
        delta=sign(rand-0.5)*max(1,round(rand*abs(popP(i,g)-popP(j,g))));
        p(g)=max(1,min(maxPosition,round(p(g)+delta)));
    else
        p(g)=randi(maxPosition);
    end
    if rand<0.5, r(g)=popR(j,g);
    else
        t=geneTask(g); m=geneModel(g); allowed=find(isfinite(reshape(timeData(t,m,:),1,3)));
        r(g)=allowed(randi(numel(allowed)));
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

function T=makeSummaryTable(method,layout,it1,it2,it3,K,m,stage2,cycle1,cycleTolerance)
metric=["Yontem";"HatTipi";"TamamlananIterasyon1";"TamamlananIterasyon2"; ...
    "TamamlananIterasyon3";"IstasyonUstSiniriK"; ...
    "KullanilanIstasyon";"EnKotuCevrim_sn";"EnKotuCevrim_dk";"KaynakPozisyonu"; ...
    "ModelA_sn";"ModelB_sn";"ModelC_sn";"InsanA";"CobotA";"InsanB";"CobotB"; ...
    "InsanC";"CobotC";"KaynakKullanimiA_pct";"KaynakKullanimiB_pct"; ...
    "KaynakKullanimiC_pct";"HatEtkinligiA_pct";"HatEtkinligiB_pct"; ...
    "HatEtkinligiC_pct";"OncelikIhlali";"IkinciAsama";"BirinciAsamaCevrim_sn"; ...
    "CevrimToleransi_pct";"CevrimSiniri_sn"];
if stage2, stage2Label="Evet"; else, stage2Label="Hayir"; end
value=[string(method);string(layout);string(it1);string(it2);string(it3);string(K);string(m.stations); ...
    string(m.cycle);string(m.cycle/60);string(m.operators);string(m.cycleByModel(1)); ...
    string(m.cycleByModel(2));string(m.cycleByModel(3));string(m.humansByModel(1)); ...
    string(m.cobotsByModel(1));string(m.humansByModel(2));string(m.cobotsByModel(2)); ...
    string(m.humansByModel(3));string(m.cobotsByModel(3));string(m.efficiencyByModel(1)); ...
    string(m.efficiencyByModel(2));string(m.efficiencyByModel(3)); ...
    string(m.lineEfficiencyByModel(1));string(m.lineEfficiencyByModel(2)); ...
    string(m.lineEfficiencyByModel(3));string(m.violations);stage2Label;string(cycle1); ...
    string(100*cycleTolerance);string(cycle1*(1+cycleTolerance))];
unit=["";"";"iterasyon";"iterasyon";"iterasyon";"istasyon";"istasyon";"sn";"dk";"insan+cobot"; ...
    "sn";"sn";"sn";"insan";"cobot";"insan";"cobot";"insan";"cobot"; ...
    "%";"%";"%";"%";"%";"%";"adet";"E/H";"sn";"%";"sn"];
T=table(metric,value,unit,'VariableNames',{'Metric','Value','Unit'});
end

function T=makeAssignmentTable(inputTable,present,virtual,codes,names,groups,models, ...
    station,resource,timeSelected,predColumns)
rows=cell(0,10);
labels={'','Insan','Cobot','Insan-Cobot'};
for m=1:numel(models)
    predColumn=string(inputTable.(predColumns{m}));
    for i=1:numel(codes)
        if ~present(i,m)||virtual(i), continue; end
        if station(i,m)<0, side='Cikis'; else, side='Giris'; end
        pred=predColumn(i);
        if ismissing(pred)||pred=="—"||pred=="-", pred=""; end
        rows(end+1,:)={models{m},char(codes(i)),char(names(i)),char(groups(i)), ...
            abs(station(i,m)),side,resourceLabel(labels,resource(i,m),timeSelected(i,m)),timeSelected(i,m), ...
            char(string(inputTable.ModelScope(i))),char(pred)}; %#ok<AGROW>
    end
end
T=cell2table(rows,'VariableNames',{'Model','Code','TaskName','Group','Station','LineSide', ...
    'AssignedResource','ChosenTime_s','ModelScope','Predecessors'});
end

function label=resourceLabel(labels,resource,duration)
if duration<=0
    label='Kaynak yok (0 sn)';
else
    label=labels{resource+1};
end
end

function T=makeStationTable(models,stationCycle,humanLoads,cobotLoads,stationFlags, ...
    station,codes,present,virtual,timeSelected)
rows=cell(0,7);
for s=1:size(stationCycle,1)
    for m=1:numel(models)
        if stationCycle(s,m)<=0, continue; end
        ids=find(abs(station(:,m))==s & present(:,m) & ~virtual & timeSelected(:,m)>0);
        rows(end+1,:)={models{m},s,humanLoads(s,m),cobotLoads(s,m), ...
            stationCycle(s,m),sum(ids>0),strjoin(cellstr(codes(ids)),', ')}; %#ok<AGROW>
    end
end
T=cell2table(rows,'VariableNames',{'Model','Station','HumanLoad_s','CobotLoad_s', ...
    'StationCycle_s','TaskCount','TaskCodes'});
end

function T=makeHistoryTable(history,stageName)
if isempty(history)
    T=table(strings(0,1),zeros(0,1),zeros(0,1),zeros(0,1),zeros(0,1),zeros(0,1),false(0,1), ...
        'VariableNames',{'Stage','Iteration','IncumbentCycle_s','ResourcePositions', ...
        'OccupiedStations','Fitness','Feasible'});
else
    T=table(repmat(string(stageName),size(history,1),1),history(:,1),history(:,2), ...
        history(:,3),history(:,4),history(:,5),logical(history(:,6)),'VariableNames', ...
        {'Stage','Iteration','IncumbentCycle_s','ResourcePositions','OccupiedStations','Fitness','Feasible'});
end
end

function feasible=isFeasibleCandidate(metrics,stage,cycleLimit,stationCap)
feasible=metrics.violations==0 && metrics.stations<=stationCap;
if stage>1
    feasible=feasible && metrics.cycle<=cycleLimit+1e-8;
end
end

function priority=encodePriorityFromStations(position,geneIndex,topoOrder,nGenes,maxPosition)
% Yerel arama ile bulunan istasyon atamasini tekrar GA'nin oncelik anahtarina
% cevir. Cozum vektoru dogrudan oncelik kromozomuymus gibi kullanilmaz.
priority=ones(1,nGenes);
for m=1:numel(topoOrder)
    tasks=topoOrder{m};
    genes=geneIndex(tasks,m);
    valid=genes>0;
    tasks=tasks(valid); genes=genes(valid);
    if isempty(genes), continue; end
    route=round(position(genes));
    topoRank=(1:numel(genes))';
    [~,ord]=sortrows([route(:),topoRank],[1 2]);
    rankValues=(1:numel(genes))';
    priority(genes(ord))=min(maxPosition,rankValues);
end
end
