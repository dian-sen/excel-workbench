(function(root,factory){
    if(typeof module==="object"&&module.exports){module.exports=factory(require("./core.js"),require("./data-tools.js"),require("./blank.js"),require("./policy.js"));}
    else{root.ExcelWorkbenchPipeline=factory(root.ExcelWorkbenchCore,root.ExcelWorkbenchDataTools,root.ExcelWorkbenchBlank,root.ExcelWorkbenchPolicy);}
}(this,function(Core,DataTools,Blank,Policy){
    "use strict";
    function own(o,k){return Object.prototype.hasOwnProperty.call(o,k);}
    function copy(o){var r={},k;for(k in o){if(own(o,k)){r[k]=o[k];}}return r;}
    function s(v){return {type:"s",value:v===null||v===undefined?"":String(v),risk:"",format:{numFmtId:49,code:""}};}
    function n(v){return {type:"n",value:String(v),risk:""};}
    function value(c){return c&&c.value!==undefined?String(c.value):"";}
    function integer(v){return typeof v==="number"&&isFinite(v)&&Math.floor(v)===v;}
    function col(v){var r="",i=v+1;while(i>0){i-=1;r=String.fromCharCode(65+i%26)+r;i=Math.floor(i/26);}return r;}
    function name(kind){return kind==="dates"?"日期转换":kind==="columns"?"两列补齐":"表内查重";}
    function check(o){if(o.cancelled&&o.cancelled()){throw new Error("操作已取消");}}
    function validateSteps(steps,width){
        var seen={},i,j,step,o,c,selected;
        if(!Array.isArray(steps)||steps.length>3){throw new Error("合并后最多选择日期转换、两列补齐、表内查重各一步。");}
        function column(c){if(!integer(c)||c<0||c>=width){throw new Error("连续处理列必须为原始业务范围内的有效列；来源与查重附加列不可选择。");}}
        for(i=0;i<steps.length;i+=1){step=steps[i];if(!step||["dates","columns","compare"].indexOf(step.kind)<0||seen[step.kind]){throw new Error("连续处理步骤无效或重复。");}seen[step.kind]=true;o=step.options||{};
            if(step.kind==="dates"){selected=o.columns;if(!Array.isArray(selected)||!selected.length){throw new Error("日期转换请至少勾选一列。");}c={};for(j=0;j<selected.length;j+=1){column(selected[j]);if(own(c,selected[j])){throw new Error("日期列不能重复选择。");}c[selected[j]]=true;}}
            else if(step.kind==="columns"){column(o.columnA);column(o.columnB);if(o.columnA===o.columnB){throw new Error("两列补齐需要两个不同的列。");}}
            else{column(o.column);}
        }
    }
    function engine(items,steps,options){
        if(!Core||!DataTools||!Blank){throw new Error("连续处理组件未载入，请使用完整离线单文件。");}
        var o=options||{},merged,i,r,width,identities=[],auditIds=[],origins=[],result,at=0,finished=false, detailPolicy=Policy.audit(o).summary(), detailSeen=0, detailEligible=0;
        check(o);if(o.progress){o.progress("正在合并全部来源工作表…");}merged=Core.merge(items,o);width=merged.stats.widestColumns;validateSteps(steps,width);
        for(i=0;i<items.length;i+=1){for(r=items[i].headerIndex+1;r<items[i].rows.length;r+=1){origins.push({file:items[i].fileName||"",sheet:items[i].sheetName||"",row:r+1});}}
        for(i=0;i<merged.rows.length;i+=1){identities.push(i-1);}
        result={mode:"pipeline",previewHeaderIndex:0,sheetName:steps.length?"合并整理结果":"合并结果",rows:merged.rows,columnMapping:merged.columnMapping,warnings:merged.warnings.slice(0),details:[[s("结果类别"),s("处理步骤"),s("步骤内物理行号"),s("列"),s("处理前"),s("处理后"),s("动作"),s("原因 / 说明"),s("来源文件"),s("来源工作表"),s("来源物理行号"),s("最终结果行号")]],stages:[{name:"合并",status:"completed",stats:merged.stats,summary:"合并 "+merged.stats.mergedRows+" 条，保留 "+width+" 个业务列与3个来源列。"}],stats:{sources:items.length,mergedRows:merged.stats.mergedRows,outputRows:merged.stats.mergedRows,stepsPlanned:steps.length,stepsCompleted:0,issueCells:0,changedCells:0,filledCells:0,formattedCells:0,allowPartial:o.allowPartial===true},canExport:true};
        function addAudit(category,stepName,physical,column,before,after,action,reason,id){var origin=origins[id]||{file:"",sheet:"",row:""};result.details.push([s(category),s(stepName),n(physical),s(column),s(before),s(after),s(action),s(reason),s(origin.file),s(origin.sheet),origin.row===""?s(""):n(origin.row),s("")]);auditIds.push(id);}
        function next(){
            var step,opts,out,item,j,k,d,issues=0,order,nextIds,physical,summary,stepName,stageIdentities=identities.slice(0);
            check(o);if(at>=steps.length||!result.canExport){return false;}step=steps[at];stepName=String(at+1)+". "+name(step.kind);if(o.progress){o.progress("正在执行 "+stepName+"（使用上一步结果）…");}
            opts=copy(step.options||{});opts.nullTextAsBlank=o.nullTextAsBlank===true;opts.allowPartial=o.allowPartial===true;opts.cancelled=o.cancelled;opts.detailMode=detailPolicy.mode;opts.detailLimit=detailPolicy.mode==="full"?1000:Math.max(0,detailPolicy.limit-result.details.length+1);opts.quarantineProblems=true;
            item={fileName:"合并结果",sheetName:"合并结果",fileId:"pipeline",rows:result.rows,headerIndex:0,inputColumnCount:width};
            if(step.kind==="compare"){
                opts.referenceColumn=opts.column;opts.targetColumn=opts.column;opts.trim=opts.trim===undefined?o.trim:opts.trim;opts.ignoreCase=opts.ignoreCase===undefined?o.ignoreCase:opts.ignoreCase;
                out=Core.compare(item,item,opts);issues=out.stats.riskyKey||0;out.canExport=issues===0||o.allowPartial===true;
                for(j=0;j<out.details.length;j+=1){d=out.details[j];physical=Number(value(d[3]));addAudit(value(d[0]).indexOf("需核对")>=0?"需核对":"查重",stepName,physical,col(opts.column),value(d[4]),value(d[0]),"查重标记",value(d[5]),stageIdentities[physical-1]);}
                nextIds=[-1];for(j=1;j<out.rows.length;j+=1){order=Number(value(out.rows[j][out.rows[j].length-1]));if(!integer(order)||order<2||order>=identities.length+1){throw new Error("查重行映射无效，已停止连续处理。");}nextIds.push(stageIdentities[order-1]);}identities=nextIds;
                summary="检查 "+out.stats.targetRows+" 条；重复 "+out.stats.duplicateRows+" 行 / "+out.stats.duplicateGroups+" 组；风险键 "+issues+" 个。";
            }else{
                opts.mode=step.kind;out=DataTools.run(item,opts);issues=out.stats.issueCells;
                for(j=1;j<out.details.length;j+=1){d=out.details[j];physical=Number(value(d[1]));addAudit(value(d[0]),stepName,physical,value(d[2]),value(d[3]),value(d[4]),value(d[5]),value(d[6]),stageIdentities[physical-1]);}
                result.stats.changedCells+=out.stats.changedCells||0;result.stats.filledCells+=out.stats.filledCells||0;result.stats.formattedCells+=out.stats.formattedCells||0;
                summary="变更 "+out.stats.changedCells+" 格，补齐 "+out.stats.filledCells+" 格，问题 "+issues+" 格。";
            }
            detailSeen+=out.detailSummary.totalRecords;detailEligible+=out.detailSummary.eligibleRecords;result.rows=out.rows;result.stats.issueCells+=issues;result.canExport=out.canExport!==false;result.stages.push({name:stepName,status:result.canExport?"completed":"blocked",stats:out.stats,parameters:{columns:opts.columns,columnA:opts.columnA,columnB:opts.columnB,column:opts.column,defaultYear:opts.defaultYear,twoDigitYearBase:opts.twoDigitYearBase,sevenDigitLayout:opts.sevenDigitLayout,groupDuplicatesFirst:opts.groupDuplicatesFirst,trim:opts.trim,ignoreCase:opts.ignoreCase,nullTextAsBlank:opts.nullTextAsBlank,allowPartial:opts.allowPartial},summary:summary});
            for(k=0;k<(out.warnings||[]).length;k+=1){if(out.warnings[k].indexOf("仅导出所选工作表")!==0){result.warnings.push(stepName+"："+out.warnings[k]);}}
            if(result.canExport){result.stats.stepsCompleted+=1;}else{result.stats.blockedStep=at+1;result.warnings.push("严格模式在“"+stepName+"”停止：当前仅为该步拟处理结果；后续步骤未执行，下载已禁用。");}
            at+=1;return result.canExport&&at<steps.length;
        }
        function finish(){
            var finalRows={},j,id;
            check(o);if(finished){return result;}finished=true;result.detailSummary={mode:detailPolicy.mode,limit:detailPolicy.limit,totalRecords:detailSeen,eligibleRecords:detailEligible,retainedRecords:Math.max(0,result.details.length-1),omittedRecords:detailSeen-Math.max(0,result.details.length-1),omittedEligible:detailEligible-Math.max(0,result.details.length-1)};
            for(j=1;j<identities.length;j+=1){finalRows[identities[j]]=j+1;}
            for(j=1;j<result.details.length;j+=1){id=auditIds[j-1];result.details[j][11]=own(finalRows,id)?n(finalRows[id]):s("");}
            for(j=at;j<steps.length;j+=1){result.stages.push({name:String(j+1)+". "+name(steps[j].kind),status:"skipped",stats:{},summary:"前一步严格模式阻断，未执行。"});}
            result.warnings.push("执行顺序：合并"+(steps.length?" → "+steps.map(function(t){return name(t.kind);}).join(" → "):"（不附加整理）")+"。每一步直接使用前一步的内存结果；空白行保留，来源列始终随行；步骤明细可按最终结果行号追溯。");
            return result;
        }
        return {next:next,finish:finish};
    }
    function run(items,steps,options){var e=engine(items,steps,options);while(e.next()){}return e.finish();}
    function runAsync(items,steps,options,P){
        var e;P=P||(typeof Promise!=="undefined"?Promise:null);if(!P){throw new Error("浏览器缺少Promise兼容组件。");}
        return new P(function(resolve,reject){function tick(){try{if(!e){e=engine(items,steps,options);setTimeout(tick,0);return;}if(e.next()){setTimeout(tick,0);}else{resolve(e.finish());}}catch(error){reject(error);}}setTimeout(tick,0);});
    }
    return {run:run,runAsync:runAsync};
}));
