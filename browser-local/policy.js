(function(root,factory){if(typeof module==="object"&&module.exports){module.exports=factory();}else{root.ExcelWorkbenchPolicy=factory();}}(this,function(){
    "use strict";
    var limits={dataRows:200000,inputRows:200001,inputCells:5000000,outputCells:8000000,outputRows:200001,auditSheetRows:100001,inputMiB:64,xmlMiB:192,totalMiB:384,outputMiB:64};
    function audit(options){
        var o=options||{},mode=o.detailMode||"issues",limit=o.detailLimit===undefined?1000:o.detailLimit,seen=0,eligible=0,kept=0;
        if(["issues","none","full"].indexOf(mode)<0){throw new Error("明细记录方式无效。");}
        if(typeof limit!=="number"||!isFinite(limit)||Math.floor(limit)!==limit||limit<0||limit>1000){throw new Error("问题样例数量必须为0至1000的整数。");}
        function accept(problem){seen+=1;if(mode!=="full"&&!problem){return false;}eligible+=1;if(mode==="none"||(mode!=="full"&&kept>=limit)){return false;}kept+=1;return true;}
        function summary(){return {mode:mode,limit:mode==="full"?null:limit,totalRecords:seen,eligibleRecords:eligible,retainedRecords:kept,omittedRecords:seen-kept,omittedEligible:eligible-kept};}
        return {accept:accept,summary:summary};
    }
    return {limits:limits,audit:audit};
}));
