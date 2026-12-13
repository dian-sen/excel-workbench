(function (root, factory) {
    if (typeof module === "object" && module.exports) { module.exports = factory(require("./blank.js"),require("./policy.js")); }
    else { root.ExcelWorkbenchDataTools = factory(root.ExcelWorkbenchBlank,root.ExcelWorkbenchPolicy); }
}(this, function (Blank, Policy) {
    "use strict";
    var DATE_CODE = "yyyy-mm-dd", NUMBER_CODE = "0.############################";

    function own(o,k) { return Object.prototype.hasOwnProperty.call(o,k); }
    function clone(v) { var out,k,i;if(v===null||v===undefined||typeof v!=="object"){return v===undefined?null:v;}if(Object.prototype.toString.call(v)==="[object Array]"){out=[];for(i=0;i<v.length;i+=1){out.push(clone(v[i]));}return out;}out={};for(k in v){if(own(v,k)){out[k]=clone(v[k]);}}return out; }
    function s(v) { return {type:"s",value:String(v===null||v===undefined?"":v),risk:"",format:{numFmtId:49,code:""}}; }
    function raw(c) { return c&&typeof c.value==="string"?c.value:""; }
    function integer(v) { return typeof v==="number"&&isFinite(v)&&Math.floor(v)===v; }
    function pad(n,width) { var t=String(n);while(t.length<width){t="0"+t;}return t; }
    function isBlank(c, options) { return Blank.isBlank(c, options); }
    function defaults(input) {
        var year=new Date().getFullYear(),o=input||{},r={defaultYear:o.defaultYear===undefined?year:o.defaultYear,minimumYear:o.minimumYear===undefined?1900:o.minimumYear,maximumYear:o.maximumYear===undefined?Math.min(9999,year+5):o.maximumYear,twoDigitYearBase:o.twoDigitYearBase===undefined?2000:o.twoDigitYearBase,sevenDigitLayout:o.sevenDigitLayout||"auto",nullTextAsBlank:o.nullTextAsBlank===true};
        if(!integer(r.minimumYear)||!integer(r.maximumYear)||r.minimumYear<1900||r.maximumYear>9999||r.minimumYear>r.maximumYear){r.error="年份范围必须是1900至9999内的整数，且下限不大于上限。";}
        else if(!integer(r.defaultYear)||r.defaultYear<1900||r.defaultYear>9999){r.error="缺少年份时使用的年份必须是1900至9999内的整数。";}
        else if(!integer(r.twoDigitYearBase)||r.twoDigitYearBase<1900||r.twoDigitYearBase>9900||r.twoDigitYearBase%100!==0){r.error="两位年份基数必须为1900至9900之间的整百年。";}
        else if(["auto","yyyyMdd","yyyyMMd"].indexOf(r.sevenDigitLayout)<0){r.error="七位日期布局无效。";}return r;
    }
    function calendar(y,m,d) { var dt;if(y<1||y>9999||m<1||m>12||d<1||d>31){return null;}dt=new Date(0);dt.setUTCFullYear(y,m-1,d);dt.setUTCHours(0,0,0,0);return dt.getUTCFullYear()===y&&dt.getUTCMonth()===m-1&&dt.getUTCDate()===d?pad(y,4)+"-"+pad(m,2)+"-"+pad(d,2):null; }
    function iso(t) {
        var m=/^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(?:\.(\d{1,7}))?)?)?$/.exec(t),day;
        if(!m){return null;}day=calendar(Number(m[1]),Number(m[2]),Number(m[3]));if(!day){return null;}
        if(m[4]!==undefined&&(Number(m[4])>23||Number(m[5])>59||Number(m[6]||0)>59)){return null;}
        return day+(m[4]!==undefined?"T"+m[4]+":"+m[5]+":"+(m[6]||"00")+(m[7]?"."+m[7]:""):"");
    }
    function encoded(t,o) {
        var y,a,b,m,d;
        if(!/^\d{6,8}$/.test(t)){return {error:"普通整数仅支持6、7或8位日期编码；短整数不自动当作Excel日期序号，长数字可能是标识符。"};}
        y=Number(t.substr(0,t.length===6?2:4));if(t.length===6){y+=o.twoDigitYearBase;}
        if(t.length===7){a=calendar(y,Number(t.substr(4,1)),Number(t.substr(5,2)));b=calendar(y,Number(t.substr(4,2)),Number(t.substr(6,1)));
            if(o.sevenDigitLayout==="yyyyMdd"&&a){return {value:a};}if(o.sevenDigitLayout==="yyyyMMd"&&b){return {value:b};}
            if(o.sevenDigitLayout==="auto"){if(a&&b&&a!==b){return {error:"七位日期有两个合法解释："+a+" 或 "+b+"；请选择 yyyyMdd 或 yyyyMMd 布局。",confirmation:true};}if(a||b){return {value:a||b};}}
        }else{m=Number(t.substr(t.length-4,2));d=Number(t.substr(t.length-2,2));a=calendar(y,m,d);if(a){return {value:a};}}
        return {error:"日期编码无效或与七位布局不符，请检查月份、天数和闰年。"};
    }
    function textDate(t,o) {
        var parts,sep="",i,y,m,d,value;
        if(/^\d+$/.test(t)){return encoded(t,o);}if(t.indexOf("T")>=0||t.indexOf("t")>=0){value=iso(t);return value?{value:value}:{error:"只接受不带时区的完整ISO日期时间，不能带Z、时区偏移或省略日期。"};}
        for(i=0;i<t.length;i+=1){if(/[0-9]/.test(t.charAt(i))){continue;}if("./-".indexOf(t.charAt(i))<0){return {error:"日期只接受精确数字和一致的 .、/ 或 - 分隔符；不自动清除空格或不可见字符。"};}if(sep&&sep!==t.charAt(i)){return {error:"日期分隔符混杂，请明确年月日。"};}sep=t.charAt(i);}
        parts=t.split(sep);if(parts.length===2&&/^\d{1,2}$/.test(parts[0])&&/^\d{1,2}$/.test(parts[1])){y=o.defaultYear;m=Number(parts[0]);d=Number(parts[1]);}
        else if(parts.length===3&&/^(?:\d{2}|\d{4})$/.test(parts[0])&&/^\d{1,2}$/.test(parts[1])&&/^\d{1,2}$/.test(parts[2])){y=Number(parts[0])+(parts[0].length===2?o.twoDigitYearBase:0);m=Number(parts[1]);d=Number(parts[2]);}
        else{return {error:"日期应为 YYMMDD、yyyyMMdd、明确的七位编码、年/月/日或月/日。"};}
        value=calendar(y,m,d);return value?{value:value}:{error:"年月日无效，请检查月份、天数和闰年。"};
    }
    function decimal(t,allowExponent) {
        var m=/^([+-]?)(\d*)(?:\.(\d*))?(?:[eE]([+-]?\d+))?$/.exec(t),digits,exp,point,whole,frac,sign;
        if(!m||(!m[2]&&!m[3])||t.length>128||(!allowExponent&&m[4]!==undefined)){return null;}
        exp=Number(m[4]||0);if(!isFinite(exp)||Math.abs(exp)>500){return null;}digits=m[2]+(m[3]||"");point=m[2].length+exp;sign=m[1]==="-"?"-":"";
        if(point<=0){whole="0";frac=new Array(1-point).join("0")+digits;}else if(point>=digits.length){whole=digits+new Array(point-digits.length+1).join("0");frac="";}else{whole=digits.substr(0,point);frac=digits.substr(point);}
        whole=whole.replace(/^0+/,"")||"0";frac=frac.replace(/0+$/,"");digits=(whole+frac).replace(/^0+/,"").replace(/0+$/,"");
        return {whole:whole,fraction:frac,plain:sign+whole+(frac?"."+frac:""),negative:sign!=="",zero:digits==="",significant:digits.length,integerDigits:whole==="0"?0:whole.length};
    }
    function precision(t,dateMode) { var d=decimal(t,!dateMode);if(!d){return "数值词法、长度或科学计数法不能安全整理。";}if(d.significant>15||d.integerDigits>15){return "数值达到16位整数或超过15位有效数字，不能恢复已经丢失的编号。";}if(d.fraction.length>28){return "数值小数精度超出28位，不能舍入后处理。";}return ""; }
    function formatInfo(c) {
        var f=c&&c.format||{numFmtId:0,code:""},code=f.code||"",id=f.numFmtId||0,sections=[],section="",q=false,conditional=false,i,ch,end,token,j,tokens,lengths,cal,elapsed,place,all=false,other=false,part;
        if(!code){if(id>=164){return {error:"自定义数字格式缺少代码。"};}if(id<0||id>163){return {error:"未知内置数字格式。"};}return {calendar:(id>=14&&id<=17)||id===22||(id>=27&&id<=31)||id===36||(id>=50&&id<=54)||id===57||id===58,timeOnly:(id>=18&&id<=21)||(id>=32&&id<=35)||(id>=45&&id<=47)};}
        for(i=0;i<code.length;i+=1){ch=code.charAt(i).toLowerCase();if(ch==="\\"||ch==="_"||ch==="*"){if(i+1>=code.length){return {error:"数字格式转义不完整。"};}i+=1;section+=" ";continue;}if(ch==='"'){q=!q;section+=" ";continue;}if(q){section+=" ";continue;}if(ch==="["){end=code.indexOf("]",i+1);if(end<0){return {error:"数字格式方括号不完整。"};}token=code.substring(i+1,end).toLowerCase();if(/[<>=]/.test(token)){conditional=true;}section+=/^[hms]+$/.test(token)?"H":" ";i=end;continue;}if(ch===";"){sections.push(section);section="";}else{section+=ch;}}
        if(q||sections.length>3){return {error:"数字格式引号或区段不完整。"};}sections.push(section);
        for(j=0;j<Math.min(3,sections.length);j+=1){part=sections[j].replace(/am\/pm|a\/p/g," ");tokens=[];lengths=[];cal=false;elapsed=false;place=false;
            for(i=0;i<part.length;i+=1){ch=part.charAt(i);if("0#?".indexOf(ch)>=0){place=true;}if(ch==="H"){elapsed=true;tokens.push(ch);lengths.push(1);continue;}if("ymdhs".indexOf(ch)<0){continue;}end=i+1;while(end<part.length&&part.charAt(end)===ch){end+=1;}tokens.push(ch);lengths.push(end-i);if(ch==="s"&&end-i<=2&&part.substr(end,2)===".0"){end+=2;while(part.charAt(end)==="0"){end+=1;}}i=end-1;}
            for(i=0;i<tokens.length;i+=1){if(tokens[i]==="y"||tokens[i]==="d"){cal=true;}if(tokens[i]==="m"&&(lengths[i]>=3||!((i>0&&(tokens[i-1]==="h"||tokens[i-1]==="H"))||(i+1<tokens.length&&tokens[i+1]==="s")))){cal=true;}}
            if(cal&&(elapsed||place)){return {error:"数字格式混合日历日期、累计时间或普通数值，不能安全判定日期。"};}if(cal){all=true;}else{other=true;}}
        if(all&&(other||conditional)){return {error:"数字格式含日期与非日期区段或条件，请先使用单一明确的日历格式。"};}return {calendar:all,timeOnly:!all&&/[hmsH]/.test(sections.join(""))};
    }
    function failed(c,message,confirm) { return {success:false,isBlank:false,cell:clone(c),error:message,warning:"",requiresConfirmation:!!confirm}; }
    function isoSerial(value,epoch1904) {
        var t=iso(value),y=Number(t.substr(0,4)),m=Number(t.substr(5,2)),d=Number(t.substr(8,2)),days=(Date.UTC(y,m-1,d)-Date.UTC(1899,11,31))/86400000,match,remain=0,fraction="",i,digit;
        if(t.substr(0,10)>="1900-03-01"){days+=1;}if(epoch1904){days-=1462;}match=/T(\d{2}):(\d{2}):(\d{2})(?:[.](\d+))?/.exec(t);
        if(match){remain=(Number(match[1])*3600+Number(match[2])*60+Number(match[3]))*10000000+Number(((match[4]||"")+"0000000").substr(0,7));}
        for(i=0;i<28&&remain;i+=1){remain*=10;digit=Math.floor(remain/864000000000);fraction+=digit;remain-=digit*864000000000;}
        return String(days)+(fraction?"."+fraction.replace(/0+$/,""):"");
    }
    function dateCell(value,c,native) { var out=clone(c)||{};out.type="d";out.value=value;out.risk="";out.format={numFmtId:164,code:DATE_CODE};if(!native){out.rawValue=isoSerial(value,!!out.date1904);out.date1904=!!out.date1904;if(precision(out.rawValue,true)){delete out.rawValue;}delete out.formula;}return out; }
    function yearError(t,o) { var y=Number(t.substr(0,4));return y<o.minimumYear||y>o.maximumYear?"日期年份超出允许范围 "+o.minimumYear+" 至 "+o.maximumYear+"。":""; }
    function serialDate(t,epoch1904) {
        var d=decimal(t,false),n,day,date,base,dt;
        if(!d||d.negative){return {error:"负数或科学计数法不能转换受支持的Excel日期。"};}n=Number(d.plain);day=Math.floor(n);if(n<(epoch1904?0:1)||(!epoch1904&&day===60)){return {error:"原生日期序号为负值、零或虚构的1900-02-29，不能转换。"};}
        if(!isFinite(n)||n>(epoch1904?2957003.99999999:2958465.99999999)){return {error:"日期序号超出原生日期范围。",outOfRange:true};}
        base=Date.UTC(epoch1904?1904:1899,epoch1904?0:11,epoch1904?1:31);dt=new Date(base+(day-(!epoch1904&&day>60?1:0))*86400000);date=calendar(dt.getUTCFullYear(),dt.getUTCMonth()+1,dt.getUTCDate());return date?{value:date}:{error:"日期序号超出原生日期范围。",outOfRange:true};
    }
    function convertDate(c,input) {
        var o=defaults(input),t=raw(c),number,fmt,native=false,parsed,issue,out,recovered=false;
        if(c&&(c.formula||(c.risk&&!(c.type==="d"&&c.rawValue!==undefined&&c.risk==="无效或超范围日期")))){return failed(c,"源单元格含风险，不能自动转换日期："+(c.risk||"公式"),true);}if(c&&c.type==="e"){return failed(c,"错误单元格不能转换日期。",false);}if(isBlank(c,o)){return {success:true,isBlank:true,cell:clone(c),error:"",warning:"",requiresConfirmation:false};}if(o.error){return failed(c,o.error,false);}
        if(!c||["s","n","d"].indexOf(c.type)<0){return failed(c,"该单元格类型不能转换日期。",false);}
        if(c.type==="n"||(c.type==="d"&&c.rawValue!==undefined&&c.rawValue!==null)){
            t=c.type==="d"?c.rawValue:t;if(typeof t!=="string"||t.length>64||t.charAt(0)==="-"){return failed(c,"数值为空、过长或为负数，不能转换日期。",true);}issue=precision(t,true);if(issue){return failed(c,issue,true);}number=decimal(t,false);fmt=formatInfo(c);if(fmt.error){return failed(c,fmt.error,true);}if(fmt.calendar){
                parsed=serialDate(t,!!c.date1904);issue=parsed.value?yearError(parsed.value,o):parsed.error;
                if(!issue&&!c.risk){native=true;out=dateCell((iso(raw(c))&&raw(c).substr(0,10)===parsed.value)?raw(c):parsed.value,c,true);out.rawValue=t;out.date1904=!!c.date1904;return {success:true,isBlank:false,cell:out,error:"",warning:"",requiresConfirmation:false};}
                if(number.fraction||Number(number.whole)<100000){return failed(c,issue||"无效日期不能自动恢复。",false);}parsed=encoded(number.whole,o);if(parsed.error){return failed(c,parsed.confirmation?parsed.error:(issue||parsed.error),parsed.confirmation);}recovered=true;
            }else{if(fmt.timeOnly){return failed(c,"仅时间或累计时长不是日历日期，不能转换为日期。",true);}if(c.type==="d"){return failed(c,"原生日期没有明确日历格式。",true);}if(number.fraction){return failed(c,"普通数值的小数不能可靠还原月日（1.2可能来自1.20）；请先确认为文本日期。",true);}parsed=encoded(number.whole,o);}
        }else if(c.type==="s"){parsed=textDate(t,o);}else{parsed=iso(t);parsed=parsed?{value:parsed}:{error:"原生日期必须是不带时区的ISO日期时间。"};}
        if(parsed.error){return failed(c,parsed.error,parsed.confirmation);}issue=yearError(parsed.value,o);if(issue){return failed(c,issue,false);}if(c.date1904&&parsed.value.substr(0,10)<"1904-01-01"){return failed(c,"日期早于1904-01-01，在原1904日期系统中不能可靠显示。",false);}out=dateCell(parsed.value,c,false);
        return {success:true,isBlank:false,cell:out,error:"",warning:recovered?"原日期样式把编码误作Excel序号，原序号超出允许范围；本次按明确日期编码转换，请核对。":"",requiresConfirmation:false};
    }
    function unsafe(c,o) {
        var message,fmt,parsed;
        if(!c){return "";}if(c.formula||c.risk){return "风险单元格保持原样："+(c.risk||"公式不能复制或改写");}if(c.type==="e"){return "错误单元格保持原样。";}if(["s","n","d","b"].indexOf(c.type)<0){return "不支持的非空单元格类型。";}
        if(c.type==="n"){message=precision(raw(c),false);if(message){return message;}fmt=formatInfo(c);if(fmt.error){return fmt.error;}if(fmt.calendar){parsed=convertDate(c,o);if(!parsed.success||parsed.warning){return parsed.error||"原生日期超出允许范围，请先用日期转换明确处理。";}}}
        if(c.type==="d"){fmt=formatInfo(c);if(fmt.error){return fmt.error;}if(c.rawValue!==undefined&&!fmt.calendar){return "仅时间或时长不是可复制的日历日期。";}parsed=convertDate(c,o);if(!parsed.success||parsed.warning){return parsed.error||"原生日期需先明确转换。";}}
        return "";
    }
    function displayValue(c) {
        var out=clone(c),fmt;
        if(out.type==="s"){out.format={numFmtId:49,code:""};}else if(out.type==="b"){out.format={numFmtId:0,code:""};}
        else if(out.type==="n"){fmt=formatInfo(out);if(!fmt.calendar){out.format={numFmtId:164,code:NUMBER_CODE};}}
        else if(out.type==="d"&&out.rawValue===undefined){out.format={numFmtId:164,code:DATE_CODE};}return out;
    }
    function col(c) { var n=c+1,t="",r;while(n>0){r=(n-1)%26;t=String.fromCharCode(65+r)+t;n=Math.floor((n-1)/26);}return t; }
    function changed(a,b) { var left=clone(a),right=clone(b);if(formatChanged(a,b)){return true;}if(left){delete left.format;}if(right){delete right.format;}return JSON.stringify(left||null)!==JSON.stringify(right||null); }
    function formatChanged(a,b) { function code(c){var f=c&&c.format||{numFmtId:0,code:""};return f.code||(f.numFmtId===49?"@":f.numFmtId===0?"General":"builtin:"+f.numFmtId);}return code(a)!==code(b); }
    function run(item,options) {
        var o=options||{},d=defaults(o),h=item&&item.headerIndex,rows=item&&item.rows,w=0,selectWidth,i,j,r,a,b,blankA,blankB,issueA,issueB,res,out,before,changedRow,mode=o.mode,selected,seen={},allBlank,audit=Policy.audit(o);
        var stats={dataRows:0,changedCells:0,filledCells:0,formattedCells:0,blankRows:0,unchangedRows:0,issueCells:0,outputRows:0,allowPartial:o.allowPartial===true};
        var result={rows:[],details:[[s("结果类别"),s("物理行号"),s("列"),s("处理前"),s("处理后"),s("处理"),s("异常 / 保留原因")]],warnings:[],stats:stats,canExport:true,previewHeaderIndex:h,mode:mode};
        function check(){if(typeof o.cancelled==="function"&&o.cancelled()){throw new Error("操作已取消");}}
        function detail(index,column,old,value,action,problem){if(!audit.accept(!!problem)){return;}result.details.push([s(problem?"需核对":"变更"),{type:"n",value:String(index+1),risk:""},s(col(column)),s(raw(old)),s(raw(value)),s(action),s(problem||"")]);}
        function problem(index,column,old,message){stats.issueCells+=1;if(o.quarantineProblems===true&&result.rows[index][column]&&!result.rows[index][column].risk){result.rows[index][column].risk="前序步骤需核对："+message;}detail(index,column,old,old,"保持原样",message);}
        function change(index,column,old,value,filled,action){if(!changed(old,value)){return;}result.rows[index][column]=clone(value);stats.changedCells+=1;if(filled){stats.filledCells+=1;}if(formatChanged(old,value)){stats.formattedCells+=1;}changedRow=true;detail(index,column,old,value,action,"");}
        if(mode!=="dates"&&mode!=="columns"){throw new Error("数据整理模式无效。");}if(mode==="dates"&&d.error){throw new Error(d.error);}if(!rows||!Array.isArray(rows)||!integer(h)||h<0||h>=rows.length){throw new Error("表头行必须是实际范围内的整数。");}
        if(rows.length-h-1>Policy.limits.dataRows){throw new Error("列数据整理最多处理200,000条物理数据行。");}for(i=0;i<rows.length;i+=1){if(rows[i]&&rows[i].length>w){w=rows[i].length;}}
        selectWidth=item.inputColumnCount===undefined?w:item.inputColumnCount;
        if(!integer(selectWidth)||selectWidth<1||selectWidth>256||w>(item.inputColumnCount===undefined?256:selectWidth+7)||w>263){throw new Error("输入业务列超过256列或连续处理附加列范围无效。");}
        if(mode==="dates"){selected=o.columns===undefined?[o.columnA]:o.columns;if(!Array.isArray(selected)||!selected.length){throw new Error("日期转换请至少选择一列。");}selected=selected.slice(0);stats.selectedColumns=selected.length;stats.processedCells=0;stats.blankCells=0;
            for(j=0;j<selected.length;j+=1){if(!integer(selected[j])||selected[j]<0||selected[j]>=selectWidth||own(seen,selected[j])){throw new Error("日期列必须是业务范围内不重复的有效列。");}seen[selected[j]]=true;}}
        else if(!integer(o.columnA)||o.columnA<0||o.columnA>=selectWidth||!integer(o.columnB)||o.columnB<0||o.columnB>=selectWidth||o.columnA===o.columnB){throw new Error("请选择表头范围内的有效列；补齐两列需要两个不同的列。");}
        for(i=0;i<rows.length;i+=1){if(i%128===0){check();}result.rows.push(clone(rows[i]||[]));}
        for(i=h+1;i<rows.length;i+=1){if(i%128===0){check();}r=rows[i]||[];stats.dataRows+=1;changedRow=false;
            if(mode==="dates"){allBlank=true;for(j=0;j<selected.length;j+=1){a=r[selected[j]]||null;res=convertDate(a,d);stats.processedCells+=1;if(res.isBlank){stats.blankCells+=1;}else{allBlank=false;if(!res.success){problem(i,selected[j],a,res.error);}else{change(i,selected[j],a,res.cell,false,"日期转换");if(res.warning&&result.warnings.indexOf(res.warning)<0){result.warnings.push(res.warning);}}}}if(allBlank){stats.blankRows+=1;}}
            else{a=r[o.columnA]||null;b=r[o.columnB]||null;blankA=isBlank(a,o);blankB=isBlank(b,o);if(blankA&&blankB){stats.blankRows+=1;}else{issueA=blankA?"":unsafe(a,d);issueB=blankB?"":unsafe(b,d);if(issueA){problem(i,o.columnA,a,issueA);}if(issueB){problem(i,o.columnB,b,issueB);}
                if(blankA!==blankB&&!((blankA?issueB:issueA))){before=blankA?a:b;out=displayValue(blankA?b:a);change(i,blankA?o.columnA:o.columnB,before,out,true,"补齐空白");}
                if(!blankA&&!issueA){change(i,o.columnA,a,displayValue(a),false,"显示格式");}if(!blankB&&!issueB){change(i,o.columnB,b,displayValue(b),false,"显示格式");}}}
            if(!changedRow){stats.unchangedRows+=1;}}
        check();result.detailSummary=audit.summary();stats.outputRows=stats.dataRows;result.canExport=stats.issueCells===0||o.allowPartial===true;
        if(stats.issueCells){result.warnings.push(result.canExport?"仅处理确定项：问题单元格未参与复制、改写或转换，请核对问题统计及保留样例。":"严格模式：发现 "+stats.issueCells+" 个问题单元格，当前仅为拟处理预览，已禁止生成下载。修正原值或明确勾选仅处理有效项后重新预览。");}
        result.warnings.push("仅导出所选工作表及按设置保留的明细，保留标题、表头和物理行序；隐藏行、筛选隐藏行同样参与。原文件不改写，其他工作表不包含在下载中。");
        if(stats.issueCells&&o.allowPartial){result.warnings.push("问题原值在结果内存中保留；下载沿用保护规则：公式写保存缓存，高精度数值写已保存文本。不会重算公式或恢复已丢失精度。");}return result;
    }
    return {isBlank:isBlank,convertDate:convertDate,run:run};
}));
