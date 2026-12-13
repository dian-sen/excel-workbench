(function(root,factory){if(typeof module==="object"&&module.exports){module.exports=factory();}else{root.ExcelWorkbenchBlank=factory();}}(this,function(){
    "use strict";
    var BMP=/[\x00-\x20\x7f-\xa0\xad\u034f\u0600-\u0605\u061c\u06dd\u070f\u0890-\u0891\u08e2\u115f\u1160\u1680\u17b4\u17b5\u180b-\u180f\u2000-\u200f\u2028-\u202f\u205f-\u2064\u2066-\u206f\u2800\u3000\u3164\ufe00-\ufe0f\ufeff\uffa0\ufff9-\ufffb]/;
    function invisible(point){return point<=65535?BMP.test(String.fromCharCode(point)):point===0x110bd||point===0x110cd||(point>=0x13430&&point<=0x1343f)||(point>=0x1bca0&&point<=0x1bca3)||(point>=0x1d173&&point<=0x1d17a)||(point>=0xe0000&&point<=0xe0fff);}
    function isBlankText(text,options){
        if(typeof text!=="string"){return false;}var i,cp,lo,size,first=-1,last=0;
        for(i=0;i<text.length;i+=size){cp=text.charCodeAt(i);size=1;if(cp>=55296&&cp<=56319&&i+1<text.length){lo=text.charCodeAt(i+1);if(lo>=56320&&lo<=57343){cp=(cp-55296)*1024+lo-56320+65536;size=2;}}if(!invisible(cp)){if(first<0){first=i;}last=i+size;}}
        return first<0||!!(options&&options.nullTextAsBlank===true&&text.substring(first,last).toLowerCase()==="null");
    }
    function isBlank(value,options){
        if(value===null||value===undefined){return true;}if(typeof value==="string"){return isBlankText(value,options);}if(typeof value!=="object"){return false;}
        if(value.risk||value.formula||value.type==="e"){return false;}if(value.type!=="s"&&value.type!=="n"){return false;}
        if(value.value===null||value.value===undefined||value.value===""){return true;}return value.type==="s"&&isBlankText(value.value,options);
    }
    return {isBlank:isBlank,isBlankText:isBlankText};
}));
