/**
 * Builds aggregate column profiles and compares them with owner-approved rules.
 * Every included cell is inspected; returned summaries contain counts, numeric
 * statistics and formula hashes rather than source records or formula text.
 */
var DIMSProfile = (function () {
  'use strict';
  var TYPES = ['text','email','url','dateText','numericText','integer','number','boolean','date'];
  var CATEGORIES = ['blank','error'].concat(TYPES);
  var MAX_PATTERNS = 50;
  var DEFAULTS = { blankRateDelta:0.10, typeRateDelta:0.15, rowDropFraction:0.20,
    formulaRateDelta:0.05, minChangedCells:3,
    numericMeanChangeFraction:0.50, numericMeanChangeAbsolute:1 };
  var COMPARABLE_POPULATION_FRACTION = 0.20;

  function fail(code) { var e=new Error('Data Integrity Monitoring System: '+code); e.dimsCode=code; throw e; }
  function blank(v) { return v===null || v===undefined || (typeof v==='string' && v.trim()===''); }
  function date(v) { return Object.prototype.toString.call(v)==='[object Date]' && Number.isFinite(v.getTime()); }
  function hash(v) {
    return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,v,Utilities.Charset.UTF_8)
      .map(function(b){return ('0'+((b+256)%256).toString(16)).slice(-2);}).join('');
  }
  function email(v) {
    var s=v.trim(), local=s.split('@')[0];
    return /^[A-Za-z0-9_][A-Za-z0-9._%+'-]*@[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?(?:\.[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?)+$/.test(s) &&
      s.length<=254 && local.length<=64 && local.indexOf('..')<0 && !local.endsWith('.');
  }
  function dateText(v) {
    var m=v.match(/^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}):(\d{2})(?:\.\d{1,3})?(Z|[+-]\d{2}:\d{2}))?$/);
    if(!m) return false;
    var year=Number(m[1]), month=Number(m[2]), day=Number(m[3]);
    var leap=year%4===0 && (year%100!==0 || year%400===0);
    var days=[31,leap?29:28,31,30,31,30,31,31,30,31,30,31];
    if(month<1 || month>12 || day<1 || day>days[month-1]) return false;
    if(m[4]!==undefined) {
      if(Number(m[4])>23 || Number(m[5])>59 || Number(m[6])>59) return false;
      if(m[7]!=='Z' && (Number(m[7].slice(1,3))>23 || Number(m[7].slice(4,6))>59)) return false;
    }
    return true;
  }
  /** Assigns one category per value so blank, error and type rates remain comparable. */
  function classify(v) {
    if(blank(v)) return 'blank';
    if(typeof v==='string') {
      var s=v.trim();
      if(/^#(?:REF!|VALUE!|N\/A|NUM!|DIV\/0!|NAME\?|ERROR!|SPILL!|CALC!|NULL!|GETTING_DATA)$/i.test(s)) return 'error';
      if(email(s)) return 'email';
      if(/^https?:\/\/[^\s/?#]+(?:[/?#][^\s]*)?$/i.test(s)) return 'url';
      if(dateText(s)) return 'dateText';
      if(/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(s) && Number.isFinite(Number(s))) return 'numericText';
      return 'text';
    }
    if(typeof v==='number' && Number.isFinite(v)) return Number.isInteger(v)?'integer':'number';
    if(typeof v==='boolean') return 'boolean';
    if(date(v)) return 'date';
    fail('DIMS_PROFILE_UNSUPPORTED_VALUE');
  }
  /** Validates reviewed rules; a moved header cannot inherit a different field's policy. */
  function ruleList(rules,headers,allowSchemaDrift) {
    if(rules===undefined) return null;
    if(!Array.isArray(rules) || !rules.length || (!allowSchemaDrift && rules.length!==headers.length)) fail('DIMS_PROFILE_INVALID_RULES');
    return rules.map(function(r,i){
      if(!r || r.index!==i+1 || typeof r.header!=='string' || (!allowSchemaDrift && r.header!==headers[i]) ||
          !Array.isArray(r.types) || !r.types.length ||
          Array.from(r.types).some(function(t){return t!=='any' && TYPES.indexOf(t)<0;}) ||
          new Set(r.types).size!==r.types.length ||
          typeof r.allowBlank!=='boolean' || typeof r.unique!=='boolean' ||
          !Array.isArray(r.markers) || Array.from(r.markers).some(function(m){return typeof m!=='string' || blank(m);}) ||
          new Set(r.markers).size!==r.markers.length) fail('DIMS_PROFILE_INVALID_RULES');
      if(r.emailAnnotations!==undefined && (!Array.isArray(r.emailAnnotations) || !r.emailAnnotations.length ||
          r.emailAnnotations.length>10 || r.types.indexOf('email')<0 ||
          Array.from(r.emailAnnotations).some(function(s){return typeof s!=='string' || !s.trim() || s!==s.trim() || s.length>64;}) ||
          new Set(r.emailAnnotations).size!==r.emailAnnotations.length)) fail('DIMS_PROFILE_INVALID_EMAIL_SUFFIX');
      return allowSchemaDrift && r.header!==headers[i]?null:r;
    });
  }
  /** Applies exact placeholders and optional email suffixes without rewriting the source. */
  function accepts(rule,type,value) {
    if(type==='error') return false;
    if(type==='blank') return rule.allowBlank;
    if(typeof value==='string' && rule.markers.indexOf(value)>=0) return true;
    if(typeof value==='string' && rule.types.indexOf('email')>=0 && rule.emailAnnotations) {
      var displayed=value.trim();
      if(rule.emailAnnotations.some(function(suffix){
        return displayed.endsWith(suffix) && email(displayed.slice(0,-suffix.length).trim());
      })) return true;
    }
    return rule.types.indexOf('any')>=0 || rule.types.indexOf(type)>=0 ||
      (rule.types.indexOf('number')>=0 && type==='integer') ||
      (rule.types.indexOf('text')>=0 && typeof value==='string');
  }
  function suggestion(counts) {
    var present=TYPES.filter(function(t){return counts[t]>0;});
    if(present.indexOf('integer')>=0 && present.indexOf('number')>=0) present=present.filter(function(t){return t!=='integer';});
    var total=TYPES.reduce(function(n,t){return n+counts[t];},0);
    return { type:!present.length?'unresolved':present.length===1?present[0]:'mixed',
      confidence:!present.length?'none':present.length>1 || counts.error>0?'low':total>=20?'high':total>=3?'medium':'low' };
  }
  /**
   * Profiles the complete read frame. Formula-bearing rows remain included even
   * when their evaluated values are blank; incomplete frames fail validation.
   */
  function profile(frame,rules) {
    if(!frame || frame.complete!==true || !Array.isArray(frame.headers) || !frame.headers.length ||
        frame.headers.some(function(h){return typeof h!=='string';}) ||
        !Array.isArray(frame.rows) || !Array.isArray(frame.formulas) || frame.formulas.length!==frame.rows.length)
      fail('DIMS_PROFILE_INCOMPLETE_FRAME');
    var width=frame.headers.length;
    for(var h=0;h<width;h++) if(!(h in frame.headers)) fail('DIMS_PROFILE_INCOMPLETE_FRAME');
    for(var r=0;r<frame.rows.length;r++) {
      if(!Array.isArray(frame.rows[r]) || frame.rows[r].length!==width ||
          !Array.isArray(frame.formulas[r]) || frame.formulas[r].length!==width) fail('DIMS_PROFILE_INVALID_SHAPE');
      for(var c=0;c<width;c++) {
        if(!(c in frame.rows[r]) || !(c in frame.formulas[r]) || typeof frame.formulas[r][c]!=='string' ||
            (frame.formulas[r][c]!=='' && frame.formulas[r][c].trim().charAt(0)!=='=')) fail('DIMS_PROFILE_INVALID_SHAPE');
      }
    }
    var approved=ruleList(rules,frame.headers,true), formulaHashes=new Map();
    var columns=frame.headers.map(function(header,i){
      var counts={}; CATEGORIES.forEach(function(k){counts[k]=0;});
      return {index:i+1,header:header,counts:counts,formulaCount:0,formulaPatterns:[],formulaOverflow:false,
        distinctCount:0,duplicateCount:0,suggestedType:'unresolved',confidence:'none',invalidCount:0,
        numeric:{count:0,min:null,max:null,mean:null}};
    });
    var distinct=columns.map(function(){return new Set();});
    var patterns=columns.map(function(){return new Set();});
    var rowCount=0;
    for(var row=0;row<frame.rows.length;row++) {
      if(!frame.rows[row].some(function(v){return !blank(v);}) && !frame.formulas[row].some(function(f){return f!=='';})) continue;
      rowCount++;
      for(var col=0;col<width;col++) {
        var out=columns[col], value=frame.rows[row][col], type=classify(value);
        out.counts[type]++;
        if(type==='integer' || type==='number') {
          var numeric=out.numeric; numeric.count++;
          if(numeric.count===1) numeric.min=numeric.max=numeric.mean=value;
          else {
            numeric.min=Math.min(numeric.min,value); numeric.max=Math.max(numeric.max,value);
            // Opposite-sign subtraction can overflow even when the mean is finite.
            numeric.mean=(numeric.mean<0)!==(value<0)?
              numeric.mean*((numeric.count-1)/numeric.count)+value/numeric.count:
              numeric.mean+(value-numeric.mean)/numeric.count;
          }
        }
        if(type!=='blank') {
          var key=date(value)?'d:'+value.getTime():typeof value+':'+String(value);
          if(distinct[col].has(key)) out.duplicateCount++; else distinct[col].add(key);
        }
        if((approved && approved[col] && !accepts(approved[col],type,value)) ||
            ((!approved || !approved[col]) && type==='error')) out.invalidCount++;
        var formula=frame.formulas[row][col].trim();
        if(formula) {
          out.formulaCount++;
          if(!patterns[col].has(formula)) {
            if(patterns[col].size>=MAX_PATTERNS) out.formulaOverflow=true;
            else {
              patterns[col].add(formula);
              if(!formulaHashes.has(formula)) formulaHashes.set(formula,hash(formula));
              out.formulaPatterns.push(formulaHashes.get(formula));
            }
          }
        }
      }
    }
    columns.forEach(function(out,i){
      out.distinctCount=distinct[i].size; out.formulaPatterns.sort();
      var suggested=suggestion(out.counts); out.suggestedType=suggested.type; out.confidence=suggested.confidence;
    });
    return {version:1,rowCount:rowCount,columnCount:width,headers:frame.headers.slice(),columns:columns};
  }
  function validHashes(values) {
    return Array.isArray(values) && values.length<=MAX_PATTERNS &&
      Array.from(values).every(function(v){return typeof v==='string' && /^[a-f0-9]{64}$/.test(v);}) && new Set(values).size===values.length;
  }
  /** Rejects malformed or partial stored summaries before they can produce a healthy result. */
  function validateProfile(p) {
    if(!p || p.version!==1 || !Number.isInteger(p.rowCount) || p.rowCount<0 || !Number.isInteger(p.columnCount) || p.columnCount<1 ||
        !Array.isArray(p.headers) || p.headers.length!==p.columnCount || p.headers.some(function(h){return typeof h!=='string';}) ||
        !Array.isArray(p.columns) || p.columns.length!==p.columnCount) fail('DIMS_PROFILE_INVALID_SUMMARY');
    for(var c=0;c<p.columnCount;c++) if(!(c in p.columns) || !(c in p.headers) || typeof p.headers[c]!=='string') fail('DIMS_PROFILE_INVALID_SUMMARY');
    p.columns.forEach(function(col,i){
      if(!col || col.index!==i+1 || col.header!==p.headers[i] || !col.counts ||
          CATEGORIES.some(function(k){return !Number.isInteger(col.counts[k]) || col.counts[k]<0;}) ||
          CATEGORIES.reduce(function(n,k){return n+col.counts[k];},0)!==p.rowCount ||
          !Number.isInteger(col.formulaCount) || col.formulaCount<0 || col.formulaCount>p.rowCount ||
          !validHashes(col.formulaPatterns) || col.formulaPatterns.length>col.formulaCount || typeof col.formulaOverflow!=='boolean' ||
          (col.formulaCount>0 && !col.formulaPatterns.length) ||
          (col.formulaOverflow && col.formulaPatterns.length!==MAX_PATTERNS) ||
          !Number.isInteger(col.invalidCount) || col.invalidCount<0 || col.invalidCount>p.rowCount ||
          !Number.isInteger(col.distinctCount) || col.distinctCount<0 ||
          !Number.isInteger(col.duplicateCount) || col.duplicateCount<0 ||
          col.distinctCount+col.duplicateCount!==p.rowCount-col.counts.blank) fail('DIMS_PROFILE_INVALID_SUMMARY');
      if(col.numeric!==undefined) {
        var n=col.numeric;
        if(!n || !Number.isInteger(n.count) || n.count!==col.counts.integer+col.counts.number) fail('DIMS_PROFILE_INVALID_SUMMARY');
        if(n.count===0) {
          if(n.min!==null || n.max!==null || n.mean!==null) fail('DIMS_PROFILE_INVALID_SUMMARY');
        } else {
          var tolerance=Math.max(1,Math.abs(n.min),Math.abs(n.max))*Number.EPSILON*8;
          if(!Number.isFinite(n.min) || !Number.isFinite(n.max) || !Number.isFinite(n.mean) || n.min>n.max ||
              n.mean<n.min-tolerance || n.mean>n.max+tolerance) fail('DIMS_PROFILE_INVALID_SUMMARY');
        }
      }
    });
    if(p.leadingFormulaPatterns!==undefined && !validHashes(p.leadingFormulaPatterns)) fail('DIMS_PROFILE_INVALID_SUMMARY');
    if(p.leadingFormulaOverflow!==undefined && typeof p.leadingFormulaOverflow!=='boolean') fail('DIMS_PROFILE_INVALID_SUMMARY');
  }
  function sameSet(a,b) { return a.length===b.length && a.slice().sort().join('|')===b.slice().sort().join('|'); }
  /** Validates comparison thresholds while preserving meaningful zero-valued overrides. */
  function optionsWithDefaults(options) {
    if(options!==undefined && (!options || typeof options!=='object' || Array.isArray(options))) fail('DIMS_PROFILE_INVALID_OPTIONS');
    var result={};
    Object.keys(DEFAULTS).forEach(function(key){
      var v=options && options[key]!==undefined?options[key]:DEFAULTS[key];
      var numericThreshold=key==='numericMeanChangeFraction' || key==='numericMeanChangeAbsolute';
      if(!Number.isFinite(v) || v<0 || (key==='minChangedCells'?!Number.isInteger(v):!numericThreshold && v>1)) fail('DIMS_PROFILE_INVALID_OPTIONS');
      result[key]=v;
    });
    return result;
  }
  /**
   * Checks schema, column contracts and aggregate drift against a saved baseline.
   * Unknown coverage takes precedence over other severities; a successful scan
   * does not approve a replacement baseline or change the owner's expectations.
   */
  function compare(baseline,current,options) {
    var issues=[];
    function add(code,severity,column,expected,actual,count) {
      var issue={code:code,severity:severity};
      if(column!==undefined) issue.column=column;
      if(expected!==undefined) issue.expected=expected;
      if(actual!==undefined) issue.actual=actual;
      if(count!==undefined) issue.count=count;
      issues.push(issue);
    }
    function result() {
      var unknown=issues.some(function(i){return i.severity==='UNKNOWN';});
      return {status:unknown?'UNKNOWN':issues.some(function(i){return i.severity==='CRITICAL';})?'CRITICAL':
        issues.some(function(i){return i.severity==='WARNING';})?'WARNING':'HEALTHY',issues:issues,complete:!unknown};
    }
    try {
      validateProfile(current);
      if(!baseline || !baseline.profile || !baseline.rules || !baseline.approvedAt || !baseline.revision) {
        add('BASELINE_APPROVAL_REQUIRED','UNKNOWN'); return result();
      }
      var old=baseline.profile, opts=optionsWithDefaults(options);
      validateProfile(old);
      var rules=ruleList(baseline.rules,old.headers);
      var structural=false;
      if(old.columnCount!==current.columnCount) {add('COLUMN_COUNT_CHANGED','CRITICAL',undefined,old.columnCount,current.columnCount);structural=true;}
      for(var c=0;c<Math.min(old.columnCount,current.columnCount);c++) {
        if(old.headers[c]!==current.headers[c]) {add('COLUMN_HEADER_CHANGED','CRITICAL',c+1);structural=true;}
      }
      if(old.leadingFormulaOverflow || current.leadingFormulaOverflow) add('FORMULA_ANCHOR_COVERAGE_INCOMPLETE','UNKNOWN');
      else if(!sameSet(old.leadingFormulaPatterns||[],current.leadingFormulaPatterns||[])) add('FORMULA_ANCHOR_CHANGED','WARNING');
      if(!current.rowCount && old.rowCount>0) add('DATASET_EMPTY','CRITICAL',undefined,old.rowCount,0);
      else if(old.rowCount>0 && current.rowCount<old.rowCount &&
          (old.rowCount-current.rowCount)/old.rowCount>=opts.rowDropFraction && old.rowCount-current.rowCount>=opts.minChangedCells)
        add('ROW_COUNT_DROPPED','WARNING',undefined,old.rowCount,current.rowCount);
      current.columns.forEach(function(col){
        if(col.counts.error) add('SPREADSHEET_ERRORS','CRITICAL',col.index,0,undefined,col.counts.error);
        if(col.formulaOverflow) add('FORMULA_PATTERN_COVERAGE_INCOMPLETE','UNKNOWN',col.index);
      });
      if(structural) return result(); // Per-column rules cannot be applied to moved headers.
      current.columns.forEach(function(col,i){
        var before=old.columns[i], rule=rules[i];
        if(col.invalidCount) add('COLUMN_CONTRACT_FAILED','CRITICAL',col.index,0,undefined,col.invalidCount);
        if(!rule.allowBlank && col.counts.blank) add('FORBIDDEN_BLANKS','CRITICAL',col.index,0,undefined,col.counts.blank);
        if(rule.unique && col.duplicateCount) add('DUPLICATE_KEY','CRITICAL',col.index,0,undefined,col.duplicateCount);
        if(before.formulaOverflow && !col.formulaOverflow) add('FORMULA_PATTERN_COVERAGE_INCOMPLETE','UNKNOWN',col.index);
        if(!before.formulaOverflow && !col.formulaOverflow && !sameSet(before.formulaPatterns,col.formulaPatterns))
          add('FORMULA_PATTERN_CHANGED','WARNING',col.index);
        if(old.rowCount>0 && current.rowCount>0) {
          var formulaDelta=Math.abs(before.formulaCount/old.rowCount-col.formulaCount/current.rowCount);
          var lostFullCoverage=before.formulaCount===old.rowCount && col.formulaCount<current.rowCount;
          var countLoss=current.rowCount>=old.rowCount && col.formulaCount<before.formulaCount;
          if(lostFullCoverage || countLoss || (formulaDelta>0 && formulaDelta>=opts.formulaRateDelta &&
              Math.abs(col.formulaCount-before.formulaCount)>=opts.minChangedCells))
            add('FORMULA_COVERAGE_CHANGED','WARNING',col.index,undefined,undefined,Math.max(0,current.rowCount-col.formulaCount));
          var blankDelta=col.counts.blank/current.rowCount-before.counts.blank/old.rowCount;
          if(blankDelta>0 && blankDelta>=opts.blankRateDelta && blankDelta*current.rowCount>=opts.minChangedCells)
            add('BLANK_RATE_INCREASED','WARNING',col.index);
          var oldTyped=old.rowCount-before.counts.blank-before.counts.error;
          var currentTyped=current.rowCount-col.counts.blank-col.counts.error;
          var typeChanged=oldTyped>0 && currentTyped>0 && TYPES.some(function(type){
            var delta=Math.abs(col.counts[type]/currentTyped-before.counts[type]/oldTyped);
            return delta>0 && delta>=opts.typeRateDelta && delta*currentTyped>=opts.minChangedCells;
          });
          if(typeChanged) add('TYPE_MIX_CHANGED','WARNING',col.index);
          var oldPopulated=old.rowCount-before.counts.blank, populated=current.rowCount-col.counts.blank;
          if(oldPopulated>0 && populated>0) {
            var oldVariety=before.distinctCount/oldPopulated, variety=col.distinctCount/populated;
            var lostExpected=oldVariety*populated-col.distinctCount;
            if(oldVariety-variety>=0.50 && lostExpected>=3)
              add('VALUE_VARIETY_COLLAPSED','WARNING',col.index,oldVariety,variety,Math.floor(lostExpected));
          }
          var oldNumeric=before.numeric, nextNumeric=col.numeric;
          if(oldNumeric && nextNumeric && oldNumeric.count>=opts.minChangedCells && nextNumeric.count>=opts.minChangedCells &&
              oldNumeric.count>0 && nextNumeric.count>0) {
            var comparableRows=current.rowCount>=old.rowCount*(1-COMPARABLE_POPULATION_FRACTION) &&
              current.rowCount<=old.rowCount*(1+COMPARABLE_POPULATION_FRACTION);
            var comparableNumbers=nextNumeric.count>=oldNumeric.count*(1-COMPARABLE_POPULATION_FRACTION) &&
              nextNumeric.count<=oldNumeric.count*(1+COMPARABLE_POPULATION_FRACTION);
            var threshold=Math.max(Math.abs(oldNumeric.mean)*opts.numericMeanChangeFraction,opts.numericMeanChangeAbsolute);
            if(comparableRows && comparableNumbers && Math.abs(nextNumeric.mean-oldNumeric.mean)>threshold)
              add('NUMERIC_MEAN_CHANGED','WARNING',col.index,oldNumeric.mean,nextNumeric.mean,nextNumeric.count);
          }
        }
      });
      return result();
    } catch(e) { return {status:'UNKNOWN',issues:[{code:e.dimsCode || 'PROFILE_COMPARISON_UNAVAILABLE',severity:'UNKNOWN'}],complete:false}; }
  }
  return {profile:profile,compare:compare};
})();
