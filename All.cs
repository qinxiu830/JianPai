using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml;
using System.Xml.Linq;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Reflection;
using System.ComponentModel;

public class Block:INotifyPropertyChanged {
 public int Index{get;set;}
 public string Title{get;set;}
 public int Guess,Cols;
 public int ListId,NumberLevels;
 public bool CaptionNumbered;
 public bool Literal,Pic,Table,Mergeable,Short,Plain,Caption,Keep,Bold,Indented,Center,Review; public int Size,Length; public string Reason,StyleName; public string SuggestColor{get{return Review?"#A45108":"#45647A";}}
 public string Category{get;set;}
 public string Original{get;set;}
 public string Detail{get;set;}
 int selected;
 public int Mode {get{return selected;}set{selected=value;if(PropertyChanged!=null)PropertyChanged(this,new PropertyChangedEventArgs(""));}}
 public string Applied{get{return Mode==0?"—":Engine.Names[Mode];}}
 public string Ink{get{return Mode==0?"#8392A4":"#007766";}}
 public event PropertyChangedEventHandler PropertyChanged;
 public bool Accept(int m){
 if(m==0)return true;
 if(Table)return m==20||m==21||((m==17||m==18)&&Cols==2)||(m==19&&Mergeable);
 if(m==13||m==16)return Pic;
 return m<17&&m!=14&&Title!="〔独立图片〕"&&Title!="〔空白段〕";
 }
}
public class Engine {
 public static readonly string[] Names={"原格式","一级标题","二级标题","三级标题","四级标题","五级标题","六级标题","七级标题","八级标题","九级标题","BS 正文","表题注","图题注","图片 · 宽松","表内文字","两端正文","图片 · 紧凑","功能描述表","图文样式表","四列合并表","通用表格","仅表内文字"};
 static XNamespace w="http://schemas.openxmlformats.org/wordprocessingml/2006/main",wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",a="http://schemas.openxmlformats.org/drawingml/2006/main";
 static XNamespace rel="http://schemas.openxmlformats.org/package/2006/relationships",ct="http://schemas.openxmlformats.org/package/2006/content-types";
 static XElement rules=XElement.Load(Assembly.GetExecutingAssembly().GetManifestResourceStream("rules.xml"));
 public List<Block> Items=new List<Block>();
 public string FileName;
 byte[] bytes;
 static XElement Val(string key,object val){return new XElement(w+key,new XAttribute(w+"val",val));}
 static string V(XElement p,string key){return p==null?"":(string)p.Elements(w+key).Attributes(w+"val").FirstOrDefault()??"";}
 static int N(XAttribute x,int fallback){int i;return int.TryParse((string)x,out i)?i:fallback;}
 static XElement Ensure(XElement el,string key){var x=el.Element(w+key);if(x==null)el.AddFirst(x=new XElement(w+key));return x;}
 static void Order(XElement x,string keys){
 var priority=keys.Split(' ').Select((k,i)=>new{k,i}).ToDictionary(t=>t.k,t=>t.i);
 var sorted=x.Elements().OrderBy(t=>priority.ContainsKey(t.Name.LocalName)?priority[t.Name.LocalName]:999).ToList();
 x.RemoveNodes();x.Add(sorted);
 }
 static XElement Load(ZipArchive z,string file,bool required=true){
 var entry=z.GetEntry(file);if(entry==null){if(required)throw new InvalidDataException("缺少 "+file+"，请用 Word 另存为标准 .docx 后重试。");return null;}
 using(var stream=entry.Open())using(var rx=XmlReader.Create(stream,new XmlReaderSettings{DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,MaxCharactersInDocument=100000000}))
 return XElement.Load(rx,LoadOptions.PreserveWhitespace);
 }
 static void Write(ZipArchive z,string path,XElement root){
 var e=z.GetEntry(path);if(e!=null)e.Delete();
 using(var st=z.CreateEntry(path,CompressionLevel.Fastest).Open())root.Save(st,SaveOptions.DisableFormatting);
 }
 static string TextIn(XElement x){return string.Concat(x.Descendants(w+"t").Where(t=>!t.Ancestors(w+"txbxContent").Any()).Select(t=>t.Value)).Trim();}
 static bool HasPic(XElement x){return x.Descendants(w+"drawing").Any()||x.Descendants(w+"pict").Any();}
 static int Width(XElement c){return Math.Max(1,N(c.Elements(w+"tcPr").Elements(w+"gridSpan").Attributes(w+"val").FirstOrDefault(),1));}
 static int CountCols(XElement t){return Math.Max(t.Elements(w+"tblGrid").Elements(w+"gridCol").Count(),t.Elements(w+"tr").Select(r=>r.Elements(w+"tc").Sum(xx=>Width(xx))).DefaultIfEmpty().Max());}
 static List<XElement> Blocks(XElement doc){
 var body=doc.Element(w+"body");if(body==null)throw new InvalidDataException("请先另存为普通 Word 文档（.docx），严格 Open XML 格式暂不支持。");
 return body.Descendants().Where(x=>(x.Name==w+"tbl"||x.Name==w+"p")&&!x.Ancestors().Any(y=>y.Name==w+"tbl"||y.Name==w+"p"||y.Name==w+"txbxContent"||y.Name==w+"del"||y.Name==w+"sectPr")).ToList();
 }
 static bool CanJoin(XElement t){
 var row=t.Element(w+"tr");if(row==null)return false;
 var cells=row.Elements(w+"tc").ToList();
 return CountCols(t)==4&&cells.Count>=2&&Width(cells[0])==1&&cells.Sum(xx=>Width(xx))==4&&
 (cells.Count==2||(!row.Descendants(w+"vMerge").Any()&&!row.Descendants(w+"hMerge").Any()&&cells.Skip(2).All(c=>c.Elements().All(q=>q.Name==w+"tcPr"||q.Name==w+"p"))));
 }
 public Engine(string file){
 FileName=Path.GetFullPath(file);
 if(!file.EndsWith(".docx",StringComparison.OrdinalIgnoreCase))throw new InvalidDataException("请拖入 .docx 文件。旧版 .doc 请在 Word 中另存为 .docx。");
 using(var f=new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete))using(var ms=new MemoryStream()){f.CopyTo(ms);bytes=ms.ToArray();}
 using(var z=new ZipArchive(new MemoryStream(bytes),ZipArchiveMode.Read)){
 if(z.Entries.Any(e=>e.FullName.StartsWith("_xmlsignatures/",StringComparison.OrdinalIgnoreCase)))throw new InvalidDataException("已签名文档排版后签名将失效，请先制作未签名副本。");
 var main=Load(z,"word/document.xml");var list=Blocks(main);
 var refs=Load(z,"word/_rels/document.xml.rels",false)??new XElement(rel+"Relationships");var style=Load(z,RelatedPath(refs,"styles"),false)??new XElement(w+"styles");
 var styles=style.Elements(w+"style").Where(x=>x.Attribute(w+"styleId")!=null).GroupBy(x=>(string)x.Attribute(w+"styleId")).ToDictionary(g=>g.Key,g=>g.First());
 var numRoot=Load(z,RelatedPath(refs,"numbering"),false);
 int depth=0;
 var abs=new Dictionary<int,XElement>();
 var numbers=new Dictionary<int,int>();
 if(numRoot!=null){
 foreach(var n in numRoot.Elements(w+"abstractNum"))abs[N(n.Attribute(w+"abstractNumId"),-1)]=n;
 foreach(var n in numRoot.Elements(w+"num"))numbers[N(n.Attribute(w+"numId"),-1)]=N(n.Elements(w+"abstractNumId").Attributes(w+"val").FirstOrDefault(),-1);
 }
 for(int i=0;i<list.Count;i++){
 var x=list[i];var t=TextIn(x);var b=new Block{Index=i+1,Title=t,Pic=HasPic(x),Table=x.Name==w+"tbl",Length=t.Length};Items.Add(b);
 if(b.Table){
 b.Cols=CountCols(x);b.Mergeable=CanJoin(x);var rows=x.Elements(w+"tr").ToList();
 var cells=rows.SelectMany(q=>q.Elements(w+"tc")).Take(6).Select(TextIn).Where(q=>q!="").ToArray();
 b.Title=rows.Count+" 行 × "+b.Cols+" 列     "+string.Join("  │  ",cells);
 var widths=x.Elements(w+"tblGrid").Elements(w+"gridCol").Select(q=>N(q.Attribute(w+"w"),0)).ToArray();
 double ratio=widths.Length==2?(double)widths[0]/Math.Max(1,widths.Sum()):0;
 var first=rows.FirstOrDefault();
 if(b.Mergeable&&first.Elements(w+"tc").Count()==2)Mark(b,19,"四列，首行右侧已合并");
 else if(b.Cols==2&&first!=null){
 string line=TextIn(first);
 if(Regex.IsMatch(line,"^(功能点|功能名称|功能项|功能模块|项目名称).*(说明|描述|内容)")||ratio>=0.60&&ratio<=0.76&&rows.Count>1)Mark(b,17,"双列功能说明或宽左栏");
 else if(Regex.IsMatch(line,"^(样式|示例图|效果图|界面图)")||ratio>0&&ratio<0.24&&b.Pic)Mark(b,18,"双列图文布局或窄左栏");
 else Mark(b,20,"保留现有双列比例");
 }else Mark(b,20,"保留列数与已有合并关系");
 continue;
 }
 var pp=x.Element(w+"pPr");string id=V(pp,"pStyle");XElement s;styles.TryGetValue(id,out s);
 string name=V(s,"name");b.StyleName=name;
 var props=new List<XElement>();var runs=new List<XElement>();
 if(pp!=null)props.Add(pp);
 var run=x.Descendants(w+"r").FirstOrDefault(q=>q.Elements(w+"t").Any(a1=>!string.IsNullOrWhiteSpace(a1.Value)));
 if(run!=null&&run.Element(w+"rPr")!=null)runs.Add(run.Element(w+"rPr"));
 for(int j=0;s!=null&&j<16;j++){
 if(s.Element(w+"pPr")!=null)props.Add(s.Element(w+"pPr"));
 if(s.Element(w+"rPr")!=null)runs.Add(s.Element(w+"rPr"));
 styles.TryGetValue(V(s,"basedOn"),out s);
 }
 int outline=Attr(props,"outlineLvl","val",-1);
 int il=Attr(props.SelectMany(q=>q.Elements(w+"numPr")),"ilvl","val",0);
 int num=Attr(props.SelectMany(q=>q.Elements(w+"numPr")),"numId","val",0);
 string pattern="",fmt="";int aid;XElement definition;
 if(num>0&&numbers.TryGetValue(num,out aid)&&abs.TryGetValue(aid,out definition)){
 var lev=definition.Elements(w+"lvl").FirstOrDefault(q=>N(q.Attribute(w+"ilvl"),0)==il);
 pattern=V(lev,"lvlText");fmt=V(lev,"numFmt");
 b.CaptionNumbered=il==0&&Regex.IsMatch(pattern,@"^(图|表|Figure|Table)",RegexOptions.IgnoreCase);
 if(fmt!="bullet"&&fmt!="none"&&lev!=null){
 b.ListId=num;
 foreach(var lv in definition.Elements(w+"lvl")){
 int k=N(lv.Attribute(w+"ilvl"),-1);
 if(k>=0&&k<9&&V(lv,"numFmt")!="bullet"&&V(lv,"numFmt")!="none")b.NumberLevels|=1<<k;
 }
 }
 }
 b.Size=Attr(runs,"sz","val",0);b.Bold=Enabled(runs,"b");b.Keep=Enabled(props,"keepNext");
 b.Center=props.Select(q=>V(q,"jc")).FirstOrDefault(q=>q!="")=="center";
 b.Indented=Attr(props,"ind","firstLine",0)>0||Attr(props,"ind","firstLineChars",0)>0;
 bool inside=depth>0;
 foreach(var fc in x.Descendants(w+"fldChar")){string kind=(string)fc.Attribute(w+"fldCharType");if(kind=="begin")depth++;if(kind=="end")depth=Math.Max(0,depth-1);}
 string code=string.Join(" ",x.Descendants(w+"instrText").Select(q=>q.Value).Concat(x.Descendants(w+"fldSimple").Select(q=>(string)q.Attribute(w+"instr"))));
 bool protect=inside||depth>0||Regex.IsMatch(code,@"\b(TOC|INDEX)\b",RegexOptions.IgnoreCase)||Regex.IsMatch(name,@"^(toc|目录|index|页眉|页脚)",RegexOptions.IgnoreCase)||x.Ancestors(w+"sdt").Any(u=>u.Descendants(w+"docPartGallery").Any())||Regex.IsMatch(t,@"^目\s*录$|[.·…]{3,}\s*\d+$")||x.Descendants(w+"tab").Any()&&Regex.IsMatch(t,@"\d+$");
 var h=Regex.Match(name,@"([1-9一二三四五六七八九])\s*级标题");
 if(!h.Success)h=Regex.Match(name,@"(?:^|[\s_-])(?:heading|标题)\s*([1-9一二三四五六七八九])(?![0-9a-z])",RegexOptions.IgnoreCase);
 var clean=Normalize(t);var cap=Regex.Match(clean,@"^(图|表|Figure|Fig\.?|Table)\s*([A-Z]?[0-9一二三四五六七八九十百]+(?:[-.－—][0-9]+)*)",RegexOptions.IgnoreCase);
 var seq=Regex.Match(code,@"\bSEQ\s+[""“]?(图|表|Figure|Table)",RegexOptions.IgnoreCase);
 int prefix=NumberLevel(clean);
 b.Literal=prefix>0||cap.Success||seq.Success;
 b.Short=clean.Length>0&&clean.Length<=32&&!Regex.IsMatch(clean,@"[。；！？!?，,;：:]|[.]$|^(请|注意|说明如下|如图|如表|详见|参见|由此|根据|本节介绍|本章介绍|其中|例如|包括|支持|提供|可进行|通过|为了|可以|需要|功能包括)");
 if(t=="")b.Title=b.Pic?"〔独立图片〕":"〔空白段〕";
 if(protect||Regex.IsMatch(t,@"…{2,}\s*\d+$")){Mark(b,0,"目录或跨段域，保留原格式");continue;}
 if(b.Pic&&t==""){Mark(b,Attr(props,"spacing","line",0)==360?13:16,"独立图片及行距");continue;}
 if(t==""||b.Pic){Mark(b,0,t==""?"空段或非文字对象":"图文混排，保留原锚点");continue;}
 if(seq.Success||Regex.IsMatch(pattern,"^(图|表|Figure|Table)",RegexOptions.IgnoreCase)){
 Mark(b,IsTableLabel(seq.Success?seq.Groups[1].Value:pattern)?11:12,"图表编号域或自动题注");continue;}
 if(Regex.IsMatch(name,"图题注|表题注|图注|表注|图标题|表标题")){Mark(b,name.Contains("图")?12:11,"图表题注样式");continue;}
 if(outline==9){Mark(b,10,"Word 大纲明确设为正文",h.Success||prefix>0);continue;}
 if(h.Success||outline>=0&&outline<=8){
 int named=h.Success?"123456789".IndexOf(h.Groups[1].Value)+1:0;
 if(h.Success&&named==0)named="一二三四五六七八九".IndexOf(h.Groups[1].Value)+1;
 int l=outline>=0&&outline<=8?outline+1:named;
 bool conflict=named>0&&named!=l||prefix>0&&prefix!=l;
 Mark(b,l,(outline>=0?"Word 大纲":"标题样式")+" · "+Names[l]+(conflict?"，与样式名或手写编号不一致":""),conflict);continue;
 }
 if(cap.Success&&clean.Length<=85&&!Regex.IsMatch(clean.Substring(cap.Length),@"^\s*(显示|所示|可见|可以看出|列出|展示|说明了|给出|中|为|是|的|表示|反映|如下)|[。！？；]$")){
 Mark(b,IsTableLabel(cap.Groups[1].Value)?11:12,"题注文字编号");continue;}
 if(Regex.IsMatch(name,@"Caption|题注",RegexOptions.IgnoreCase)){b.Caption=true;continue;}
 if(num>0&&fmt!="bullet"&&Regex.IsMatch(pattern,@"%[1-9][.．]%[1-9]|^第%[1-9][章节篇]")&&b.Short){Mark(b,Math.Min(9,il+1),"多级列表编号",true);continue;}
 if(num>0||Regex.IsMatch(name,@"^(Title|Subtitle|标题$|副标题|List|列表)",RegexOptions.IgnoreCase)||Regex.IsMatch(clean,@"^[●•◆▪◦☑√➢]\s*")){Mark(b,0,"已有列表或封面样式");continue;}
 if(prefix>0&&clean.Length<=68&&!Regex.IsMatch(clean,@"[。；！？!?，,;]$")){
 Mark(b,prefix,"文字编号层次");continue;}
 b.Plain=true;
 Mark(b,(name.Contains("两端")||((id==""||V(pp,"jc")=="both")&&Attr(props,"ind","firstLine",0)==480&&Attr(props,"spacing","line",0)==360))?15:10,"正文段落");
 }
 Infer();
 HasToc=TocNode(main)!=null;
 ExistingSections=Sections(main.Element(w+"body")).Count;
 Scan(z,main,list);
 }
 }
 public bool Matched;
 static int Attr(IEnumerable<XElement> source,string child,string key,int d){return N(source.SelectMany(q=>q.Elements(w+child)).Attributes(w+key).FirstOrDefault(),d);}
 static bool Enabled(IEnumerable<XElement> source,string child){
 var p=source.SelectMany(q=>q.Elements(w+child)).FirstOrDefault();
 return p!=null&&!new[]{"false","off","0"}.Contains((string)p.Attribute(w+"val"));
 }
 static string Normalize(string s){return s.Normalize(System.Text.NormalizationForm.FormKC).Replace("\u200b","").Trim();}
 static bool IsTableLabel(string s){return Regex.IsMatch(s,"^(表|Table)",RegexOptions.IgnoreCase);}
 static int NumberLevel(string t){
 if(Regex.IsMatch(t,@"^(?:19|20)\d{2}[年./\- ]|^\d+(?:\.\d+)?\s*(?:%|万元|亿元|元|公里|千米|米|公斤|万次|秒|分钟|小时|天|倍|个|项|人|年|月|日|GB|MB|GHz|kg|mm|cm|km)\b|^\d+(?:\.\d+){3}$|^\d+[.]\d+\s*(?:%|万元|亿元|元|公里|米|小时|倍|公斤)|^\d+\.\d+\.\d+[日号]"))return 0;
 var ch=Regex.Match(t,@"^第\s*[一二三四五六七八九十百零〇两\d]+\s*(部分|篇|章|节|条|款)");
 if(ch.Success)return ch.Groups[1].Value=="节"?2:ch.Groups[1].Value=="条"?3:ch.Groups[1].Value=="款"?4:1;
 if(Regex.IsMatch(t,@"^[一二三四五六七八九十百]+[、.]\s*\S"))return 1;
 if(Regex.IsMatch(t,@"^\([一二三四五六七八九十百]+\)\s*\S"))return 2;
 if(Regex.IsMatch(t,@"^\(\d+\)\s*\S|^\d+\)\s*\S"))return 4;
 var dec=Regex.Match(t,@"^(\d{1,3}(?:\.\d{1,3}){1,8})(?:[、.\s]+|(?=[\u4e00-\u9fff]))\S");
 if(dec.Success)return dec.Groups[1].Value.Count(c=>c=='.')+1;
 if(Regex.IsMatch(t,@"^\d{1,3}(?:[、]|[.](?!\d)|\s+)\s*\S"))return 1;
 return 0;
 }
 static void Mark(Block b,int m,string reason,bool review=false){
 b.Guess=m;b.Reason=reason;b.Review=review;
 b.Category=b.Table?"表格":m==0?"保留":m<=9?"标题":m==11||m==12?"题注":b.Pic?"图片":"正文";
 }
 static bool IsHead(Block b){return b!=null&&b.Guess>0&&b.Guess<=9;}
 void Infer(){
 var active=Items.Where(b=>b.Length>0||b.Pic||b.Table).ToList();
 var typical=active.Where(b=>b.Plain&&!b.Short&&b.Size>0).GroupBy(b=>b.Size).OrderByDescending(g=>g.Count()).Select(g=>g.Key).DefaultIfEmpty(24).First();
 var fontRanks=active.Where(b=>b.Plain&&b.Short&&b.Size>typical).Select(b=>b.Size).Distinct().OrderByDescending(n=>n).Take(9).ToList();
 int lastLevel=0,cnDepth=0;
 var peers=new Dictionary<string,int>();
 for(int i=0;i<active.Count;i++){
 var b=active[i];var prev=i>0?active[i-1]:null;var next=i+1<active.Count?active[i+1]:null;
 bool underPic=prev!=null&&prev.Pic&&!prev.Table&&prev.Length==0;
 bool aboveTable=next!=null&&next.Table;
 bool following=next!=null&&!next.Pic&&!next.Table&&next.Length>0&&!next.Short;
 if(b.Caption){Mark(b,aboveTable||(!underPic&&prev!=null&&prev.Table)?11:12,"题注样式与相邻对象",!aboveTable&&!underPic);continue;}
 if(!b.Plain){
 if(IsHead(b)){
 var text=Normalize(b.Title);
 if(b.Reason=="文字编号层次"){
 if(Regex.IsMatch(text,@"^[一二三四五六七八九十百]+[、.]"))cnDepth=1;
 else if(Regex.IsMatch(text,@"^\([一二三四五六七八九十百]+\)"))cnDepth=2;
 else if(Regex.IsMatch(text,@"^第|^\d+\.\d+"))cnDepth=0;
 else if(Regex.IsMatch(text,@"^\d{1,3}[、.](?!\d)")&&cnDepth>0)
 Mark(b,cnDepth+1,"根据上级中文编号推断数字小节",true);
 else if(Regex.IsMatch(text,@"^\(\d+\)|^\d+\)"))
 Mark(b,cnDepth>0?cnDepth+2:2,"根据编号体系推断括号小节",true);
 }else if(b.Guess<=2)cnDepth=0;
 lastLevel=b.Guess;
 }continue;}
 if(!b.Short)continue;
 if(Regex.IsMatch(Normalize(b.Title),@"^(?:19|20)\d{2}[年./\- ]|^\d+(?:\.\d+)?\s*(?:%|万元|亿元|元|公里|千米|公斤|米|秒|分钟|小时|倍|GB|MB|GHz|kg|mm|cm|km)|^(图|表)\s*\d+"))continue;
 bool oldBody=b.StyleName.StartsWith("简排 BS 正文")||b.StyleName.StartsWith("简排 两端正文");
 if((underPic||aboveTable)&&(!b.Indented||oldBody)&&(!b.Bold||b.Center||b.Size<=typical)){
 Mark(b,underPic?12:11,underPic?"独立图片下方的短行":"表格上方的短行",!b.Center||underPic&&aboveTable);continue;}
 if(b.Center&&prev!=null&&prev.Table&&b.Size<=typical&&!b.Bold){Mark(b,11,"表格下方居中的短行",true);continue;}
 if(b.Indented&&!oldBody||Regex.IsMatch(b.Title,@"^[\d年月日.\s/%\-]+$|[。；！？，、]|^(注|备注|图中|表中|来源|单位|以上|如下|见图|见表|具体为|本次|本项目将|该功能|该模块|该系统|数据来源|保留|已完成|合计|总计|截至|预计)"))continue;
 bool strong=b.Bold||b.Size>typical||b.Keep;
 bool topic=Regex.IsMatch(b.Title,@"(概述|背景|范围|目的|目标|依据|要求|分析|管理|统计|技术|功能|系统|平台|方案|模块|服务|组件|分类|设计|模板|配置|流程|架构|原理|说明|介绍|计划|成果|总结|结论|建议|情况|措施|建设|评价|评估|维护|部署|保障|实现|测试|应用|规范|风险|接口|内容|模型|特点|控制|查询|处理|清单|视图|展示|指标|环境|策略|机制|方法|任务|支持|优化|说明书|可视化|监控|权限|需求)$");
 bool leads=next!=null&&next.Title.StartsWith(b.Title,StringComparison.Ordinal)&&b.Length>=3;
 bool pair=next!=null&&next.Plain&&next.Short&&i+2<active.Count&&!active[i+2].Short&&!active[i+2].Table;
 if(strong||leads||b.Length<=20&&(following&&(topic||b.Length<=10)||pair&&topic)){
 int rank=fontRanks.IndexOf(b.Size);
 string signature=b.StyleName+"|"+b.Size+"|"+b.Bold+"|"+b.Center+"|"+b.Keep;
 int level=rank>=0?rank+1:Math.Max(1,lastLevel);
 if(rank<0&&b.Bold&&fontRanks.Count>0)level=Math.Min(9,fontRanks.Count+1);
 int peer;
 if(strong&&peers.TryGetValue(signature,out peer))level=peer;
 else if(strong)peers[signature]=level;
 Mark(b,level,strong?"短行的字号、加粗或同页设置":leads?"下段以本行主题开头":"短行与后续段落结构",true);
 lastLevel=level;
 }else if(topic||b.Length<=10){Mark(b,10,"短行缺少明确层级，建议核对",true);}
 }
 MatchProfile(active);
 foreach(var b in Items){
 b.Original=(b.Review?"? ":"")+(b.Guess==0?"保留原样":Names[b.Guess]);
 b.Detail=(b.Review?"待复核  ·  ":"")+b.Reason+(b.Literal?"  ·  原文含编号":"")+"\n"+b.Title;
 }
 }
 // Align document roles with the reference. No sample wording or fixed paragraph offsets are used.
 void MatchProfile(List<Block> active){
 var slots=rules.Element("profile").Elements("slot").ToArray();
 int n=active.Count,m=slots.Length;
 if(n<m*0.70||n>m*1.55||active.Count(q=>q.Table||q.Pic&&q.Length==0)<3)return;
 var score=new int[n+1,m+1];var step=new byte[n+1,m+1];
 for(int i=1;i<=n;i++)score[i,0]=-4*i;
 for(int j=1;j<=m;j++)score[0,j]=-4*j;
 for(int i=1;i<=n;i++)for(int j=1;j<=m;j++){
 int match=score[i-1,j-1]+Similarity(active[i-1],slots[j-1]);
 int skip=score[i-1,j]-4,gap=score[i,j-1]-4;
 score[i,j]=Math.Max(match,Math.Max(skip,gap));step[i,j]=(byte)(match==score[i,j]?1:skip==score[i,j]?2:3);
 }
 var pairs=new Dictionary<Block,int>();int anchors=0;
 for(int i=n,j=m;i>0&&j>0;){
 if(step[i,j]==2){i--;continue;}if(step[i,j]==3){j--;continue;}
 var b=active[--i];var slot=slots[--j];
 if(Similarity(b,slot)<3)continue;
 pairs[b]=(int)slot.Attribute("mode");if(b.Table||b.Pic)anchors++;
 }
 if(anchors<3||pairs.Count<0.79*m||pairs.Count<0.72*n)return;
 Matched=true;
 foreach(var e in pairs){
 var b=e.Key;int mode=e.Value;
 if(!b.Accept(mode)||b.Literal||b.Guess==0||(!b.Plain&&!b.Table&&!b.Pic))continue;
 if(b.Table&&mode!=b.Guess&&b.Guess!=20)continue;
 if(b.Table&&mode==19&&b.Guess!=19)continue;
 Mark(b,mode,"与参考稿的段落顺序及图表位置匹配",pairs.Count<m-2&&mode<=9);
 }
 }
 static int Similarity(Block b,XElement s){
 int mode=(int)s.Attribute("mode"),length=(int)s.Attribute("length");
 if(mode>=17)return b.Table&&b.Accept(mode)?(b.Guess==mode?12:7):-20;
 if(mode==13||mode==16)return b.Pic&&!b.Table&&b.Length==0?12:-20;
 if(b.Table||b.Pic||b.Guess==0)return -20;
 int sim=Math.Abs(b.Length-length)<=Math.Max(2,length/5)?2:0;
 if(mode==11||mode==12)return b.Guess==mode?8+sim:-8;
 if(b.Guess==11||b.Guess==12)return -8;
 if(mode<=9)return IsHead(b)||b.Short&&b.Length<=20?5+sim:-9;
 return !b.Short||!IsHead(b)&&b.Length>=12?5+sim:-9;
 }


 const string ppOrder="pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange";
 const string rpOrder="rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange";
 static void FormatP(XElement p,int mode,string key,int num){
 var old=Ensure(p,"pPr");var pp=new XElement(w+"pPr",Val("pStyle",key));
 pp.Add(old.Elements().Where(t=>" pageBreakBefore sectPr pPrChange ".Contains(" "+t.Name.LocalName+" ")));
 if(num>0)pp.Add(new XElement(w+"numPr",Val("ilvl",mode<=9?mode-1:0),Val("numId",num)));
 Order(pp,ppOrder);old.ReplaceWith(pp);
 foreach(var r in p.Descendants(w+"r").Where(r=>r.Ancestors(w+"p").First()==p)){
 if(!r.Elements(w+"t").Any()&&!r.Elements(w+"drawing").Any())continue;
 var pr=r.Element(w+"rPr");if(pr==null)continue;
 pr.Elements().Where(el=>" rFonts sz szCs spacing kern w color i iCs b bCs caps smallCaps ".Contains(" "+el.Name.LocalName+" ")).Remove();
 if(!pr.HasElements)pr.Remove();
 }
 }
 static void Fit(XElement p,long limit){
 foreach(var frame in p.Descendants(wp+"inline")){
 var size=frame.Element(wp+"extent");if(size==null)continue;
 long x=(long?)size.Attribute("cx")??0,y=(long?)size.Attribute("cy")??0;
 if(x<=0||y<=0)continue;double factor=Math.Min(1,Math.Min((double)limit/x,8800000.0/y));if(factor>=1)continue;
 foreach(var e in frame.Descendants(a+"xfrm").Elements(a+"ext").Concat(new[]{size})){
 e.SetAttributeValue("cx",Math.Round(x*factor));e.SetAttributeValue("cy",Math.Round(y*factor));
 }
 }
 }
 static void Table(XElement t,int m,string key,long available){
 if(m==21){foreach(var p in t.Elements(w+"tr").Elements(w+"tc").Elements(w+"p"))FormatP(p,14,key,0);return;}
 var sample=rules.Elements("table").ElementAt(m==20?1:m-17);
 var grid=t.Element(w+"tblGrid");int cols=CountCols(t);
 int[] widths=sample.Element(w+"tblGrid").Elements().Select(e=>N(e.Attribute(w+"w"),0)).ToArray();
 if(m==20){
 widths=t.Elements(w+"tblGrid").Elements(w+"gridCol").Select(e=>Math.Max(1,N(e.Attribute(w+"w"),1))).ToArray();
 if(widths.Length!=cols)widths=Enumerable.Repeat(1,cols).ToArray();
 }
 var prop=new XElement(sample.Element(w+"tblPr"));
 var old=Ensure(t,"tblPr");prop.Add(old.Elements().Where(e=>e.Name==w+"tblCaption"||e.Name==w+"tblDescription"));old.ReplaceWith(prop);
 if(m!=20){var g=new XElement(sample.Element(w+"tblGrid"));if(grid==null)prop.AddAfterSelf(g);else grid.ReplaceWith(g);}
 int ri=0;
 foreach(var row in t.Elements(w+"tr")){
 if(m!=20)row.Elements(w+"tblPrEx").Remove();
 var cells=row.Elements(w+"tc").ToList();
 if(m==19&&ri==0&&cells.Count>2){
 foreach(var other in cells.Skip(2)){
 cells[1].Add(other.Elements().Where(e=>e.Name!=w+"tcPr"));other.Remove();}
 cells=cells.Take(2).ToList();var pr=Ensure(cells[1],"tcPr");pr.Elements(w+"gridSpan").Remove();pr.Add(Val("gridSpan",3));
 }
 var tr=Ensure(row,"trPr");tr.Elements(w+"trHeight").Remove();if(m!=20)tr.Elements(w+"tblHeader").Remove();
 if(m==17)tr.Add(sample.Elements("row").ElementAt(Math.Min(ri,1)).Element(w+"trPr").Elements());
 Order(tr,"cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader tblCellSpacing jc hidden ins del trPrChange");
 int col=N(tr.Elements(w+"gridBefore").Attributes(w+"val").FirstOrDefault(),0);
 foreach(var c in cells){
 var pr=Ensure(c,"tcPr");int span=Width(c);
 double ratio=(double)widths.Skip(col).Take(span).Sum()/Math.Max(1,widths.Sum());
 var model=sample.Elements("row").Last().Elements(w+"tcPr").First();
 if(m==17)model=sample.Elements("row").ElementAt(Math.Min(1,ri)).Elements(w+"tcPr").ElementAt(Math.Min(1,col));
 if(m==18)model=sample.Element("row").Elements(w+"tcPr").ElementAt(Math.Min(1,col));
 if(m==19)model=sample.Elements("row").Last().Elements(w+"tcPr").ElementAt(Math.Min(3,col));
 int pct=(int)Math.Round(5000*ratio);
 if(m!=20&&col+span<=cols)pct=sample.Elements("row").Last().Elements(w+"tcPr").Skip(col).Take(span).Sum(a1=>N(a1.Element(w+"tcW").Attribute(w+"w"),0));
 pr.Elements().Where(e=>" tcW tcBorders shd vAlign hideMark tcMar noWrap ".Contains(" "+e.Name.LocalName+" ")).Remove();
 pr.Add(new XElement(w+"tcW",new XAttribute(w+"w",Math.Max(1,pct)),new XAttribute(w+"type","pct")),model.Element(w+"tcBorders"),model.Element(w+"vAlign"),model.Element(w+"hideMark"));
 Order(pr,"cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark cellIns cellDel cellMerge tcPrChange");
 foreach(var p in c.Elements(w+"p")){FormatP(p,14,key,0);Fit(p,(long)Math.Max(180000,available*ratio-137160));}
 col+=span;
 }
 ri++;
 }
 }





 public class Asset:INotifyPropertyChanged {
 public event PropertyChangedEventHandler PropertyChanged;
 public string Kind{get;set;} public string Place{get;set;} public string State{get;set;}
 public string Name{get;set;} public bool Pick{get;set;} public bool Can{get;set;}
 string prefix;
 public string Prefix{get{return prefix;}set{prefix=value;if(PropertyChanged!=null)PropertyChanged(this,new PropertyChangedEventArgs("Prefix"));}} public string Info{get;set;}
 public string Key,Part,Original;public bool Table,Inside,Existing,Meta;public int Index;
 public Asset Copy(){return (Asset)MemberwiseClone();}
 }
 public List<Asset> Assets=new List<Asset>();
 public Dictionary<string,string> Plan=new Dictionary<string,string>();
 public int Added {get{return Assets.Count(q=>Plan.ContainsKey(q.Key)&&!q.Meta);}}
 static string CleanName(string t){
 t=Regex.Replace(t??"",@"\s+"," ").Trim();
 t=Regex.Replace(t,@"^(?:第[一二三四五六七八九十百\d]+[章节篇]|\d+(?:\.\d+)*[、. ]+|[一二三四五六七八九十]+、)\s*","");
 return t.Length<=38?t:t.Substring(0,char.IsHighSurrogate(t[36])?36:37).TrimEnd()+"…";
 }
 static IEnumerable<XElement> Objects(XElement doc){
 XNamespace v="urn:schemas-microsoft-com:vml";
 foreach(var x in doc.Descendants().Where(q=>q.Name==w+"tbl"||q.Name==a+"blip"||q.Name==v+"imagedata")){
 if(x.Name!=w+"tbl"&&x.Ancestors(w+"tbl").Any())continue;
 if(x.Ancestors().Any(q=>q.Name==w+"del"||q.Name==w+"moveFrom"||q.Name.LocalName=="Fallback"&&q.Parent.Elements().Any(e=>e.Name.LocalName=="Choice"&&e.Descendants(a+"blip").Any())))continue;
 if(x.Name==a+"blip"&&!x.Ancestors().Any(q=>q.Name.LocalName=="pic"||q.Name==w+"drawing"))continue;
 yield return x;
 }
 }
 static XElement Anchor(XElement x){return x.Name==w+"tbl"?x:x.Ancestors(w+"p").FirstOrDefault();}
 static bool InCell(XElement x){return x.Ancestors(w+"tc").Any();}
 static XElement Adjacent(XElement anchor,bool forward){
 var seq=forward?anchor.ElementsAfterSelf():anchor.ElementsBeforeSelf().Reverse();
 return seq.FirstOrDefault(q=>q.Name==w+"tbl"||q.Name==w+"p"&&(TextIn(q)!=""||HasPic(q)));
 }
 static string PrefixPattern(bool table){return table?@"^(?:表|Table)\s*(\d+|[一二三四五六七八九十]+)":@"^(?:图|Figure|Fig\.?)\s*(\d+|[一二三四五六七八九十]+)";}
 static string TableHint(XElement t){
 var first=t.Element(w+"tr");if(first==null)return "";
 return string.Join("、",first.Elements(w+"tc").Select(q=>CleanName(TextIn(q))).Where(q=>q.Length>0&&q.Length<=12).Take(3));
 }
 void Scan(ZipArchive z,XElement main,List<XElement> blocks){
 var indices=blocks.Select((q,i)=>new{q,i}).ToDictionary(t=>t.q,t=>t.i);
 var parts=new List<string>{"word/document.xml"};
 parts.AddRange(z.Entries.Select(e=>e.FullName).Where(n=>Regex.IsMatch(n,@"^word/(header\d*|footer\d*|footnotes|endnotes|comments)\.xml$")));
 var headings=new string[Items.Count];string title="";
 for(int i=0;i<Items.Count;i++){if(IsHead(Items[i]))title=CleanName(Items[i].Title);headings[i]=title;}
 foreach(string part in parts){
 bool body=part=="word/document.xml";
 var doc=body?main:Load(z,part);
 string zone=body?"正文":part.Contains("header")?"页眉":part.Contains("footer")?"页脚":part.Contains("footnotes")?"脚注":part.Contains("endnotes")?"尾注":"批注";
 int serial=0;
 var taken=new HashSet<XElement>();
 foreach(var x in Objects(doc)){
 int index=serial++;var anchor=Anchor(x);if(anchor==null)continue;
 bool table=x.Name==w+"tbl";bool cell=InCell(x),box=x.Ancestors(w+"txbxContent").Any();
 var top=x.AncestorsAndSelf().FirstOrDefault(indices.ContainsKey);int ix=top==null?-1:indices[top];
 var drawing=x.Ancestors(w+"drawing").FirstOrDefault();
 var label=table?x.Elements(w+"tblPr").Elements(w+"tblCaption").FirstOrDefault():drawing==null?null:drawing.Descendants(wp+"docPr").FirstOrDefault();
 string meta=label==null?"":table?(string)label.Attribute(w+"val"):(string)label.Attribute("title")??(string)label.Attribute("descr");
 if(Regex.IsMatch(meta??"",@".*[\\/]|^(Picture|图片|Image|图形)\s*\d+$|\.(png|jpeg|jpg|gif|bmp)$",RegexOptions.IgnoreCase))meta="";
 string context=ix>=0?headings[ix]:"";string hint=CleanName(meta);string source="对象说明";
 if(hint==""&&cell){
 var c=x.Ancestors(w+"tc").First();
 var local=c.Elements(w+"p").Where(p=>!HasPic(p)).Select(TextIn).FirstOrDefault(t=>t.Length>1&&t.Length<=18&&!Regex.IsMatch(t,@"^(图|表)\s*\d|[，。；]"));
 if(local!=null&&!Regex.IsMatch(local,"可调|默认为|可以|都为|支持|如下|设置为"))hint=CleanName(local);source="单元格文字";}
 if(hint==""&&table){hint=TableHint(x);source="首行内容";}
 if(hint==""&&context!=""){hint=context;source="上级标题";}
 if(hint==""){hint=table?"数据汇总":"示意图";source="通用名称";}
 if(!table&&source=="上级标题"&&!hint.EndsWith("图"))hint+="示意图";
 if(table&&source=="首行内容"&&context!="")hint=CleanName(context+"（"+hint+"）");
 bool metaOnly=!body||box||anchor.Ancestors(w+"sdt").Any()||anchor.Parent==null||!(anchor.Parent.Name==w+"body"||anchor.Parent.Name==w+"tc");
 bool floating=!table&&drawing!=null&&drawing.Descendants(wp+"anchor").Any();
 string existing="";
 foreach(bool direction in new[]{!table,table}){
 var p=Adjacent(anchor,direction);
 while(p!=null&&p.Name==w+"p"&&taken.Contains(p))p=Adjacent(p,direction);
 if(p==null||p.Name!=w+"p"||HasPic(p))continue;
 string text=TextIn(p);int j;
 bool known=indices.TryGetValue(p,out j)&&Items[j].Guess==(table?11:12);
 bool explicitLabel=Regex.IsMatch(text,PrefixPattern(table),RegexOptions.IgnoreCase)&&text.Length<=110&&!Regex.IsMatch(text,@"[。！？；]$|^[图表]\s*\d+\s*(显示|列出|所示|展示|表示|说明了)");
 if(known||explicitLabel){existing=text;taken.Add(p);break;}
 }
 if(metaOnly&&!string.IsNullOrWhiteSpace(meta))existing=meta;
 bool has=existing!="";
 if(!has&&Assets.Any(v=>v.Kind==(table?"表格":"图片")&&v.Original==hint&&!v.Existing)){
 string stem=hint;int ordinal=2;
 do{hint=stem+"（"+ordinal+++"）";}while(Assets.Any(v=>v.Original==hint));
 }
 bool can=!has&&(!metaOnly||table||drawing!=null&&label!=null);
 string place=zone+(ix>=0?" #"+(ix+1):" "+Path.GetFileNameWithoutExtension(part))+(box?" 文本框":"")+(cell?" 表内":"")+(floating?" 浮动":"");
 var item=new Asset{Index=index,Part=part,Key=part+"#"+index,Table=table,Inside=cell,Existing=has,Meta=metaOnly,
 Kind=table?"表格":"图片",Can=can,Place=place,Name=has?existing:hint,Original=hint,Pick=can&&!cell&&!metaOnly&&!floating&&(table||TextIn(anchor)==""),
 State=has?"已有名称":!can?"仅识别":metaOnly?"仅对象标题":source,Prefix=has?"保留":metaOnly?"属性":"",
 Info=place+"   "+(table?x.Elements(w+"tr").Count()+" 行 × "+CountCols(x)+" 列":floating?"浮动图片，题注跟随锚点段落":"图片")+(context==""?"":"   所属标题 "+context)+(metaOnly?"   仅写入对象标题属性，不插入可见段落。":"")};
 Assets.Add(item);
 }
 }
 }
 public List<Asset> Draft(){
 var list=Assets.Select(q=>q.Copy()).ToList();
 foreach(var q in list){if(Plan.Count>0)q.Pick=Plan.ContainsKey(q.Key);if(Plan.ContainsKey(q.Key))q.Name=Plan[q.Key];}
 return list;
 }
 public void Number(List<Asset> list){
 foreach(bool table in new[]{false,true}){
 var occupied=new HashSet<int>();int order=0;
 foreach(var b in Items.Where(b=>(b.Mode==0?b.Guess:b.Mode)==(table?11:12))){
 var m=Regex.Match(b.Title,PrefixPattern(table),RegexOptions.IgnoreCase);int k;
 if(m.Success&&int.TryParse(m.Groups[1].Value,out k))occupied.Add(k);else occupied.Add(++order);
 }
 foreach(var q in list.Where(q=>q.Table==table&&q.Existing&&!q.Meta)){
 var m=Regex.Match(q.Name,PrefixPattern(table),RegexOptions.IgnoreCase);int k;
 if(m.Success&&int.TryParse(m.Groups[1].Value,out k))occupied.Add(k);
 }
 int n=1;
 foreach(var q in list.Where(q=>q.Table==table&&!q.Existing&&!q.Meta)){
 q.Prefix="";if(!q.Pick)continue;while(occupied.Contains(n))n++;q.Prefix=(table?"表":"图")+n++;
 }
 }
 }
 int InsertNames(ZipArchive z,XElement main,string pre){
 var draft=Draft();Number(draft);int added=0;
 foreach(var g in draft.Where(q=>Plan.ContainsKey(q.Key)).GroupBy(q=>q.Part)){
 var root=g.Key=="word/document.xml"?main:Load(z,g.Key);
 var objects=Objects(root).ToList();
 foreach(var q in g.OrderByDescending(q=>q.Index)){
 var x=objects[q.Index];var anchor=Anchor(x);
 if(q.Meta){
 if(q.Table){var pr=Ensure(x,"tblPr");pr.Elements(w+"tblCaption").Remove();pr.Add(Val("tblCaption",q.Name));}
 else x.Ancestors(w+"drawing").First().Descendants(wp+"docPr").First().SetAttributeValue("title",q.Name);
 continue;
 }
 int mode=q.Table?11:12;
 var p=new XElement(w+"p",new XElement(w+"r",new XElement(w+"t",q.Prefix+" "+q.Name.Trim())));
 FormatP(p,mode,pre+mode,0);
 if(q.Table){p.Element(w+"pPr").Element(w+"pStyle").AddAfterSelf(new XElement(w+"keepNext"));anchor.AddBeforeSelf(p);}
 else{
 var sec=anchor.Elements(w+"pPr").Elements(w+"sectPr").FirstOrDefault();
 if(sec!=null){sec.Remove();p.Element(w+"pPr").Add(sec);}
 anchor.AddAfterSelf(p);
 }
 if(!q.Inside)added++;
 }
 if(g.Key!="word/document.xml")Write(z,g.Key,root);
 }
 return added;
 }

 public bool ConvertTyped=true;
 static bool StripTyped(XElement p){
 if(p.Descendants(w+"fldChar").Any()||p.Descendants(w+"fldSimple").Any()||p.Descendants(w+"ins").Any()||p.Descendants(w+"del").Any())return false;
 var parts=p.Descendants(w+"t").ToList();
 string text=string.Concat(parts.Select(q=>q.Value));
 var m=Regex.Match(text,@"^\s*(?:第\s*[一二三四五六七八九十百零〇两\d]+\s*(?:部分|篇|章|节|条|款)|[一二三四五六七八九十百]+[、.．]|[（(][一二三四五六七八九十百\d]+[)）]|\d+[)）]|\d{1,3}(?:[.．]\d{1,3}){1,8}(?=[、.．\s\u4e00-\u9fff])|\d{1,3}(?=[、.．\s]))[、.．]?\s*(?=\S)");
 if(!m.Success||NumberLevel(Normalize(text))==0)return false;
 int left=m.Length;
 foreach(var t in parts){int n=Math.Min(left,t.Value.Length);t.Value=t.Value.Substring(n);left-=n;if(left==0)break;}
 foreach(var tab in p.Descendants(w+"tab").Where(q=>q.Parent.Name==w+"r").ToList()){
 if(tab.Ancestors(w+"p").First().Descendants(w+"t").TakeWhile(q=>XNode.DocumentOrderComparer.Compare(q,tab)<0).All(q=>string.IsNullOrWhiteSpace(q.Value)))tab.Remove();
 }
 return true;
 }
 static string[] Native(XElement styles,XElement number,string pre,int num){
 var ids=new string[10];
 var abs=number.Elements(w+"abstractNum").First(t=>(string)t.Attribute(w+"abstractNumId")==V(number.Elements(w+"num").First(x=>N(x.Attribute(w+"numId"),0)==num),"abstractNumId"));
 for(int i=1;i<=9;i++){
 var old=styles.Elements(w+"style").FirstOrDefault(t=>(string)t.Attribute(w+"type")=="paragraph"&&Regex.IsMatch(V(t,"name"),"^(heading|标题)\\s*"+i+"$",RegexOptions.IgnoreCase));
 string id=old==null?"Heading"+i:(string)old.Attribute(w+"styleId");
 if(old==null&&styles.Elements(w+"style").Any(t=>(string)t.Attribute(w+"styleId")==id))id=pre+"H"+i;
 ids[i]=id;
 var st=Style(i,pre);st.SetAttributeValue(w+"styleId",id);st.Attribute(w+"customStyle").Remove();
 st.Element(w+"name").SetAttributeValue(w+"val","heading "+i);
 var props=st.Element(w+"pPr");props.Add(new XElement(w+"numPr",Val("ilvl",i-1),Val("numId",num)));Order(props,ppOrder);
 if(old!=null){var link=old.Element(w+"link");if(link!=null&&V(old,"link")!="")st.Element(w+"next").AddAfterSelf(new XElement(link));old.ReplaceWith(st);}else styles.Add(st);
 abs.Elements(w+"lvl").First(t=>N(t.Attribute(w+"ilvl"),0)==i-1).Element(w+"pStyle").SetAttributeValue(w+"val",id);
 }
 return ids;
 }
 public class LayoutOptions {
 public bool Toc,Links=true,ShowPages=true,Refresh=true;
 public int Depth=6,Position,PageMode,Start=1,Style,Align=1,Format,Where,Front;
 public string Title="目录";
 public bool Active{get{return Toc||PageMode!=0;}}
 public LayoutOptions Copy(){return (LayoutOptions)MemberwiseClone();}
 }
 public LayoutOptions Layout=new LayoutOptions();
 public bool HasToc;
 public int ExistingSections;
 public string LayoutMessage="";
 static bool TocCode(string x){return Regex.IsMatch(x??"",@"^\s*TOC(?:\s|$)",RegexOptions.IgnoreCase)&&!Regex.IsMatch(x,@"\\[ca]\s",RegexOptions.IgnoreCase);}
 static XElement TocNode(XElement root){return root.Descendants().FirstOrDefault(e=>e.Name==w+"instrText"&&TocCode(e.Value)||e.Name==w+"fldSimple"&&TocCode((string)e.Attribute(w+"instr")));}
 static XElement Run(string str){return new XElement(w+"r",new XElement(w+"t",new XAttribute(XNamespace.Xml+"space","preserve"),str));}
 static XElement FC(string t){var e=new XElement(w+"fldChar",new XAttribute(w+"fldCharType",t));if(t=="begin")e.SetAttributeValue(w+"dirty","true");return new XElement(w+"r",e);}
 static XElement Instr(string str){return new XElement(w+"r",new XElement(w+"instrText",new XAttribute(XNamespace.Xml+"space","preserve")," "+str+" "));}
 static void Field(XElement p,string code,string cached){p.Add(FC("begin"),Instr(code),FC("separate"),Run(cached),FC("end"));}
 const string secOrder="headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange";
 static List<XElement> Sections(XElement body){return body.Descendants(w+"sectPr").Where(q=>q.Parent==body||q.Parent.Name==w+"pPr"&&!q.Ancestors(w+"pPrChange").Any()&&!q.Ancestors(w+"txbxContent").Any()).ToList();}
 static XElement BreakBefore(XElement body,XElement point){
 var prev=point.ElementsBeforeSelf().LastOrDefault(t=>t.Name==w+"p"||t.Name==w+"tbl"||t.Name==w+"sdt");
 if(prev==null)return null;
 var sec=prev.Elements(w+"pPr").Elements(w+"sectPr").FirstOrDefault();
 if(sec!=null)return sec;
 var original=Sections(body).First(q=>XNode.DocumentOrderComparer.Compare(q,point)>0);
 sec=new XElement(original);
 var br=new XElement(w+"p",new XElement(w+"pPr",new XElement(w+"spacing",new XAttribute(w+"line",20),new XAttribute(w+"lineRule","exact")),sec));
 point.AddBeforeSelf(br);
 return sec;
 }
 static XElement Top(XElement node,XElement body){return node.AncestorsAndSelf().First(e=>e.Parent==body);}
 static void FooterText(XElement p,int style){
 if(style==1)p.Add(Run("— "));
 if(style>=2)p.Add(Run("第 "));
 Field(p,"PAGE","1");
 if(style==1)p.Add(Run(" —"));
 if(style>=2)p.Add(Run(" 页"));
 if(style==3){p.Add(Run(" / 共 "));Field(p,"NUMPAGES","1");p.Add(Run(" 页"));}
 }
 static bool PageCode(string s){return Regex.IsMatch(s??"", @"^\s*(PAGE|NUMPAGES|SECTIONPAGES)(\s|$)",RegexOptions.IgnoreCase);}
 static bool ClearPages(XElement root){
 bool changed=false;
 foreach(var p in root.Descendants(w+"p").ToList()){
 var fields=p.Descendants().Where(t=>t.Ancestors(w+"p").FirstOrDefault()==p&&(t.Name==w+"instrText"||t.Name==w+"fldSimple")).ToList();
 if(!fields.Any(f=>PageCode(f.Name==w+"fldSimple"?(string)f.Attribute(w+"instr"):f.Value)))continue;
 var remove=new HashSet<XElement>();
 foreach(var f in fields){
 if(!PageCode(f.Name==w+"fldSimple"?(string)f.Attribute(w+"instr"):f.Value))continue;
 if(f.Name==w+"fldSimple"){remove.Add(f);continue;}
 var r=f.Parent;var runset=r.Parent.Elements(w+"r").ToList();int i=runset.IndexOf(r);if(i<0)continue;
 int start=i,end=i;
 while(start>=0&&!runset[start].Elements(w+"fldChar").Any(e=>(string)e.Attribute(w+"fldCharType")=="begin"))start--;
 while(end<runset.Count&&!runset[end].Elements(w+"fldChar").Any(e=>(string)e.Attribute(w+"fldCharType")=="end"))end++;
 if(start<0||end==runset.Count)continue;
 foreach(var t in runset.Skip(start).Take(end-start+1))remove.Add(t);
 }
 if(remove.Count==0)continue;
 changed=true;foreach(var e in remove)e.Remove();
 if(!HasPic(p)&&!p.Descendants(w+"fldChar").Any()&&Regex.IsMatch(TextIn(p),@"^[\s第页共/—–\-·（）()|,，]*$")){
 if(p.Parent!=null&&p.Parent.Name!=w+"tc")p.Remove();else p.Elements(w+"r").Remove();
 }
 }
 return changed;
 }
 static void WriteFurniture(ZipArchive z,XElement refs,XElement types,XElement section,string kind,string type,string original,bool add,int align,int style){
 string path=original;
 var root=path==null?new XElement(w+(kind=="footer"?"ftr":"hdr"),new XAttribute(XNamespace.Xmlns+"w",w.NamespaceName)):Load(z,path);
 bool changed=ClearPages(root);
 if(!add&&!changed)return;
 if(add){
 var p=new XElement(w+"p",new XElement(w+"pPr",new XElement(w+"spacing",new XAttribute(w+"before",0),new XAttribute(w+"after",0),new XAttribute(w+"line",240),new XAttribute(w+"lineRule","auto")),new XElement(w+"ind",new XAttribute(w+"firstLine",0)),Val("jc",new[]{"left","center","right"}[align])));
 FooterText(p,style);
 foreach(var r in p.Elements(w+"r"))r.AddFirst(new XElement(w+"rPr",new XElement(w+"rFonts",new XAttribute(w+"ascii","Times New Roman"),new XAttribute(w+"eastAsia","宋体")),Val("sz",21)));
 if(root.Elements(w+"p").Count()==1&&!root.Element(w+"p").Elements().Any(q=>q.Name!=w+"pPr"))root.Element(w+"p").Remove();
 root.Add(p);
 }
 if(!root.HasElements)root.Add(new XElement(w+"p"));
 string uid=Guid.NewGuid().ToString("N").Substring(0,12),id="rJP"+uid,file=kind+"JP"+uid+".xml";
 Write(z,"word/"+file,root);
 if(path!=null){var rels=Load(z,RelPath(path),false);if(rels!=null){foreach(var r in rels.Elements().Where(e=>(string)e.Attribute("TargetMode")!="External"))r.SetAttributeValue("Target","/"+ResolvePart(path,(string)r.Attribute("Target")));Write(z,RelPath("word/"+file),rels);}}
 XNamespace rr="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
 refs.Add(new XElement(rel+"Relationship",new XAttribute("Id",id),new XAttribute("Type",rr.NamespaceName+"/"+kind),new XAttribute("Target",file)));
 types.Add(new XElement(ct+"Override",new XAttribute("PartName","/word/"+file),new XAttribute("ContentType","application/vnd.openxmlformats-officedocument.wordprocessingml."+kind+"+xml")));
 section.Elements(w+(kind+"Reference")).Where(q=>(string)q.Attribute(w+"type")==type).Remove();
 section.Add(new XElement(w+(kind+"Reference"),new XAttribute(w+"type",type),new XAttribute(rr+"id",id)));
 }
 void ApplyLayout(ZipArchive z,XElement body,List<XElement> list,XElement refs,XElement types){
 var opt=Layout;if(!opt.Active)return;
 if(body.Element(w+"sectPr")==null)body.Add(new XElement(w+"sectPr"));
 var settings=Load(z,RelatedPath(refs,"settings"),false)??new XElement(w+"settings");
 var toc=TocNode(body);XElement split=null;
 if(opt.Toc||opt.PageMode==2&&toc!=null){
 int headings=0;
 for(int i=0;i<Items.Count;i++){
 var b=Items[i];int lv=b.Mode==0?b.Guess:b.Mode;
 if(lv<1||lv>opt.Depth||b.Table)continue;
 headings++;
 if(opt.Toc&&b.Mode==0){
 var pp=Ensure(list[i],"pPr");pp.Elements(w+"outlineLvl").Remove();pp.Add(Val("outlineLvl",lv-1));Order(pp,ppOrder);
 }}
 if(opt.Toc&&headings==0)throw new InvalidOperationException("所选目录范围内没有标题。请调整目录级数或先给正文指定标题级别。");
 string code="TOC \\o \"1-"+opt.Depth+"\" \\u"+(opt.Links?" \\h":"")+(opt.ShowPages?"":" \\n");
 if(toc!=null){
 if(opt.Toc){
 if(toc.Name==w+"fldSimple"){toc.SetAttributeValue(w+"instr"," "+code+" ");toc.SetAttributeValue(w+"dirty","true");}
 else{
 var field=toc.Ancestors(w+"p").First();
 var nodes=field.Descendants().ToList();
 var first=nodes.TakeWhile(t=>t!=toc).LastOrDefault(t=>t.Name==w+"fldChar"&&(string)t.Attribute(w+"fldCharType")=="begin");
 if(first!=null)first.SetAttributeValue(w+"dirty","true");
 foreach(var q in nodes.SkipWhile(t=>t!=toc).Skip(1).TakeWhile(t=>t.Name!=w+"fldChar").Where(t=>t.Name==w+"instrText"))q.Value="";
 toc.Value=" "+code+" ";
 }
 }
 if(opt.PageMode==2){
 var wrapper=toc.Ancestors(w+"sdt").FirstOrDefault(t=>t.Parent==body);
 XElement after=null;
 if(wrapper!=null)after=wrapper.ElementsAfterSelf().FirstOrDefault(t=>t.Name==w+"p"||t.Name==w+"tbl"||t.Name==w+"sdt");
 else{
 int nest=1;
 foreach(var e in body.Descendants().SkipWhile(q=>q!=toc).Skip(1).Where(q=>q.Name==w+"fldChar")){
 string typ=(string)e.Attribute(w+"fldCharType");if(typ=="begin")nest++;else if(typ=="end"&&--nest==0){after=Top(e,body).ElementsAfterSelf().FirstOrDefault(t=>t.Name==w+"p"||t.Name==w+"tbl");break;}
 }}
 if(after==null)throw new InvalidOperationException("无法确定旧目录末尾，请在正文选中首段，页码范围选“从选中段落开始”。");
 split=after.Elements(w+"pPr").Elements(w+"sectPr").FirstOrDefault()??BreakBefore(body,after);
 }
 }else{
 var anchor=Top(list[Math.Max(0,opt.Position)],body);
 var title=new XElement(w+"p",new XElement(w+"pPr",new XElement(w+"keepNext"),new XElement(w+"spacing",new XAttribute(w+"after",300)),Val("jc","center"),Val("outlineLvl",9)),new XElement(w+"r",new XElement(w+"rPr",new XElement(w+"rFonts",new XAttribute(w+"eastAsia","宋体")),new XElement(w+"b"),Val("sz",32)),new XElement(w+"t",opt.Title)));
 var p=new XElement(w+"p",new XElement(w+"pPr",Val("outlineLvl",9)),FC("begin"),Instr(code),FC("separate"));
 int mark=body.Descendants(w+"bookmarkStart").Select(q=>N(q.Attribute(w+"id"),0)).DefaultIfEmpty().Max();
 int line=0;string token="JPtoc"+Guid.NewGuid().ToString("N").Substring(0,7);
 for(int i=0;i<Items.Count;i++){
 var item=Items[i];int lvl=item.Mode==0?item.Guess:item.Mode;
 if(lvl<1||lvl>opt.Depth||item.Table)continue;
 if(line++>0)p.Add(new XElement(w+"r",new XElement(w+"br")));
 var label=Run(new string('　',lvl-1)+TextIn(list[i]));
 if(opt.Links){
 string name=token+"_"+i;mark++;
 Ensure(list[i],"pPr").AddAfterSelf(new XElement(w+"bookmarkStart",new XAttribute(w+"id",mark),new XAttribute(w+"name",name)));
 list[i].Add(new XElement(w+"bookmarkEnd",new XAttribute(w+"id",mark)));
 p.Add(new XElement(w+"hyperlink",new XAttribute(w+"anchor",name),label));
 }else p.Add(label);
 }
 p.Add(FC("end"));
 anchor.AddBeforeSelf(title,p);
 if(opt.Position>0)title.Element(w+"pPr").Element(w+"keepNext").AddAfterSelf(new XElement(w+"pageBreakBefore"));
 split=BreakBefore(body,anchor);
 }
 }
 if(opt.PageMode==2&&split==null)throw new InvalidOperationException("请先启用目录生成，或改用“从选中段落开始”。");
 if(opt.PageMode==3)split=BreakBefore(body,Top(list[opt.Front],body));
 if(opt.PageMode!=0){
 var secs=Sections(body);int start=split==null?0:secs.IndexOf(split)+1;
 bool even=settings.Element(w+"evenAndOddHeaders")!=null;
 var inherited=new Dictionary<string,string>();
 XNamespace rr="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
 for(int k=0;k<secs.Count;k++){
 var sec=secs[k];bool on=k>=start&&opt.PageMode!=4;
 if(on){
 sec.Elements(w+"pgNumType").Remove();var pg=new XElement(w+"pgNumType",new XAttribute(w+"fmt",new[]{"decimal","lowerRoman","upperRoman"}[opt.Format]));
 if(k==start)pg.SetAttributeValue(w+"start",opt.Start);sec.Add(pg);
 if(k==start&&split!=null){sec.Elements(w+"type").Remove();sec.Add(Val("type","nextPage"));}
 }
 foreach(string kind in new[]{"header","footer"}){
 foreach(string type in new[]{"default","first","even"}){
 string key=kind+type;
 var link=sec.Elements(w+(kind+"Reference")).FirstOrDefault(q=>(string)q.Attribute(w+"type")==type);
 if(link!=null){
 string id=(string)link.Attribute(rr+"id");var relation=refs.Elements().FirstOrDefault(t=>(string)t.Attribute("Id")==id);
 if(relation==null)throw new InvalidDataException("页眉页脚引用缺失，请用 Word 另存后重试。");
 string target=(string)relation.Attribute("Target");inherited[key]=ResolvePart("word/document.xml",target);
 }
 string path;inherited.TryGetValue(key,out path);
 bool visible=type=="default"||type=="even"&&even||type=="first"&&sec.Element(w+"titlePg")!=null;
 bool add=on&&visible&&kind==(opt.Where==0?"footer":"header");
 if(path!=null||add)WriteFurniture(z,refs,types,sec,kind,type,path,add,opt.Align,opt.Style);
 }}
 Order(sec,secOrder);
 }}
 }


 static byte[] RefreshContents(byte[] data){
 string tmp=Path.Combine(Path.GetTempPath(),"JianPai-"+Guid.NewGuid().ToString("N")+".docx");
 dynamic app=null,doc=null;
 try{
 var type=Type.GetTypeFromProgID("Word.Application");if(type==null)return null;
 using(var z=new ZipArchive(new MemoryStream(data),ZipArchiveMode.Read)){
 if(z.Entries.Any(e=>e.FullName.EndsWith("vbaProject.bin",StringComparison.OrdinalIgnoreCase)))return null;
 foreach(var e in z.Entries.Where(x=>x.FullName.EndsWith(".rels"))){
 if(Load(z,e.FullName).Elements().Any(r=>(string)r.Attribute("TargetMode")=="External"&&!((string)r.Attribute("Type")??"").EndsWith("/hyperlink")))return null;
 }}
 File.WriteAllBytes(tmp,data);app=Activator.CreateInstance(type);app.Visible=false;app.DisplayAlerts=0;app.AutomationSecurity=3;
 doc=app.Documents.Open(FileName:tmp,ReadOnly:false,AddToRecentFiles:false,Visible:false,ConfirmConversions:false);
 if(doc.TablesOfContents.Count<1)return null;
 doc.Repaginate();doc.TablesOfContents[1].Update();doc.Repaginate();doc.TablesOfContents[1].UpdatePageNumbers();doc.Save();
 doc.Close(0);doc=null;
 var bytes=File.ReadAllBytes(tmp);using(var zipped=new ZipArchive(new MemoryStream(bytes),ZipArchiveMode.Read)){
 var main=Load(zipped,"word/document.xml");if(TocNode(main)==null||TextIn(main).Contains("请右键更新整个目录"))return null;
 }
 return bytes;
 }catch(Exception ex){throw new IOException("Word 刷新目录失败。",ex);}
 finally{
 try{if(doc!=null)doc.Close(0);}catch{}
 try{if(app!=null)app.Quit(0);}catch{}
 try{if(File.Exists(tmp))File.Delete(tmp);}catch{}
 }
 }


 const string officeRel="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
 static string ResolvePart(string owner,string target){
 if(string.IsNullOrWhiteSpace(target))throw new InvalidDataException(owner+" 空关系目标");
 var uri=new Uri(new Uri("http://package/"+owner),target);
 if(uri.Host!="package")throw new InvalidDataException(owner+" 非包内目标 "+target);
 return uri.AbsolutePath.TrimStart('/');
 }
 static string RelPath(string owner){int i=owner.LastIndexOf('/')+1;return owner.Substring(0,i)+"_rels/"+owner.Substring(i)+".rels";}
 static string RelatedPath(XElement refs,string kind){
 var found=refs.Elements(rel+"Relationship").Where(r=>(string)r.Attribute("Type")==officeRel+"/"+kind).ToArray();
 if(found.Length>1)throw new InvalidDataException("word/document.xml 重复关系 "+kind);
 return found.Length==0?"word/"+kind+".xml":ResolvePart("word/document.xml",(string)found[0].Attribute("Target"));
 }
 static readonly uint[] crcTable=Enumerable.Range(0,256).Select(i=>{uint c=(uint)i;for(int k=0;k<8;k++)c=(c&1)==0?c>>1:(c>>1)^0xedb88320u;return c;}).ToArray();
 static void CheckZip(Stream stream,ZipArchive zip){
 // The exporter builds a byte array, so ZIP64 packages exceed the supported output range.
 var reader=new BinaryReader(stream,System.Text.Encoding.UTF8,true);
 long end=stream.Length-22,limit=Math.Max(0,end-65535);
 for(;end>=limit;end--){stream.Position=end;if(reader.ReadUInt32()!=0x06054b50)continue;stream.Position=end+20;if(end+22+reader.ReadUInt16()==stream.Length)break;}
 if(end<limit)throw new InvalidDataException("ZIP 中央目录结尾缺失");
 stream.Position=end+16;long next=reader.ReadUInt32();byte[] buffer=new byte[65536];
 foreach(var entry in zip.Entries){
 stream.Position=next;if(reader.ReadUInt32()!=0x02014b50)throw new InvalidDataException("ZIP 中央目录异常 "+entry.FullName);
 stream.Position=next+16;uint expected=reader.ReadUInt32();stream.Position=next+28;
 next+=46L+reader.ReadUInt16()+reader.ReadUInt16()+reader.ReadUInt16();
 uint crc=uint.MaxValue;long count=0;
 using(var source=entry.Open()){int n;while((n=source.Read(buffer,0,buffer.Length))!=0){count+=n;for(int i=0;i<n;i++)crc=crcTable[(crc^buffer[i])&255]^(crc>>8);}}
 if(count!=entry.Length||~crc!=expected)throw new InvalidDataException("ZIP 长度或 CRC 校验失败 "+entry.FullName);
 }
 }
 static void ValidateOutput(Stream stream){
 using(var zip=new ZipArchive(stream,ZipArchiveMode.Read,true)){
 CheckZip(stream,zip);var types=Load(zip,"[Content_Types].xml");
 if(types.Name!=ct+"Types")throw new InvalidDataException("[Content_Types].xml 根元素异常");
 var overrides=types.Elements(ct+"Override").ToDictionary(e=>((string)e.Attribute("PartName")).TrimStart('/'),e=>(string)e.Attribute("ContentType"));
 var defaults=types.Elements(ct+"Default").ToDictionary(e=>(string)e.Attribute("Extension"),e=>(string)e.Attribute("ContentType"),StringComparer.OrdinalIgnoreCase);
 var names=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
 foreach(var entry in zip.Entries){
 string p=entry.FullName;if(p.EndsWith("/"))continue;
 if(!names.Add(p))throw new InvalidDataException("ZIP 部件重名 "+p);
 if(p=="[Content_Types].xml")continue;
 string mime;if(!overrides.TryGetValue(p,out mime)&&!defaults.TryGetValue(p.Substring(p.LastIndexOf('.')+1),out mime)||string.IsNullOrWhiteSpace(mime))throw new InvalidDataException("缺少内容类型 "+p);
 if(p.EndsWith(".rels")){
 string owner=p=="_rels/.rels"?"":p.Replace("/_rels/","/").Substring(0,p.Replace("/_rels/","/").Length-5);
 var ids=new HashSet<string>();var relationships=Load(zip,p);
 if(relationships.Name!=rel+"Relationships")throw new InvalidDataException(p+" 根元素错误");
 foreach(var r in relationships.Elements()){
 string id=(string)r.Attribute("Id");if(string.IsNullOrEmpty(id)||!ids.Add(id))throw new InvalidDataException(p+" 重复或空 Id "+id);
 if((string)r.Attribute("TargetMode")!="External"){string dest=ResolvePart(owner,(string)r.Attribute("Target"));if(zip.GetEntry(dest)==null)throw new InvalidDataException(p+" "+id+" 缺少 "+dest);}
 }
 }else if(mime.EndsWith("+xml")||mime.EndsWith("/xml")){
 var root=Load(zip,p);var attrs=root.DescendantsAndSelf().Attributes().Where(a=>a.Name.NamespaceName==officeRel).ToArray();
 if(attrs.Length>0){var rs=Load(zip,RelPath(p),false);var ids=new HashSet<string>(rs==null?Enumerable.Empty<string>():rs.Elements().Select(r=>(string)r.Attribute("Id")));foreach(var a in attrs)if(!ids.Contains(a.Value))throw new InvalidDataException(p+" "+a.Name.LocalName+" 引用缺失 "+a.Value);}
 }
 }
  var packageRefs=Load(zip,"_rels/.rels");
 if(!packageRefs.Elements(rel+"Relationship").Any(r=>(string)r.Attribute("Type")==officeRel+"/officeDocument"&&ResolvePart("",(string)r.Attribute("Target"))=="word/document.xml"))throw new InvalidDataException("主文档关系缺失");
 var body=Load(zip,"word/document.xml").Element(w+"body");
 if(body==null||body.Elements(w+"sectPr").Any(e=>e.ElementsAfterSelf().Any()))throw new InvalidDataException("word/document.xml 正文分节结构错误");
 var refs=Load(zip,"word/_rels/document.xml.rels");var numbering=Load(zip,RelatedPath(refs,"numbering"),false);
 if(numbering!=null){var abs=numbering.Elements(w+"abstractNum").ToDictionary(e=>(string)e.Attribute(w+"abstractNumId"));var nums=numbering.Elements(w+"num").ToDictionary(e=>(string)e.Attribute(w+"numId"));foreach(var n in nums.Values)if(!abs.ContainsKey(V(n,"abstractNumId")))throw new InvalidDataException("numbering.xml 编号模板引用缺失");}
 }
 }
 static void Stage(string path,byte[] data){using(var f=new FileStream(path,FileMode.CreateNew,FileAccess.Write,FileShare.None)){f.Write(data,0,data.Length);f.Flush(true);}}
 void Publish(string target,byte[] data){
 string token=Guid.NewGuid().ToString("N"),tmp=target+"."+token+".tmp",backup=target+".原稿备份."+token+".docx",bt=backup+".tmp";
 try{Stage(tmp,data);using(var f=File.OpenRead(tmp))ValidateOutput(f);
 Stage(bt,bytes);File.Move(bt,backup);File.Move(tmp,target);LayoutMessage+="\n原稿备份："+backup;
 }finally{if(File.Exists(tmp))File.Delete(tmp);if(File.Exists(bt))File.Delete(bt);}
 }
 public void Save(string target,bool page,bool autoNumbers){
 try{SaveCore(target,page,autoNumbers);}catch(Exception e){
 string log=Path.Combine(Path.GetTempPath(),"JianPai-"+Guid.NewGuid().ToString("N")+".log");
 try{File.WriteAllText(log,DateTime.Now+"\r\n"+e.ToString());}catch(IOException){throw new IOException("导出失败，日志写入也失败："+e.Message,e);}
 throw new IOException(e.Message+"\n诊断日志："+log,e);
 }}

 static XElement Part(ZipArchive z,string name,XElement relations,XElement types){
 var path=RelatedPath(relations,name);var part=Load(z,path,false);
 if(part==null){
 part=new XElement(w+name,new XAttribute(XNamespace.Xmlns+"w",w.NamespaceName));
 if(!relations.Elements().Any(e=>(string)e.Attribute("Target")==name+".xml"))
 relations.Add(new XElement(rel+"Relationship",new XAttribute("Id","r"+Guid.NewGuid().ToString("N")),new XAttribute("Type","http://schemas.openxmlformats.org/officeDocument/2006/relationships/"+name),new XAttribute("Target",name+".xml")));
 if(!types.Elements().Any(e=>(string)e.Attribute("PartName")=="/"+path))
 types.Add(new XElement(ct+"Override",new XAttribute("PartName","/"+path),new XAttribute("ContentType","application/vnd.openxmlformats-officedocument.wordprocessingml."+name+"+xml")));
 }
 return part;
 }
 static int AddNum(XElement number,int kind,string pre){
 int id=number.Elements(w+"abstractNum").Select(e=>N(e.Attribute(w+"abstractNumId"),0)).DefaultIfEmpty(-1).Max()+1;
 int num=number.Elements(w+"num").Select(e=>N(e.Attribute(w+"numId"),0)).DefaultIfEmpty().Max()+1;
 var abs=new XElement(rules.Elements(w+"abstractNum").ElementAt(kind));
 abs.SetAttributeValue(w+"abstractNumId",id);
 abs.Element(w+"nsid").SetAttributeValue(w+"val",Guid.NewGuid().ToString("N").Substring(0,8).ToUpper());
 foreach(var l in abs.Elements(w+"lvl"))l.Element(w+"pStyle").SetAttributeValue(w+"val",pre+(kind==1?1+N(l.Attribute(w+"ilvl"),0):kind==0?11:12));
 var first=number.Elements().FirstOrDefault(e=>e.Name==w+"num"||e.Name==w+"numIdMacAtCleanup");if(first==null)number.Add(abs);else first.AddBeforeSelf(abs);
 var ins=new XElement(w+"num",new XAttribute(w+"numId",num),Val("abstractNumId",id));
 var last=number.Element(w+"numIdMacAtCleanup");if(last==null)number.Add(ins);else last.AddBeforeSelf(ins);return num;
 }
 static XElement Style(int m,string pre){
 var s=new XElement(rules.Elements(w+"style").ElementAt(m-1));s.Attribute("id").Remove();
 s.SetAttributeValue(w+"type","paragraph");s.SetAttributeValue(w+"customStyle","1");s.SetAttributeValue(w+"styleId",pre+m);
 s.AddFirst(Val("name","简排 "+Names[m]+" · JP"+pre.Substring(2,4)),Val("next",pre+(m==13||m==16?12:m==14?14:10)),new XElement(w+"qFormat"));
 var p=s.Element(w+"pPr");var r=s.Element(w+"rPr");
 if(r.Element(w+"kern")==null)r.Add(Val("kern",2));
 if(r.Element(w+"lang")==null)r.Add(new XElement(w+"lang",new XAttribute(w+"val","en-US"),new XAttribute(w+"eastAsia","zh-CN"),new XAttribute(w+"bidi","ar-SA")));
 if(p.Element(w+"ind")==null)p.Add(new XElement(w+"ind",new XAttribute(w+"left",0),new XAttribute(w+"firstLine",0)));
 Order(p,ppOrder);Order(r,rpOrder);return s;
 }
 void SaveCore(string target,bool page,bool autoNumbers){
 target=Path.GetFullPath(target);
 if(string.Equals(target,FileName,StringComparison.OrdinalIgnoreCase)||File.Exists(target))throw new IOException("请使用新的文件名。为保护原稿，软件不覆盖已有文件。");
 if(!target.EndsWith(".docx",StringComparison.OrdinalIgnoreCase))throw new IOException("请使用 .docx 扩展名。");
 int inserted=0;
 using(var mem=new MemoryStream()){
 mem.Write(bytes,0,bytes.Length);mem.Position=0;
 using(var z=new ZipArchive(mem,ZipArchiveMode.Update,true)){
 var doc=Load(z,"word/document.xml");var body=doc.Element(w+"body");
 var relations=Load(z,"word/_rels/document.xml.rels",false)??new XElement(rel+"Relationships");
 var types=Load(z,"[Content_Types].xml");
 var list=Blocks(doc);
 if(page){
 if(body.Element(w+"sectPr")==null)body.Add(new XElement(w+"sectPr"));
 foreach(var sec in body.Descendants(w+"sectPr").Where(s=>s.Parent==body||s.Parent.Name==w+"pPr")){
 foreach(string k in new[]{"pgSz","pgMar","cols","docGrid"}){sec.Elements(w+k).Remove();sec.Add(rules.Element(w+k));}
 Order(sec,"headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange");
 }
 var settings=Part(z,"settings",relations,types);
 foreach(string k in new[]{"defaultTabStop","characterSpacingControl"}){
 var cur=settings.Element(w+k);
 if(cur!=null)cur.ReplaceWith(rules.Element(w+k));else{
 var anchor=settings.Elements().FirstOrDefault(q=>" compat footnotePr endnotePr themeFontLang clrSchemeMapping rsids ".Contains(" "+q.Name.LocalName+" "));
 if(anchor==null)settings.Add(rules.Element(w+k));else anchor.AddBeforeSelf(rules.Element(w+k));
 }}
 Write(z,RelatedPath(relations,"settings"),settings);
 }
 if(Items.Any(b=>b.Mode>0)||Plan.Count>0){
 var styles=Part(z,"styles",relations,types);string pre="JP"+Guid.NewGuid().ToString("N").Substring(0,8);
 bool native=autoNumbers&&Items.Any(t=>t.Mode>=1&&t.Mode<=9)&&!Items.Any(t=>t.Guess>=1&&t.Guess<=9&&t.Mode==0);
 string[] ids=null;
 for(int j=native?10:1;j<=16;j++)styles.Add(Style(j,pre));
 int[] nums=new int[3];
 var continuing=new HashSet<int>(Items.Where(t=>t.Guess>=1&&t.Guess<=9&&t.Mode==0&&t.ListId>0).Select(t=>t.ListId));
 var captionSeries=new HashSet<Tuple<int,int>>(Items.Where(t=>(t.Guess==11||t.Guess==12)&&t.Mode==0&&t.ListId>0).Select(t=>Tuple.Create(t.Guess,t.ListId)));
 if(autoNumbers&&Items.Any(b=>(!b.Literal||b.Mode<=9)&&b.Mode>0&&b.Mode<=12&&b.Mode!=10)){
 var number=Part(z,"numbering",relations,types);for(int k=0;k<3;k++)nums[k]=AddNum(number,k,pre);
 if(native)ids=Native(styles,number,pre,nums[1]);
 Write(z,RelatedPath(relations,"numbering"),number);
 }
 Write(z,RelatedPath(relations,"styles"),styles);
 long available=5274310;
 for(int i=list.Count-1;i>=0;i--){
 var x=list[i];var b=Items[i];int m=b.Mode;
 var sec=i==list.Count-1?body.Element(w+"sectPr"):null;
 sec=x.Elements(w+"pPr").Elements(w+"sectPr").FirstOrDefault()??sec;
 if(sec!=null){
 var sz=sec.Element(w+"pgSz");var margin=sec.Element(w+"pgMar");
 if(sz!=null&&margin!=null)available=Math.Max(720,N(sz.Attribute(w+"w"),11906)-N(margin.Attribute(w+"left"),1800)-N(margin.Attribute(w+"right"),1800))*635L;
 }
 if(m==0)continue;
 if(!b.Accept(m))throw new InvalidDataException("第 "+b.Index+" 项不适合所选格式。");
 if(b.Table)Table(x,m,pre+14,available);
 else{
 bool keepLiteral=b.Literal;
 if(native&&m<=9&&b.Literal&&ConvertTyped&&StripTyped(x))keepLiteral=false;
 int num=keepLiteral?0:m<=9?nums[1]:m==11?nums[0]:m==12?nums[2]:0;
 if(num>0&&m<=9&&b.Guess>=1&&b.Guess<=9&&continuing.Contains(b.ListId)&&(b.NumberLevels&(1<<(m-1)))!=0)num=b.ListId;
 if(num>0&&(m==11||m==12)&&m==b.Guess&&b.CaptionNumbered&&captionSeries.Contains(Tuple.Create(m,b.ListId)))num=b.ListId;
 if(native&&m<=9){
 FormatP(x,m,ids[m],0);
 if(keepLiteral){var pp=x.Element(w+"pPr");pp.Add(new XElement(w+"numPr",Val("numId",0)));Order(pp,ppOrder);}
 }else FormatP(x,m,pre+m,num);
 if(m==13||m==16)Fit(x,available+1270);
 }
 }
 if(Plan.Count>0)inserted=InsertNames(z,doc,pre);
 }
 if(Blocks(doc).Count!=Items.Count+inserted)throw new InvalidDataException("导出前段落数量异常。");
 ApplyLayout(z,body,list,relations,types);
 inserted=Blocks(doc).Count-Items.Count;
 Write(z,"word/document.xml",doc);
 Write(z,"word/_rels/document.xml.rels",relations);Write(z,"[Content_Types].xml",types);
 }
 mem.Position=0;
 using(var check=new ZipArchive(mem,ZipArchiveMode.Read,true)){if(Blocks(Load(check,"word/document.xml")).Count!=Items.Count+inserted)throw new InvalidDataException("导出检查未通过，原文件未修改。");}
 mem.Position=0;LayoutMessage="";
 bool needRefresh=Layout.Toc||Layout.PageMode!=0&&HasToc;
 byte[] result=needRefresh&&Layout.Refresh?RefreshContents(mem.ToArray()):null;
 if(needRefresh&&result==null)LayoutMessage="请在 Word 或 WPS 中右键目录，选择更新整个目录以计算页码。";
 Publish(target,result??mem.ToArray());
 }
 }
}


