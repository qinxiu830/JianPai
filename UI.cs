using System;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Input;
using System.Reflection;
using System.Collections.Generic;
using Microsoft.Win32;
using System.Diagnostics;
class Simple {
 Window win;
 ListBox rows;ComboBox filter;TextBox search;CheckBox page,num;Engine engine;
 bool changing=false;
 List<Block> group=new List<Block>();
 int groupLevel;
 int[] counts=new int[13];
 string[] categories={"全部","标题","正文","题注","图片","表格","保留","已排版","未排版","待复核"};
 static int Level(Block b){
 if(b==null)return 0;
 int val=b.Mode==0?b.Guess:b.Mode;
 return val>=1&&val<=9?val:0;
 }
 static int BatchType(Block b){
 if(b==null)return 0;
 int m=b.Mode==0?b.Guess:b.Mode;
 return m==11||m==12?m:Level(b);
 }
 static bool MatchesCategory(Block b,string cat){
 int type=BatchType(b);
 if(type!=0)return cat==(type<=9?"标题":"题注");
 if(b.Mode>0)return cat==(b.Table?"表格":b.Mode==13||b.Mode==16?"图片":"正文");
 return cat==b.Category;
 }
 void BuildLevels(){
 if(engine==null)return;
 var strip=C<WrapPanel>("LevelStrip");var caps=C<WrapPanel>("CaptionStrip");
 strip.Children.Clear();caps.Children.Clear();counts=new int[13];
 foreach(var b in engine.Items)if(!locked.Contains(b.Index))counts[BatchType(b)]++;
 foreach(int i in new[]{1,2,3,4,5,6,7,8,9,12,11}){
 int l=i,n=counts[i];bool caption=l>=11;if(n==0&&!caption)continue;
 bool chosen=n>0&&filter.SelectedIndex==10&&groupLevel==l&&group.All(t=>BatchType(t)==l);
 var bt=new Button{Tag=l,Content=(caption?Engine.Names[l]:Engine.Names[l].Substring(0,2))+" · "+n,FontSize=13,IsEnabled=n>0,
 Background=chosen?Brushes.Teal:Brushes.White,Foreground=chosen?Brushes.White:new SolidColorBrush(Color.FromRgb(10,95,88)),
 Margin=new Thickness(2,3,2,3),Padding=new Thickness(9,6,9,6),ToolTip="选中全文 "+n+" 个"+Engine.Names[l]+"，不含已还原锁定项。只选择，不改格式。"};
 bt.Click+=(o,e)=>SelectLevel(l);(caption?caps:strip).Children.Add(bt);
 }
 if(strip.Children.Count==0)strip.Children.Add(new TextBlock{Text="暂无可选标题",FontSize=12,Foreground=Brushes.SlateGray,Margin=new Thickness(4)});
 }
 void SelectSame(){
 var b=rows.SelectedItem as Block;
 int l=BatchType(b);
 if(l==0||rows.SelectedItems.Cast<Block>().Any(x=>BatchType(x)!=l)){Note("请先选一个标题或一条题注，也可直接点击上方带数量的按钮。");return;}
 SelectLevel(l);
 }
 void SelectLevel(int l){
 if(engine==null||l<1||l==10||l>12)return;
 var batch=engine.Items.Where(b=>BatchType(b)==l&&!locked.Contains(b.Index)).ToList();
 if(batch.Count==0){Note("没有可批量选择的"+Engine.Names[l]+"，已还原项会保留原格式。");return;}
 changing=true;
 try{
 group=batch;groupLevel=l;search.Text="";rows.UnselectAll();
 filter.ItemsSource=categories.Concat(new[]{l>=11?"同类题注":"同级标题"}).ToArray();filter.SelectedIndex=10;
 }finally{changing=false;}
 RunFilter();rows.SelectAll();rows.ScrollIntoView(batch[0]);
 if(l>=11)C<UniformGrid>("Paras").BringIntoView();else C<ScrollViewer>("ToolsScroll").ScrollToTop();
 Note("已选中全文 "+batch.Count+(l>=11?" 条":" 个")+Engine.Names[l]+"。点击右侧“"+Engine.Names[l]+"”统一排版，按 Ctrl 单击可排除个别项。");
 }
 void Back(){
 changing=true;
 try{rows.UnselectAll();search.Text="";filter.ItemsSource=categories;filter.SelectedIndex=0;group.Clear();groupLevel=0;}
 finally{changing=false;}
 RunFilter();Note("已返回全文，排版设置已保留。");
 }
 List<int[]> history=new List<int[]>();
 HashSet<int> locked=new HashSet<int>();
 string last="";
 T C<T>(string id) where T:class{return win.FindName(id) as T;}
 void Label(string id,string text){C<TextBlock>(id).Text=text;}
 void Click(string id,Action action){C<Button>(id).Click+=(s,e)=>action();}
 void Note(string t){Label("Status",t);C<TextBlock>("Status").ToolTip=t;}
 void Error(string msg){MessageBox.Show(win,msg,"简排",MessageBoxButton.OK,MessageBoxImage.Information);}
 CheckBox convert;
 int[] Snapshot(){return engine.Items.Select(b=>locked.Contains(b.Index)?-1:b.Mode).Concat(new[]{layoutIndex,convert.IsChecked==true?1:0,planIndex,page.IsChecked==true?1:0,num.IsChecked==true?1:0}).ToArray();}
 void Repair(){
 if(engine==null)return;
 if(engine.Items.Any(b=>locked.Contains(b.Index)&&Level(b)>0)){Note("有标题已锁定。请先给锁定标题指定级别，再修复全文编号。");return;}
 var selected=engine.Items.Where(b=>Level(b)>0).ToList();
 if(selected.Count==0){Note("请先标记需要编号的标题。");return;}
 var before=Snapshot();num.IsChecked=true;
 foreach(var b in selected)b.Mode=Level(b);
 Remember(before);
 Note("已设置 "+selected.Count+" 个标题。导出后请在 Word 中使用“标题 1～9”或大纲升降级。");
 }
 bool Dirty(){return engine!=null&&last!=string.Join(",",Snapshot())&&(last!=""||engine.Layout.Active||engine.Plan.Count>0||engine.Items.Any(b=>b.Mode!=0)||page.IsChecked==true);}
 bool Ready(){return !Dirty()||MessageBox.Show(win,"还有未导出的排版设置。要放弃这些设置吗？","简排",MessageBoxButton.YesNo,MessageBoxImage.Question)==MessageBoxResult.Yes;}
 void Undo(){
 if(engine==null||history.Count==0)return;
 var h=history.Last();history.RemoveAt(history.Count-1);locked.Clear();
 for(int i=0;i<engine.Items.Count;i++){engine.Items[i].Mode=Math.Max(0,h[i]);if(h[i]<0)locked.Add(i+1);}
 layoutIndex=h[h.Length-5];engine.Layout=layouts[layoutIndex];convert.IsChecked=h[h.Length-4]==1;planIndex=h[h.Length-3];engine.Plan=plans[planIndex];page.IsChecked=h[h.Length-2]==1;num.IsChecked=h.Last()==1;Refresh();Note("已撤销上一步排版。");
 }
 void Remember(int[] prev){
 if(!prev.SequenceEqual(Snapshot())){history.Add(prev);if(history.Count>60)history.RemoveAt(0);}
 Refresh();
 }
 void Toggle(CheckBox box){if(engine==null)return;var h=Snapshot();int i=h.Length-(box==convert?4:box==page?2:1);h[i]=1-h[i];Remember(h);}
 void ShiftLevel(int delta){
 if(engine==null)return;
 var before=Snapshot();int count=0;
 foreach(var b in rows.SelectedItems.Cast<Block>()){
 int current=b.Mode==0?b.Guess:b.Mode;
 if(current<1||current>9||current+delta<1||current+delta>9)continue;
 locked.Remove(b.Index);b.Mode=current+delta;count++;
 }
 Remember(before);
 Note(count==0?"请先选择可调整层级的标题。":"已调整 "+count+" 个标题，可按 Ctrl+Z 撤销。");
 }
 void Apply(int mode){
 if(engine==null)return;
 var all=mode==-2||mode==-3;
 var items=all?engine.Items:rows.SelectedItems.Cast<Block>().ToList();
 if(items.Count==0){Note("请先在左侧点击需要排版的内容，按 Ctrl 或 Shift 可以多选。");return;}
 var before=Snapshot();int count=0;
 if(mode==-3){layoutIndex=0;engine.Layout=layouts[0];planIndex=0;engine.Plan=plans[0];locked.Clear();convert.IsChecked=true;page.IsChecked=false;num.IsChecked=true;}
 if(mode==-2)page.IsChecked=true;
 foreach(var b in items){
 if(mode==-2&&(b.Mode!=0||locked.Contains(b.Index)))continue;
 int m=mode==-3?0:mode<0?b.Guess:mode;
 if(!b.Accept(m))continue;
 if(mode==0)locked.Add(b.Index);else locked.Remove(b.Index);
 b.Mode=m;count++;
 }
 Remember(before);
 if(mode==-2)Note("全文已按识别建议排版，手动设置和已还原项已保留。请核对标题、题注和表格后导出。");
 else if(mode==-3)Note("已还原全部设置。");
 else if(count==0)Note(mode==19?"请选择四列表格，首行第一格须独立，右侧可以合并。":mode==17||mode==18?"请选择两列表格。":"选区不适合此格式，请选择对应的文字、图片或表格。");
 else Note("已处理 "+count+" 项"+(items.Count>count?"，跳过 "+(items.Count-count)+" 项不匹配的内容":"")+"。"+(mode==0?"再次一键排版时会保留这些原格式。":"点击“导出副本”写入新文档。"));
 }
 void Update(){
 if(engine==null||changing)return;
 int n=engine.Items.Count(t=>t.Mode>0);
 Label("Count","选中 "+rows.SelectedItems.Count+" / "+rows.Items.Count+"    ·    已排 "+n+" 项");
 var b=rows.SelectedItem as Block;
 int level=BatchType(b);
 bool same=level>0&&counts[level]>0&&rows.SelectedItems.Cast<Block>().All(t=>BatchType(t)==level);
 C<Button>("Same").IsEnabled=same&&level<=9;
 C<Button>("SameCaption").IsEnabled=same&&level>=11;
 C<Button>("Up").IsEnabled=rows.SelectedItems.Cast<Block>().Any(t=>Level(t)>1);
 C<Button>("Down").IsEnabled=rows.SelectedItems.Cast<Block>().Any(t=>Level(t)>0&&Level(t)<9);
 if(filter.SelectedIndex==10){
 int review=rows.SelectedItems.Cast<Block>().Count(t=>t.Review);
 Label("GroupText",(groupLevel>=11?"原类型 · ":"原级别 · ")+Engine.Names[groupLevel]+"   已选 "+rows.SelectedItems.Count+" / "+group.Count+(review>0?"    待复核 "+review:"")+"    Ctrl 单击排除");
 }
 Label("Details",b==null?"点击上方带数量的按钮，批量选择同级标题、图题注或表题注。\n只有“待应用格式”列里的设置会写入副本。":same&&level>=11?"已选 "+rows.SelectedItems.Count+" 条"+Engine.Names[level]+"。点击右侧“"+Engine.Names[level]+"”批量排版。\n"+b.Detail:same&&rows.SelectedItems.Count>1?"已选 "+rows.SelectedItems.Count+" 项。点击右侧标题级别，或选择“标题升一级 / 降一级”。\n"+b.Detail:b.Detail);
 C<Button>("Toc").Content=engine.Layout.Toc?"目录生成 ✓":"目录生成";C<Button>("Pages").Content=engine.Layout.PageMode!=0?"页码编辑 ✓":"页码编辑";C<Button>("Undo").IsEnabled=history.Count>0;C<Button>("Save").IsEnabled=engine.Layout.Active||n>0||page.IsChecked==true||engine.Plan.Count>0;C<Button>("Objects").IsEnabled=true;C<Button>("Objects").Content="图表清单与命名 · "+engine.Assets.Count+(engine.Plan.Count>0?"（已选 "+engine.Plan.Count+"）":"");
 if(same&&level<=9){
 string label="当前级别为"+Engine.Names[level]+"，已选 "+rows.SelectedItems.Count+" 项。";
 if(rows.SelectedItems.Cast<Block>().Any(t=>t.Literal))label+=convert.IsChecked==true&&num.IsChecked==true?"全文修复时将转换可识别的手写编号。":"手写编号保持原文。";
 Label("Details",label+"\n"+b.Detail);
 }
 }
 void Refresh(){
 if(engine==null)return;
 if(filter.SelectedIndex>=7&&filter.SelectedIndex<=9)RunFilter();else{BuildLevels();Update();}
 }
 void RunFilter(){
 if(engine==null||changing)return;
 string cat=(string)filter.SelectedItem;string q=search.Text.Trim();
 var selected=rows.SelectedItems.Cast<Block>().ToList();
 bool grouped=filter.SelectedIndex==10;
 C<Border>("GroupBanner").Visibility=grouped?Visibility.Visible:Visibility.Collapsed;
 var result=(grouped?group:engine.Items).Where(b=>(grouped||cat=="全部"||MatchesCategory(b,cat)||(cat=="已排版"&&b.Mode!=0)||(cat=="未排版"&&b.Mode==0)||(cat=="待复核"&&b.Review))&&b.Title.IndexOf(q,StringComparison.CurrentCultureIgnoreCase)>=0).ToList();
 int pending=engine.Items.Count(b=>b.Review);
 C<Button>("Review").Content=cat=="待复核"?"返回全部内容":pending==0?"查看标题和层级":"查看待复核项  ·  "+pending;
 if(cat=="标题"&&pending==0)C<Button>("Review").Content="返回全部内容";
 changing=true;
 try{
 rows.ItemsSource=result;
 if(selected.Count>0){var keep=new HashSet<Block>(selected);if(result.Count>0&&result.All(keep.Contains))rows.SelectAll();else foreach(var b in result.Where(keep.Contains))rows.SelectedItems.Add(b);}
 }finally{changing=false;}
 BuildLevels();
 Update();
 }
 void Open(){
 var dialog=new OpenFileDialog{Title="选择需要排版的 Word 文档",Filter="Word 文档 (*.docx)|*.docx",CheckFileExists=true};
 if(dialog.ShowDialog(win)==true)Load(dialog.FileName);
 }
 void Load(string path){
 if(!Ready())return;
 try{
 Mouse.OverrideCursor=Cursors.Wait;
 var doc=new Engine(path);
 changing=true;engine=doc;layouts.Clear();layouts.Add(doc.Layout);layoutIndex=0;plans.Clear();plans.Add(doc.Plan);planIndex=0;last="";history.Clear();locked.Clear();
 convert.IsChecked=true;page.IsChecked=false;num.IsChecked=true;group.Clear();groupLevel=0;filter.ItemsSource=categories;filter.SelectedIndex=0;search.Text="";rows.UnselectAll();
 C<Border>("Start").Visibility=Visibility.Collapsed;C<Grid>("Editor").Visibility=Visibility.Visible;
 Label("FileLabel",Path.GetFileName(path));C<TextBlock>("FileLabel").ToolTip=path;changing=false;RunFilter();
 if(rows.Items.Count>0)rows.ScrollIntoView(rows.Items[0]);
 Note((doc.Matched?"已匹配参考稿结构":"已按样式和上下文识别")+"    ·    标题 "+doc.Items.Count(t=>t.Category=="标题")+"    ·    题注 "+doc.Items.Count(t=>t.Category=="题注")+"    ·    表格 "+doc.Items.Count(t=>t.Table)+"    ·    待复核 "+doc.Items.Count(t=>t.Review));
 }catch(Exception e){Error("无法读取文档。请确认文件没有加密，且已保存为标准 .docx。\n\n"+e.Message);}
 finally{changing=false;Mouse.OverrideCursor=null;}
 }
 List<Dictionary<string,string>> plans=new List<Dictionary<string,string>>();
 int planIndex;
 void CommitPlan(Dictionary<string,string> plan){
 var before=Snapshot();engine.Plan=plan;plans.Add(plan);planIndex=plans.Count-1;Remember(before);
 Note("已安排 "+plan.Count+" 项命名，导出副本后生效。按 Ctrl+Z 可撤销。");
 }
 Window Inventory(){
 var draft=engine.Draft();
 var d=new Window{Title="简排  ·  图表清单与自动命名",Owner=win.IsVisible?win:null,Width=960,Height=650,MaxWidth=SystemParameters.WorkArea.Width,MaxHeight=SystemParameters.WorkArea.Height,MinHeight=440,MinWidth=740,WindowStartupLocation=WindowStartupLocation.CenterOwner,Background=Brushes.White,FontFamily=win.FontFamily,FontSize=14,Foreground=win.Foreground};
 d.Resources=win.Resources;
 var root=new DockPanel{Margin=new Thickness(20)};d.Content=root;
 var headline=new TextBlock{Text="图片 "+draft.Count(q=>!q.Table)+" 张     表格 "+draft.Count(q=>q.Table)+" 张     已有名称 "+draft.Count(q=>q.Existing)+" 项",FontSize=20,FontWeight=FontWeights.SemiBold,Margin=new Thickness(0,0,0,9)};
 DockPanel.SetDock(headline,Dock.Top);root.Children.Add(headline);
 var intro=new TextBlock{Text="表格内的图片不计数、不编号。勾选需要命名的对象，单击名称可修改。已有名称保留。",TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,0,0,10)};
 DockPanel.SetDock(intro,Dock.Top);root.Children.Add(intro);
 var tools=new WrapPanel{Margin=new Thickness(0,0,0,8)};DockPanel.SetDock(tools,Dock.Top);root.Children.Add(tools);
 var bottom=new DockPanel{Margin=new Thickness(0,10,0,0)};DockPanel.SetDock(bottom,Dock.Bottom);root.Children.Add(bottom);
 var info=new TextBlock{TextWrapping=TextWrapping.Wrap,Margin=new Thickness(2,10,2,0),FontSize=13,Foreground=Brushes.DarkSlateGray,MinHeight=22};
 DockPanel.SetDock(info,Dock.Bottom);root.Children.Add(info);
 var desc=new TextBlock{Text="图下、表上插入带固定编号的题注，已有编号优先保留。浮动图片请核对位置。页眉页脚、文本框等仅写对象属性。",TextWrapping=TextWrapping.Wrap,FontSize=12,Foreground=Brushes.SlateGray,Margin=new Thickness(0,8,0,0)};
 DockPanel.SetDock(desc,Dock.Bottom);root.Children.Add(desc);
 var grid=new DataGrid{AutoGenerateColumns=false,CanUserAddRows=false,CanUserDeleteRows=false,CanUserSortColumns=false,CanUserReorderColumns=false,CanUserResizeRows=false,HeadersVisibility=DataGridHeadersVisibility.Column,RowHeight=39,ColumnHeaderHeight=34,SelectionMode=DataGridSelectionMode.Single,GridLinesVisibility=DataGridGridLinesVisibility.Horizontal,HorizontalGridLinesBrush=Brushes.WhiteSmoke,AlternatingRowBackground=Brushes.AliceBlue,Background=Brushes.White,BorderBrush=Brushes.LightGray,FontSize=13};
 root.Children.Add(grid);
 var count=new TextBlock{VerticalAlignment=VerticalAlignment.Center,FontWeight=FontWeights.SemiBold};
 Action update=()=>{engine.Number(draft);count.Text="已选 "+draft.Count(q=>q.Pick)+" 项    ·    当前显示 "+grid.Items.Count+" 项";};
 var check=new FrameworkElementFactory(typeof(CheckBox));check.SetValue(FrameworkElement.HorizontalAlignmentProperty,HorizontalAlignment.Center);
 check.SetBinding(UIElement.IsEnabledProperty,new System.Windows.Data.Binding("Can"));
 check.SetBinding(ToggleButton.IsCheckedProperty,new System.Windows.Data.Binding("Pick"){Mode=System.Windows.Data.BindingMode.TwoWay,UpdateSourceTrigger=System.Windows.Data.UpdateSourceTrigger.PropertyChanged});
 check.AddHandler(ButtonBase.ClickEvent,new RoutedEventHandler((s,e)=>update()));
 grid.Columns.Add(new DataGridTemplateColumn{Header="命名",Width=52,CellTemplate=new DataTemplate{VisualTree=check}});
 Action<string,string,int> col=(h,k,width)=>{var f=new FrameworkElementFactory(typeof(TextBlock));f.SetBinding(TextBlock.TextProperty,new System.Windows.Data.Binding(k));f.SetValue(FrameworkElement.VerticalAlignmentProperty,VerticalAlignment.Center);f.SetValue(FrameworkElement.MarginProperty,new Thickness(5,0,2,0));f.SetValue(TextBlock.TextTrimmingProperty,TextTrimming.CharacterEllipsis);grid.Columns.Add(new DataGridTemplateColumn{Header=h,Width=width,CellTemplate=new DataTemplate{VisualTree=f}});};
 col("类型","Kind",62);col("位置","Place",144);col("依据 / 状态","State",110);col("编号","Prefix",68);
 var edit=new FrameworkElementFactory(typeof(TextBox));edit.SetBinding(UIElement.IsEnabledProperty,new System.Windows.Data.Binding("Can"));edit.SetBinding(TextBox.TextProperty,new System.Windows.Data.Binding("Name"){Mode=System.Windows.Data.BindingMode.TwoWay,UpdateSourceTrigger=System.Windows.Data.UpdateSourceTrigger.PropertyChanged});
 edit.SetValue(FrameworkElement.MarginProperty,new Thickness(3,4,4,4));edit.SetValue(Control.VerticalContentAlignmentProperty,VerticalAlignment.Center);edit.SetValue(Control.PaddingProperty,new Thickness(5,0,5,0));edit.SetValue(Control.BorderBrushProperty,Brushes.LightGray);
 edit.SetBinding(FrameworkElement.ToolTipProperty,new System.Windows.Data.Binding("Name"));
 var names=new DataGridTemplateColumn{Header="名称（无需填写编号）",Width=395,MinWidth=230,CellTemplate=new DataTemplate{VisualTree=edit}};
 grid.Columns.Add(names);grid.SizeChanged+=(s,e)=>names.Width=Math.Max(230,grid.ActualWidth-460);
 grid.SelectionChanged+=(s,e)=>{var q=grid.SelectedItem as Engine.Asset;info.Text=q==null?"":q.Info;};
 var list=new ComboBox{ItemsSource=new[]{"全部图表","仅图片","仅表格","可命名","嵌套表格","已有名称"},SelectedIndex=0,Width=122,Height=35,VerticalContentAlignment=VerticalAlignment.Center,Margin=new Thickness(0,0,9,0)};tools.Children.Add(list);
 Action show=()=>{int i=list.SelectedIndex;grid.ItemsSource=draft.Where(q=>i==0||i==1&&!q.Table||i==2&&q.Table||i==3&&q.Can||i==4&&q.Inside||i==5&&q.Existing).ToList();update();if(grid.Items.Count>0)grid.SelectedIndex=0;};
 list.SelectionChanged+=(s,e)=>show();
 Func<string,Action,Button> button=(label,action)=>{var b=new Button{Content=label,FontSize=13};b.Click+=(s,e)=>action();return b;};
 tools.Children.Add(button("勾选当前可命名项",()=>{foreach(var q in grid.Items.Cast<Engine.Asset>())q.Pick=q.Can;update();grid.Items.Refresh();}));
 tools.Children.Add(button("取消当前勾选",()=>{foreach(var q in grid.Items.Cast<Engine.Asset>())q.Pick=false;update();grid.Items.Refresh();}));
 tools.Children.Add(button("重新拟名",()=>{foreach(var q in grid.Items.Cast<Engine.Asset>().Where(q=>q.Can&&q.Pick))q.Name=q.Original;grid.Items.Refresh();}));
 var ok=button("应用到待导出副本",()=>{
 if(draft.Any(q=>q.Pick&&string.IsNullOrWhiteSpace(q.Name))){MessageBox.Show(d,"勾选项中有空名称，请补充名称或取消勾选。");return;}
 CommitPlan(draft.Where(q=>q.Pick&&q.Can).ToDictionary(q=>q.Key,q=>q.Name.Trim()));d.Close();});
 ok.Background=Brushes.Teal;ok.Foreground=Brushes.White;
 var cancel=button("取消",()=>d.Close());cancel.IsCancel=true;
 DockPanel.SetDock(ok,Dock.Right);DockPanel.SetDock(cancel,Dock.Right);bottom.Children.Add(ok);bottom.Children.Add(cancel);bottom.Children.Add(count);
 show();return d;
 }



 int layoutIndex;
 List<Engine.LayoutOptions> layouts=new List<Engine.LayoutOptions>();
 void CommitLayout(Engine.LayoutOptions o){
 var before=Snapshot();layouts.Add(o);layoutIndex=layouts.Count-1;engine.Layout=o;Remember(before);
 Note("已保存设置，导出时生效。"+(o.Toc?"目录收录至 "+o.Depth+" 级。":"")+(o.PageMode>0?"页码设置已更新。":""));
 }
 Window LayoutWindow(bool toc){
 var o=engine.Layout.Copy();
 var d=new Window{Title=toc?"简排 · 目录生成":"简排 · 页码编辑",Width=535,Height=580,MinWidth=420,MinHeight=350,MaxHeight=SystemParameters.WorkArea.Height,WindowStartupLocation=WindowStartupLocation.CenterOwner,Owner=win.IsVisible?win:null,Background=Brushes.White,Foreground=win.Foreground,FontFamily=win.FontFamily,FontSize=14};
 d.Resources=win.Resources;
 var root=new DockPanel{Margin=new Thickness(22,18,22,15),Background=Brushes.White};d.Content=root;
 var bottom=new StackPanel{Orientation=Orientation.Horizontal,HorizontalAlignment=HorizontalAlignment.Right,Margin=new Thickness(0,10,0,0)};
 DockPanel.SetDock(bottom,Dock.Bottom);root.Children.Add(bottom);
 var box=new StackPanel{Margin=new Thickness(1,0,8,0)};root.Children.Add(new ScrollViewer{Content=box,VerticalScrollBarVisibility=ScrollBarVisibility.Auto});
 Func<string,TextBlock> line=s=>{var t=new TextBlock{Text=s,TextWrapping=TextWrapping.Wrap,LineHeight=22,Margin=new Thickness(0,4,0,6),Foreground=Brushes.DarkSlateGray};box.Children.Add(t);return t;};
 var h=line(toc?"目录生成":"页码编辑");h.FontSize=22;h.LineHeight=32;h.FontWeight=FontWeights.Bold;
 Action<string,Control> row=(label,c)=>{var panel=new DockPanel{Margin=new Thickness(0,4,0,5)};panel.Children.Add(new TextBlock{Text=label,Width=110,VerticalAlignment=VerticalAlignment.Center});c.Height=34;c.VerticalContentAlignment=VerticalAlignment.Center;c.Padding=new Thickness(7,2,3,2);panel.Children.Add(c);box.Children.Add(panel);};
 Func<string,string[],int,ComboBox> select=(label,data,i)=>{var c=new ComboBox{ItemsSource=data,SelectedIndex=i};row(label,c);return c;};
 Func<string,bool,CheckBox> toggle=(label,v)=>{var c=new CheckBox{Content=label,IsChecked=v};box.Children.Add(c);return c;};
 Func<string,Action,Button> button=(label,fn)=>{var b=new Button{Content=label};b.Click+=(s,e)=>fn();bottom.Children.Add(b);return b;};
 var selected=rows.SelectedItems.Count==1?(Block)rows.SelectedItem:null;
 Action confirm;
 if(toc){
 line(engine.HasToc?"已检测到自动目录。应用后更新第一份目录，保留原位置。":"按标题和大纲级别生成可点击的目录。请先核对左侧标题。");
 var title=new TextBox{Text=o.Title,MaxLength=70};if(!engine.HasToc)row("目录标题",title);
 var depth=select("收录级别",Enumerable.Range(1,9).Select(i=>"一级至"+i+"级").ToArray(),o.Depth-1);
 int location=selected==null?o.Position:selected.Index-1;
 var pos=select("插入位置",engine.HasToc?new[]{"原位置更新"}:location>0?new[]{"文档开头","第 "+(location+1)+" 项之前（保留前文）"}:new[]{"文档开头"},!engine.HasToc&&o.Position>0&&location>0?1:0);
 var links=toggle("目录项可跳转到正文",o.Links);var pages=toggle("目录中显示页码",o.ShowPages);
 var refresh=toggle("导出时尝试用本机 Word 更新目录和分页",o.Refresh);
 var hint=line("");hint.Foreground=Brushes.Teal;
 Action count=()=>{int n=engine.Items.Count(b=>Level(b)>0&&Level(b)<=depth.SelectedIndex+1);hint.Text="预计收录 "+n+" 个标题。"+(n==0?"请提高收录级别或先标记标题。":"");};depth.SelectionChanged+=(s,e)=>count();count();
 line("保留封面时，先在主界面选中正文第一段，再选该段之前。未自动刷新时，在 Word 或 WPS 中右键更新整个目录。");
 confirm=()=>{
 o.Toc=true;o.Depth=depth.SelectedIndex+1;o.Links=links.IsChecked==true;o.ShowPages=pages.IsChecked==true;o.Refresh=refresh.IsChecked==true;o.Position=pos.SelectedIndex==1?location:0;o.Title=title.Text.Trim()==""?"目录":title.Text.Trim();
 if(!engine.Items.Any(b=>Level(b)>0&&Level(b)<=o.Depth)){MessageBox.Show(d,"没有可收录的标题。请先标记标题或增加目录级数。");return;}
 CommitLayout(o);d.Close();};
 }else{
 line("原文共 "+engine.ExistingSections+" 节。设置按范围统一应用，正文前的页码可留空。");
 int startAt=selected==null?o.Front:selected.Index-1;
 var mode=select("编号范围",new[]{"保留原设置","全文连续编号","目录后开始，封面和目录不编号",startAt>0?"从第 "+(startAt+1)+" 项起，前文不编号":"从选中段落开始（需先选中）","移除全文自动页码"},o.PageMode==0?(o.Toc?2:1):o.PageMode);
 var start=new TextBox{Text=o.Start.ToString(),MaxLength=4};row("起始页码",start);
 var format=select("数字格式",new[]{"1, 2, 3","i, ii, iii","I, II, III"},o.Format);
 var style=select("显示样式",new[]{"1","— 1 —","第 1 页","第 1 页 / 共 N 页"},o.Style);
 var where=select("放置位置",new[]{"页脚","页眉"},o.Where);
 var align=select("对齐方式",new[]{"左对齐","居中","右对齐"},o.Align);
 var tip=line("");tip.Foreground=Brushes.Teal;
 Action preview=()=>{bool on=mode.SelectedIndex>=1&&mode.SelectedIndex<=3;foreach(var c in new Control[]{format,start,style,where,align})c.IsEnabled=on;
 tip.Text=mode.SelectedIndex==2?"目录后将另起一节，正文首面按指定数字起编。":mode.SelectedIndex==3?"请在主界面单选正文首段。此处会分节另起一页。":mode.SelectedIndex==4?"将清理页眉页脚中的自动页码域。":"总页数包含封面和目录。";};mode.SelectionChanged+=(s,e)=>preview();preview();
 line("会替换标准页码域。手写数字、文本框和复杂组合域请在导出后复核。");
 confirm=()=>{
 int n;if(!int.TryParse(start.Text,out n)||n<1||n>9999){MessageBox.Show(d,"起始页码请填 1 至 9999。");return;}
 o.PageMode=mode.SelectedIndex;if(o.PageMode==2&&!o.Toc&&!engine.HasToc){MessageBox.Show(d,"请先使用“目录生成”，或改为从选中段落开始。");return;}
 if(o.PageMode==3&&startAt<=0){MessageBox.Show(d,"请先在主界面单选正文的起始段落。若从第一项开始，请选全文连续编号。");return;}
 o.Front=startAt;o.Start=n;o.Format=format.SelectedIndex;o.Style=style.SelectedIndex;o.Where=where.SelectedIndex;o.Align=align.SelectedIndex;CommitLayout(o);d.Close();};
 }
 button("撤销此项设置",()=>{var reset=engine.Layout.Copy();if(toc){reset.Toc=false;if(reset.PageMode==2)reset.PageMode=0;}else reset.PageMode=0;CommitLayout(reset);d.Close();});
 button("取消",()=>d.Close()).IsCancel=true;var ok=button("应用设置",confirm);ok.Background=Brushes.Teal;ok.Foreground=Brushes.White;
 return d;
 }


 void Save(){
 if(engine==null||!C<Button>("Save").IsEnabled)return;
 string dir=Path.GetDirectoryName(engine.FileName);string stem=Path.GetFileNameWithoutExtension(engine.FileName)+"_已排版";string name=stem+".docx";
 for(int i=2;File.Exists(Path.Combine(dir,name));i++)name=stem+"_"+i+".docx";
 var dialog=new SaveFileDialog{Title="导出新文档（不覆盖已有文件）",Filter="Word 文档 (*.docx)|*.docx",InitialDirectory=dir,FileName=name,DefaultExt=".docx",OverwritePrompt=false};
 if(dialog.ShowDialog(win)!=true)return;
 try{
 Mouse.OverrideCursor=Cursors.Wait;
 engine.ConvertTyped=convert.IsChecked==true;
 engine.Save(dialog.FileName,page.IsChecked==true,num.IsChecked==true);Mouse.OverrideCursor=null;
 last=string.Join(",",Snapshot());Note("已导出至 "+dialog.FileName);
 if(MessageBox.Show(win,"已导出新文档，原文件未修改。\n\n"+dialog.FileName+"\n"+engine.LayoutMessage+"\n现在打开查看吗？","导出完成",MessageBoxButton.YesNo,MessageBoxImage.Information)==MessageBoxResult.Yes)
 try{Process.Start(new ProcessStartInfo(dialog.FileName){UseShellExecute=true});}catch{Error("文件已保存，请使用 Word 或 WPS 打开。");}
 }catch(Exception ex){Error("导出未完成。\n"+ex.Message);}
 finally{Mouse.OverrideCursor=null;}
 }
 void Add(string group,int m,string label,string hint){
 var button=new Button{Content=label,ToolTip=hint,FontSize=13,Padding=new Thickness(3,8,3,8),Tag=m};
 button.Click+=(s,e)=>Apply(m);C<UniformGrid>(group).Children.Add(button);
 }
 void Help(){
 Error("① 拖入一个 .docx，或按 Ctrl+O 选择文件。旧版 .doc 请先另存为 .docx。\n\n② 局部排版时，先点左侧内容，再点右侧格式。点“全文标题”旁的级别可直接选中该级全部标题，或点一行标题，再点“选中同级”。点击“全文题注”旁的图题注或表题注，可选中该类全部题注。也可选一条，再点“选中同类”或按 Ctrl+Shift+H。按 Ctrl 单击排除个别项。\n\n③ 一键排版处理整篇文档，包含全部节的 A4 页面设置。橙色问号表示推测的格式。点“查看待复核项”集中检查，点行查看依据。可批量升降标题层级。识别有误可手动调整。Ctrl+Z 撤销。\n\n④ 局部修改标题时，优先沿用同组未改标题的多级编号。需要在 Word 中联动时点击“修复全文标题编号”，手打序号默认转为多级数字。关闭编号会去掉选区的自动编号。\n\n⑤ 表格以整表操作，浮动图保留原锚点。若要补充题注，请点顶部“图表清单与命名”。表内图片随整表处理，不单独计数或命名。排版会统一选区的字体、字号、加粗和段落格式。\n\n⑥ 按 Ctrl+S 导出副本，再用 Word 核对实际分页。列表是内容摘要。原稿不会被覆盖。");
 }
 public Simple(){
 using(var st=Assembly.GetExecutingAssembly().GetManifestResourceStream("main.xaml"))win=(Window)XamlReader.Load(st);
 win.MaxHeight=SystemParameters.WorkArea.Height;win.MaxWidth=SystemParameters.WorkArea.Width;
 rows=C<ListBox>("Rows");filter=C<ComboBox>("Filter");search=C<TextBox>("Search");page=C<CheckBox>("Page");num=C<CheckBox>("Num");
 C<Button>("Save").IsEnabled=false;
 filter.ItemsSource=categories;filter.SelectedIndex=0;
 convert=C<CheckBox>("Convert");convert.Click+=(s,e)=>Toggle(convert);Click("Repair",Repair);
 Click("Same",SelectSame);Click("SameCaption",SelectSame);Click("Back",Back);
 Click("Up",()=>ShiftLevel(-1));Click("Down",()=>ShiftLevel(1));
 Click("Review",()=>{if(engine==null)return;search.Text="";int pick=engine.Items.Any(b=>b.Review)?9:1;filter.SelectedIndex=filter.SelectedIndex==pick?0:pick;});
 rows.SelectionChanged+=(s,e)=>{
 if(changing)return;
 Update();
 if(e.AddedItems.Count==0)return;
 var b=e.AddedItems[0] as Block;if(b==null)return;
 var scroll=C<ScrollViewer>("ToolsScroll");
 if(b.Table||b.Pic)scroll.ScrollToBottom();else if(b.Category=="标题")scroll.ScrollToTop();
 else C<UniformGrid>("Paras").BringIntoView();
 };search.TextChanged+=(s,e)=>{C<TextBlock>("Hint").Visibility=search.Text==""?Visibility.Visible:Visibility.Collapsed;RunFilter();};
 filter.SelectionChanged+=(s,e)=>RunFilter();page.Click+=(s,e)=>Toggle(page);num.Click+=(s,e)=>Toggle(num);
 for(int j=1;j<=9;j++)Add("Heads",j,Engine.Names[j],"宋体加粗 "+(j==1?16:j==2?15:j==3?14:12)+" 磅，前后各 0.5 行，与下段同页，"+j+" 级大纲");
 Add("Paras",10,"BS 正文","宋体 12 磅，左对齐，首行 2 字符，1.5 倍行距，段前后各 0.3 行");
 Add("Paras",15,"两端正文","宋体 12 磅，两端对齐，首行 24 磅，1.5 倍行距，段前后各 0.3 行");
 Add("Paras",12,"图题注","选择图片下方的文字。宋体 10.5 磅居中，1.5 倍行距，独立图号");
 Add("Paras",11,"表题注","选择表格上方的文字。宋体 10.5 磅居中，单倍行距，独立表号");
 Add("Pictures",13,"居中 · 宽松","居中，1.5 倍行距，段前后各 0.3 行。超宽嵌入图按比例缩小");
 Add("Pictures",16,"居中 · 紧凑","居中，单倍行距，段前后为零。超宽嵌入图按比例缩小");
 Add("Tables",17,"功能描述表","参考表 1，双列约 68% / 32%，重复首行表头，最小行高 13.5 磅");
 Add("Tables",18,"图文样式表","参考表 2，双列约 13% / 87%，单元格垂直居中");
 Add("Tables",19,"四列合并表","参考表 3，首行右侧三格合并，原内容按顺序保留。建议先检查首行");
 Add("Tables",20,"通用表格","保留原列宽比例和合并关系，统一表宽、细边框、垂直居中及表内文字");
 Add("Tables",21,"仅表内文字","表格结构不变，表内宋体 10.5 磅、段前后各 0.3 行、单倍行距");
 C<Button>("Objects").IsEnabled=false;Click("Objects",()=>Inventory().ShowDialog());Click("Toc",()=>LayoutWindow(true).ShowDialog());Click("Pages",()=>LayoutWindow(false).ShowDialog());Click("Open",Open);Click("Browse",Open);Click("Help",Help);Click("Save",Save);
 Click("SelectAll",()=>rows.SelectAll());Click("Clear",()=>rows.UnselectAll());
 Click("Auto",()=>Apply(-2));Click("Use",()=>Apply(-1));Click("Restore",()=>Apply(0));Click("Reset",()=>Apply(-3));Click("Undo",Undo);
 win.PreviewDragOver+=(s,e)=>{e.Effects=e.Data.GetDataPresent(DataFormats.FileDrop)?DragDropEffects.Copy:DragDropEffects.None;e.Handled=true;};
 win.PreviewDrop+=(s,e)=>{e.Handled=true;var files=e.Data.GetData(DataFormats.FileDrop) as string[];if(files!=null&&files.Length==1)Load(files[0]);else Note("请一次拖入一份 .docx 文档。");};
 win.PreviewKeyDown+=(s,e)=>{
 if(engine!=null&&e.Key==Key.H&&Keyboard.Modifiers==(ModifierKeys.Control|ModifierKeys.Shift)){SelectSame();e.Handled=true;return;}
 if(Keyboard.Modifiers!=ModifierKeys.Control)return;
 if(e.Key==Key.O)Open();else if(e.Key==Key.S)Save();else if(e.Key==Key.Z&&!search.IsKeyboardFocused)Undo();else return;e.Handled=true;};
 win.Closing+=(s,e)=>{if(!Ready())e.Cancel=true;};
 }
#if QA
 void Shot(string name,int width,int height){
 var root=(Grid)win.Content;root.Background=win.Background;var dim=new Size(width,height);
 root.Measure(dim);root.Arrange(new Rect(dim));root.UpdateLayout();
 var bmp=new RenderTargetBitmap(width,height,96,96,PixelFormats.Pbgra32);bmp.Render(root);
 var writer=new PngBitmapEncoder();writer.Frames.Add(BitmapFrame.Create(bmp));using(var fs=File.Create(name))writer.Save(fs);
 }
 void Press(string name){C<Button>(name).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));}
 void Check(){
 Shot("work/start.png",1050,705);Load("work/ref.docx");Press("Auto");rows.SelectedIndex=2;Label("FileLabel","参考格式.docx");Shot("work/main.png",1080,925);
 if(engine.Items.Count!=34||engine.Items.Any(b=>b.Mode!=b.Guess)||!page.IsChecked.Value)throw new Exception("Auto");
 Press("Restore");if(engine.Items[2].Mode!=0)throw new Exception("Restore");
 Press("Undo");if(engine.Items[2].Mode!=10)throw new Exception("Undo");
 Press("Reset");filter.SelectedIndex=1;Press("SelectAll");Press("Use");
 if(engine.Items.Any(b=>(b.Category=="标题")!=(b.Mode>0)))throw new Exception("Filter");
 search.Text="基本组件";if(rows.Items.Count!=1)throw new Exception("Search");
 Press("Reset");search.Text="";filter.SelectedIndex=5;rows.SelectedIndex=0;Shot("work/table.png",1000,705);
 ((Button)C<UniformGrid>("Tables").Children[0]).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
 if(engine.Items[12].Mode!=17||engine.Items.Count(b=>b.Mode!=0)!=1)throw new Exception("Table");
 Press("Reset");Load("work/userin.docx");Press("Auto");Press("Review");
 if(rows.Items.Count!=12||!engine.Matched)throw new Exception("Profile");
 rows.SelectedIndex=0;Press("Up");if(engine.Items[0].Mode!=2)throw new Exception("Up");
 Press("Down");if(engine.Items[0].Mode!=3)throw new Exception("Down");
 Press("Reset");Load("work/mixed.docx");Press("Review");
 if(rows.Items.Count==0||rows.Items.Cast<Block>().Any(b=>!b.Review))throw new Exception("Review");
 rows.SelectedIndex=0;Label("FileLabel","示例文档.docx");Shot("work/review.png",1080,860);
 Press("Review");if(rows.Items.Count!=33)throw new Exception("Back");
 Load("work/ref.docx");Label("FileLabel","参考格式.docx");
 if(counts[3]!=1||counts[4]!=4||counts[5]!=3||counts[6]!=4)throw new Exception("Heading counts");
 search.Text="采集情况";rows.SelectedIndex=0;Press("Same");
 if(rows.SelectedItems.Count!=4||rows.Items.Count!=4||search.Text!=""||rows.SelectedItems.Cast<Block>().Any(x=>x.Guess!=4))throw new Exception("Same");
 Shot("work/group.png",1080,855);
 Press("Use");
 if(engine.Items.Count(x=>x.Mode==4)!=4)throw new Exception("Apply group");
 if(!File.Exists("work/group-check.docx"))engine.Save("work/group-check.docx",false,true);
 Press("Undo");if(engine.Items.Any(x=>x.Mode!=0))throw new Exception("Undo group");
 rows.SelectedItems.Remove(rows.Items[1]);Press("Down");
 if(counts[5]!=6||counts[4]!=1||rows.Items.Count!=4||rows.SelectedItems.Count!=3||engine.Items.Count(x=>x.Mode==5)!=3)throw new Exception("Exclusion");
 Press("Undo");Press("Back");if(rows.Items.Count!=34||rows.SelectedItems.Count!=0)throw new Exception("Return");
 rows.SelectedIndex=1;Press("Restore");SelectLevel(4);
 if(rows.Items.Count!=3||rows.SelectedItems.Count!=3)throw new Exception("Restore lock");
 Press("Reset");Press("Back");
 ((Button)C<WrapPanel>("LevelStrip").Children[3]).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
 if(rows.SelectedItems.Count!=4||groupLevel!=6)throw new Exception("Chip");
 Press("Up");if(engine.Items.Count(x=>x.Mode==5)!=4||rows.Items.Count!=4)throw new Exception("Shift");
 Press("Undo");Press("Back");
 Load("work/many.docx");SelectLevel(3);
 if(rows.SelectedItems.Count!=500)throw new Exception("Volume selection");
 Press("Down");if(engine.Items.Count(x=>x.Mode==4)!=500)throw new Exception("Volume apply");
 Press("Undo");if(engine.Items.Any(x=>x.Mode!=0))throw new Exception("Volume undo");
 Shot("work/group-small.png",860,600);
 Load("work/ref.docx");Label("FileLabel","参考格式.docx");
 if(counts[11]!=3||counts[12]!=2)throw new Exception("Caption counts");
 search.Text="可视化模版";rows.SelectedIndex=0;
 if(!C<Button>("SameCaption").IsEnabled||C<Button>("Same").IsEnabled)throw new Exception("Caption action");
 Press("SameCaption");
 if(rows.SelectedItems.Count!=2||rows.Items.Count!=2||search.Text!=""||rows.SelectedItems.Cast<Block>().Any(x=>x.Guess!=12))throw new Exception("Same figure");
 Shot("work/cap-figure.png",1050,790);
 ((Button)C<UniformGrid>("Paras").Children[2]).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
 if(engine.Items.Count(x=>x.Mode==12)!=2||engine.Items.Any(x=>x.Guess!=12&&x.Mode!=0))throw new Exception("Figure apply");
 if(!File.Exists("work/fig-only.docx"))engine.Save("work/fig-only.docx",false,true);
 Press("Undo");Press("Back");
 ((Button)C<WrapPanel>("CaptionStrip").Children[1]).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
 if(rows.SelectedItems.Count!=3||rows.Items.Count!=3||groupLevel!=11)throw new Exception("Tables");
 rows.SelectedItems.Remove(rows.Items[0]);
 ((Button)C<UniformGrid>("Paras").Children[3]).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
 if(engine.Items.Count(x=>x.Mode==11)!=2||engine.Items[11].Mode!=0||engine.Items.Any(x=>x.Guess!=11&&x.Mode!=0))throw new Exception("Table exclusion");
 if(!File.Exists("work/table-subset.docx"))engine.Save("work/table-subset.docx",false,true);
 Shot("work/cap-table.png",1050,790);
 Press("Undo");Press("Clear");rows.SelectedIndex=0;Press("Restore");SelectLevel(11);
 if(rows.Items.Count!=2||counts[11]!=2)throw new Exception("Locked caption");
 Press("Reset");Press("Back");SelectLevel(12);Apply(11);
 if(counts[11]!=5||counts[12]!=0||rows.Items.Count!=2)throw new Exception("Reclassify caption");
 Press("Undo");Press("Back");SelectLevel(12);Apply(12);SelectLevel(11);Apply(11);
 if(engine.Items.Count(t=>t.Mode>0)!=5)throw new Exception("Both captions");
 if(!File.Exists("work/caps-both.docx"))engine.Save("work/caps-both.docx",false,true);
 Press("Reset");Press("Back");Load("work/userin.docx");
 if(counts[11]!=3||counts[12]!=2)throw new Exception("Unstyled captions");
 SelectLevel(11);search.Text="功能设计";Press("SelectAll");Apply(11);
 if(engine.Items.Count(x=>x.Mode!=0)!=2)throw new Exception("Caption search");
 Press("Reset");Press("Back");Load("work/cap-many.docx");SelectLevel(12);
 if(rows.SelectedItems.Count!=500||counts[11]!=300)throw new Exception("Caption volume");
 Apply(12);if(engine.Items.Count(x=>x.Mode==12)!=500||engine.Items.Any(x=>x.Guess!=12&&x.Mode!=0))throw new Exception("Caption volume apply");
 Press("Undo");SelectLevel(11);Apply(11);
 if(engine.Items.Count(x=>x.Mode==11)!=300||engine.Items.Any(x=>x.Guess!=11&&x.Mode!=0))throw new Exception("Table volume apply");
 Press("Undo");if(engine.Items.Any(x=>x.Mode!=0))throw new Exception("Caption undo");
 Shot("work/cap-small.png",860,570);
 Load("work/ref.docx");
 if(engine.Assets.Count(t=>t.Table)!=3||engine.Assets.Count(t=>!t.Table)!=2||engine.Assets.Any(t=>t.Inside&&!t.Table))throw new Exception("Reference table exclusion");
 Load("work/objects.docx");
 var modal=Inventory();var panel=(DockPanel)modal.Content;
 var dim=new Size(940,595);panel.Background=Brushes.White;panel.Measure(dim);panel.Arrange(new Rect(dim));panel.UpdateLayout();
 var render=new RenderTargetBitmap(940,595,96,96,PixelFormats.Pbgra32);render.Render(panel);
 var enc=new PngBitmapEncoder();enc.Frames.Add(BitmapFrame.Create(render));using(var fs=File.Create("work/objects.png"))enc.Save(fs);
 var grid=panel.Children.OfType<DataGrid>().First();
 if(grid.Items.Count!=6||engine.Assets.Any(t=>t.Inside&&!t.Table))throw new Exception("Inventory");
 var chosen=grid.Items.Cast<Engine.Asset>().First(t=>t.Pick);chosen.Name="设备运行趋势";
 panel.Children.OfType<DockPanel>().First().Children.OfType<Button>().First().RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
 if(engine.Plan.Count!=5||!C<Button>("Save").IsEnabled)throw new Exception("Commit");
 Press("Undo");if(engine.Plan.Count!=0)throw new Exception("Undo plan");
 Load("work/ref.docx");
 foreach(bool isToc in new[]{true,false}){
 var dialog=LayoutWindow(isToc);var root=(DockPanel)dialog.Content;var size=new Size(530,560);
 root.Measure(size);root.Arrange(new Rect(size));root.UpdateLayout();
 var shot=new RenderTargetBitmap(530,560,96,96,PixelFormats.Pbgra32);shot.Render(root);var encoder=new PngBitmapEncoder();encoder.Frames.Add(BitmapFrame.Create(shot));using(var fs=File.Create(isToc?"work/toc-ui.png":"work/page-ui.png"))encoder.Save(fs);
 root.Children.OfType<StackPanel>().First().Children.OfType<Button>().Last().RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
 }
 if(!engine.Layout.Toc||engine.Layout.PageMode!=2||!C<Button>("Save").IsEnabled)throw new Exception("Layout commit");
 Press("Undo");if(engine.Layout.PageMode!=0||!engine.Layout.Toc)throw new Exception("Undo page");
 Press("Undo");if(engine.Layout.Active)throw new Exception("Undo contents");
 Console.WriteLine("PASS");

}
#endif
 [STAThread] public static void Main(string[] args){
 try{var app=new Application();var ui=new Simple();
#if QA
 ui.Check();
#else
 if(args.Length>0)ui.win.Loaded+=(s,e)=>ui.Load(args[0]);app.Run(ui.win);
#endif
 }catch(Exception e){
#if QA
 Console.WriteLine(e);Environment.ExitCode=1;
#else
 MessageBox.Show(e.Message,"简排");
#endif
 }
 }
}









