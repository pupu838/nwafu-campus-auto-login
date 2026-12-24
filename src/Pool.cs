using System;
using System.IO;
using System.Drawing;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Collections.Generic;
namespace Campus {
 internal static class Audit {
  static DateTime last;
  internal static void Write(string dir,string msg) {
   try {
    var now=DateTime.Now;
    var d=Directory.CreateDirectory(Path.Combine(dir,"logs"));
    if(last!=now.Date){
     foreach(var f in d.GetFiles("campus-????-??-??.log"))
      if(f.LastWriteTime.Date<now.Date.AddDays(-29)) f.Delete();
     last=now.Date;
    }
    File.AppendAllText(Path.Combine(d.FullName,"campus-"+now.ToString("yyyy-MM-dd")+".log"),now.ToString("HH:mm:ss")+" "+msg+Environment.NewLine);
   } catch(IOException){} catch(UnauthorizedAccessException){}
  }
 }
 internal sealed partial class Client {
  static string Key(int i){return i==0?"NWAFUAutoLogin/client":"NWAFUAutoLogin/backup-"+i;}
  static Account ReadSlot(int i){
#if TEST
   return i<3?new Account("campus_0"+(i+1),"Demo-pass-"+(i+1)):null;
#else
   return i==0?Vault.Load():Vault.Read(Key(i));
#endif
  }
  int[] order={0,1,2,3};
  string OrderPath {get{return Path.Combine(directory,"priority.txt");}}
  internal static int[] ParseOrder(string s){
   var ids=Array.ConvertAll(s.Split(','),int.Parse);
   if(ids.Length!=4 || new HashSet<int>(ids).Count!=4 || Array.Exists(ids,x=>x<0||x>3))throw new InvalidDataException();
   return ids;
  }
  internal static int[] SwapPriority(int[] ids,int a,int b){
   var copy=(int[])ids.Clone();int tmp=copy[a];copy[a]=copy[b];copy[b]=tmp;return copy;
  }
  void Store(int[] ids){
   Directory.CreateDirectory(directory);
   File.WriteAllText(OrderPath+".new",string.Join(",",ids));
   if(File.Exists(OrderPath))File.Replace(OrderPath+".new",OrderPath,null);
   else File.Move(OrderPath+".new",OrderPath);
   order=ids;
  }
  internal static bool Switchable(Result r){return r==Result.Busy || r==Result.NoInternet;}
  async Task<Result> Failover(Account primary,CancellationToken token){
   var used=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
   Result r=Result.NoInternet;
   for(int pos=0;pos<order.Length;pos++){
    token.ThrowIfCancellationRequested();
    var a=pos==0?primary:ReadSlot(order[pos]);
    if(a==null || !used.Add(a.User))continue;
    r=await checkNetwork(this,directory,a,token);
    token.ThrowIfCancellationRequested();
    if(r!=Result.Online)Audit.Write(directory,"priority="+(pos+1)+" outcome="+r);
    if(!Switchable(r) || (r==Result.NoInternet && !Portal.LastSubmission))return r;
    await Task.Delay(1500,token);
   }
   return r;
  }
  void Pool(object sender,EventArgs e){
   if(pending!=null){Message("本轮检查结束后再编辑账号库",false);return;}
   if(dirty){Message("请先保存首页设置",true);return;}
   timer.Stop();
   try{
    using(var f=new Form{Text="NWAFU 校园网   ·   账号库   v3.0",ClientSize=new Size(720,448),StartPosition=FormStartPosition.CenterParent,FormBorderStyle=FormBorderStyle.FixedDialog,MaximizeBox=false,MinimizeBox=false,AutoScaleMode=AutoScaleMode.None,BackColor=Color.White}){
     var green=Color.FromArgb(0,108,96);var ink=Color.FromArgb(24,46,46);var grey=Color.FromArgb(94,113,113);
     var tint=Color.FromArgb(225,244,239);var soft=Color.FromArgb(244,248,247);
     Font F(int size,bool strong=false){return new Font("Microsoft YaHei UI",size*scale,strong?FontStyle.Bold:FontStyle.Regular,GraphicsUnit.Pixel);}
     f.Font=F(14);
     Label L(string t,int x,int y,int w,int h,int size,Color c,bool strong=false){
      var l=new Label{Text=t,Bounds=new Rectangle(x,y,w,h),TextAlign=ContentAlignment.MiddleLeft,Font=F(size,strong),ForeColor=c,BackColor=Color.Transparent};f.Controls.Add(l);return l;
     }
     Button B(string t,int x,int y,int w,Color bg,Color fg){
      var b=new Button{Text=t,Bounds=new Rectangle(x,y,w,40),BackColor=bg,ForeColor=fg,Cursor=Cursors.Hand,FlatStyle=FlatStyle.Flat,Font=F(14,true)};
      b.FlatAppearance.BorderSize=0;f.Controls.Add(b);return b;
     }
     TextBox Input(int y,string name){
      var frame=new Panel{BackColor=soft,Bounds=new Rectangle(332,y,352,48)};
      var t=new TextBox{AccessibleName=name,UseSystemPasswordChar=false,BorderStyle=BorderStyle.None,BackColor=soft,ForeColor=ink,Font=F(17),Bounds=new Rectangle(14,12,324,26)};
      frame.Controls.Add(t);f.Controls.Add(frame);return t;
     }
     f.Paint+=(o,e)=>{using(var brush=new SolidBrush(soft))e.Graphics.FillRectangle(brush,0,0,Px(294),f.ClientSize.Height);};
     L("连接顺序",26,22,164,40,23,ink,true);
     var counter=L("",220,26,60,32,14,grey);
     L("从上到下依次尝试",27,63,245,24,14,grey);
     var list=new ListBox{Bounds=new Rectangle(18,103,258,224),BorderStyle=BorderStyle.None,BackColor=soft,Font=F(16),ItemHeight=55,DrawMode=DrawMode.OwnerDrawFixed,IntegralHeight=false};
     f.Controls.Add(list);
     using(var num=F(13,true)){
     list.DrawItem+=(o,b)=>{
      if(b.Index<0||b.Index>=list.Items.Count)return;
      bool sel=(b.State&DrawItemState.Selected)!=0;
      var r=b.Bounds;r.Inflate(0,-3);
      using(var brush=new SolidBrush(sel?tint:soft))b.Graphics.FillRectangle(brush,r);
      if(sel)using(var brush=new SolidBrush(green))b.Graphics.FillRectangle(brush,r.X,r.Y,3,r.Height);
      var fl=TextFormatFlags.VerticalCenter|TextFormatFlags.EndEllipsis|TextFormatFlags.NoPrefix|TextFormatFlags.SingleLine;
      TextRenderer.DrawText(b.Graphics,(b.Index+1).ToString("00"),num,new Rectangle(Px(12),r.Y,Px(34),r.Height),sel?green:grey,fl);
      TextRenderer.DrawText(b.Graphics,list.Items[b.Index].ToString(),list.Font,new Rectangle(Px(49),r.Y,Px(202),r.Height),sel?green:ink,fl);
     };
     var up=B("↑  上移",21,333,121,Color.White,green);var down=B("↓  下移",152,333,121,Color.White,green);
     var add=B("＋  添加账号",21,385,252,tint,green);
     var head=L("编辑账号",332,22,230,40,23,ink,true);
     var remove=B("移除",615,23,69,Color.White,Color.FromArgb(175,63,52));
     var msg=L("",333,63,355,30,14,grey);
     L("校园网账号",332,112,310,26,14,grey,true);
     var u=Input(144,"校园网账号");u.MaxLength=128;
     L("登录密码",332,217,310,26,14,grey,true);
     var pw=Input(249,"登录密码");pw.MaxLength=512;
     var save=B("保存账号",332,333,352,green,Color.White);
     L("凭据保存在本机 Windows 凭据管理器",334,388,357,34,13,grey);
     int count=0;bool editing=false,loading=false;
     void Changed(){
      if(loading)return;
      editing=true;list.Enabled=up.Enabled=down.Enabled=add.Enabled=remove.Enabled=false;
      msg.Text="有未保存的修改，按 Esc 放弃"; 
     }
     u.TextChanged+=(o,a)=>Changed();pw.TextChanged+=(o,a)=>Changed();
     void SelectRow(int i){
      loading=true;editing=false;list.Enabled=true;
      var a=i<count?ReadSlot(order[i]):null;
      u.Text=a?.User??"";pw.Text=a?.Password??"";
      head.Text=a==null?"添加账号":"编辑账号";
      msg.Text=a==null?"填写账号和密码后保存":i==0?"首选账号":"备用账号  ·  第 "+(i+1)+" 顺位";
      up.Enabled=i>0&&i<count;down.Enabled=i<count-1;remove.Visible=remove.Enabled=i<count;
      add.Enabled=count<4&&i<count;loading=false;
     }
     void RefreshList(int pos){
      loading=true;list.Items.Clear();count=0;
      foreach(int id in order){var a=ReadSlot(id);if(a!=null){list.Items.Add(a.User);count++;}}
      counter.Text=count+" / 4";
      if(count>0)list.SelectedIndex=Math.Min(count-1,pos);
      SelectRow(count==0?0:list.SelectedIndex);
     }
     f.KeyPreview=true;f.KeyDown+=(o,a)=>{if(a.KeyCode==Keys.Escape){RefreshList(Math.Max(list.SelectedIndex,0));a.SuppressKeyPress=true;}};
     f.FormClosing+=(o,a)=>{if(editing && MessageBox.Show(f,"放弃未保存的修改？","账号库",MessageBoxButtons.YesNo)!=DialogResult.Yes)a.Cancel=true;};
     list.SelectedIndexChanged+=(o,a)=>{if(!loading&&list.SelectedIndex>=0)SelectRow(list.SelectedIndex);};
     add.Click+=(o,a)=>{list.ClearSelected();SelectRow(count);u.Focus();};
     f.AcceptButton=save;
     void Shift(int n){
      int i=list.SelectedIndex;
      try{Store(SwapPriority(order,i,i+n));RefreshList(i+n);msg.Text="优先级已保存，密码随账号移动。";}
      catch{msg.Text="顺序保存失败，请检查目录权限。";}
     }
     up.Click+=(o,args)=>Shift(-1);down.Click+=(o,args)=>Shift(1);
     save.Click+=(o,args)=>{
      try{
       int i=list.SelectedIndex<0?count:list.SelectedIndex,id=order[i];var name=u.Text.Trim();var old=ReadSlot(id);
       if(name.Length==0 || (pw.Text.Length==0)){msg.Text="新增或更换账号时请填写密码。";return;}
       foreach(int k in order)if(k!=id && string.Equals(ReadSlot(k)?.User,name,StringComparison.OrdinalIgnoreCase)){msg.Text="该账号已经在列表中。";return;}
       Vault.Save(new Account(name,pw.Text.Length==0?old.Password:pw.Text),Key(id));
       RefreshList(i);msg.Text="账号已保存。";
      }catch{msg.Text="保存失败，请检查 Windows 凭据管理器。";}
     };
     remove.Click+=(o,args)=>{
      if(MessageBox.Show(f,"移除所选账号及其保存的密码？","账号库",MessageBoxButtons.YesNo)!=DialogResult.Yes)return;
      try{
       int i=list.SelectedIndex,id=order[i];
       var ids=(int[])order.Clone();Array.Copy(ids,i+1,ids,i,3-i);ids[3]=id;
       Store(ids);
       if(id==0)Vault.Forget();else Vault.Remove(Key(id));
       RefreshList(0);msg.Text="已移除。";
      }catch{msg.Text="移除未完成，请重新打开账号库核对。";}
     };
     f.Scale(new SizeF(scale,scale));list.ItemHeight=Px(55);
     RefreshList(0);
#if TEST
     f.Opacity=0;f.ShowInTaskbar=false;f.Show();f.Update();var handle=f.Handle;var uh=u.Handle;var ph=pw.Handle;
     foreach(Control c in f.Controls){var h=c.Handle;}
     list.SelectedIndex=1;
     if(pw.UseSystemPasswordChar||pw.Text!="Demo-pass-2")throw new Exception("preview");
     using(var bmp=new Bitmap(f.Width,f.Height)){f.DrawToBitmap(bmp,new Rectangle(Point.Empty,f.Size));bmp.Save(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"pool.png"));}
     return;
#else
     f.ShowDialog(this);
#endif
     }
#if !TEST
     ShowAccount(loadAccount());Message("已同步账号和连接顺序。",false);
     failures=0;locked=false;next=DateTime.MinValue;
     if(savedUser==null){settings.Monitoring=false;settings.Save(directory);Display("自动检查已暂停","请先添加账号");}
     UpdateActions();
#endif
    }
   }
#if TEST
   catch {throw;}
#else
   catch{Message("无法打开账号库，请检查 Windows 凭据管理器",true);}
#endif
   finally{timer.Start();}
  }
 }
}




