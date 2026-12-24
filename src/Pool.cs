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
  static Account ReadSlot(int i){return i==0?Vault.Load():Vault.Read(Key(i));}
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
    using(var f=new Form{Text="账号库 · 连接优先级",ClientSize=new Size(558,365),StartPosition=FormStartPosition.CenterParent,FormBorderStyle=FormBorderStyle.FixedDialog,MaximizeBox=false,MinimizeBox=false,Font=new Font("Microsoft YaHei UI",9),BackColor=Color.White}){
     var list=new ListBox{Bounds=new Rectangle(22,60,232,190),Font=new Font("Microsoft YaHei UI",11),ItemHeight=40,DrawMode=DrawMode.OwnerDrawFixed,IntegralHeight=false};
     list.DrawItem+=(o,b)=>{if(b.Index<0)return;b.DrawBackground();TextRenderer.DrawText(b.Graphics,list.Items[b.Index].ToString(),list.Font,b.Bounds,b.ForeColor,TextFormatFlags.Left|TextFormatFlags.VerticalCenter|TextFormatFlags.EndEllipsis);};
     var u=new TextBox{MaxLength=128,Bounds=new Rectangle(282,86,250,30)};
     var pw=new TextBox{UseSystemPasswordChar=true,MaxLength=256,Bounds=new Rectangle(282,157,250,30)};
     var msg=new Label{Bounds=new Rectangle(22,310,515,46),ForeColor=Color.Teal};
     Label L(string t,int x,int y,int w){return new Label{Text=t,Bounds=new Rectangle(x,y,w,25)};}
     Button B(string t,int x,int y,int w){return new Button{Text=t,Bounds=new Rectangle(x,y,w,36),FlatStyle=FlatStyle.Standard};}
     var up=B("↑ 上移",22,259,110);var down=B("↓ 下移",144,259,110);
     var save=B("保存此账号",282,211,147);var remove=B("移除",441,211,91);
     f.Controls.AddRange(new Control[]{L("从上到下依次尝试，首位为默认账号。请仅添加获授权的账号。",22,20,525),list,up,down,L("校园网账号",282,59,250),u,L("密码（原账号留空则保留）",282,130,255),pw,save,remove,msg,L("密码保存在 Windows 凭据管理器",282,266,260)});
     int count=0;
     void RefreshList(int pos){
      list.Items.Clear();count=0;
      foreach(int id in order){
       var a=ReadSlot(id);
       list.Items.Add("  "+(list.Items.Count+1)+"     "+(a==null?"＋ 添加账号":a.User));
       if(a!=null)count++;
      }
      list.SelectedIndex=Math.Min(pos,Math.Min(count,3));
     }
     list.SelectedIndexChanged+=(o,args)=>{
      int i=list.SelectedIndex;if(i<0)return;
      if(i>count){list.SelectedIndex=count;return;}
      u.Text=ReadSlot(order[i])?.User??"";pw.Clear();
      up.Enabled=i>0&&i<count;down.Enabled=i<count-1;remove.Enabled=i<count;
      msg.Text="编辑后请先保存，再切换账号。排序操作立即生效。";
     };
     void Shift(int n){
      int i=list.SelectedIndex;
      try{Store(SwapPriority(order,i,i+n));RefreshList(i+n);msg.Text="优先级已保存，密码随账号移动。";}
      catch{msg.Text="顺序保存失败，请检查目录权限。";}
     }
     up.Click+=(o,args)=>Shift(-1);down.Click+=(o,args)=>Shift(1);
     save.Click+=(o,args)=>{
      try{
       int i=list.SelectedIndex,id=order[i];var name=u.Text.Trim();var old=ReadSlot(id);
       if(name.Length==0 || (pw.Text.Length==0 && old?.User!=name)){msg.Text="新增或更换账号时请填写密码。";return;}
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
     RefreshList(0);f.ShowDialog(this);
     savedUser=loadAccount()?.User;user.Text=savedUser??"";password.Clear();dirty=false;Hint();
     failures=0;locked=false;next=DateTime.MinValue;
     if(savedUser==null){settings.Monitoring=false;settings.Save(directory);Display("自动检查已暂停","请先添加账号");}
     UpdateActions();
    }
   }catch{Message("无法打开账号库，请检查 Windows 凭据管理器",true);}
   finally{timer.Start();}
  }
 }
}


