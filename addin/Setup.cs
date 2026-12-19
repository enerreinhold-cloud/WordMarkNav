using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly:AssemblyTitle("Word 标注导航 · 安装与卸载")]

namespace WordMarkNav {
    internal static class Setup {
        const string id="{"+Names.Guid+"}";
        const string cls=@"Software\Classes\CLSID\"+id;
        const string prog=@"Software\Classes\"+Names.ProgID;
        const string entry=@"Software\Microsoft\Office\Word\Addins\"+Names.ProgID;
        const string marker="WordMarkNavOwner";
        static readonly string[] owned={cls,prog,entry};
        static readonly string folder=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"WordMarkNav","2.3");
        static readonly string source=Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
        static readonly string[] files={Names.Helper,Names.Dll};
        static readonly Version version=typeof(Setup).Assembly.GetName().Version;
        static string Target(string name){return Path.Combine(folder,name);}
        static string Input(string name){return Path.Combine(source,name);}
        static RegistryKey user=Registry.CurrentUser;

        [STAThread]
        static int Main(string[] args){
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            if(args.Length==1&&args[0]=="--version"){Console.WriteLine(version);return 0;}
            if(args.Length==0){
                using(var form=new Form {
                    Text=Names.Display,FormBorderStyle=FormBorderStyle.FixedDialog,MaximizeBox=false,MinimizeBox=false,
                    StartPosition=FormStartPosition.CenterScreen,Font=new Font("Microsoft YaHei UI",10),
                    AutoScaleMode=AutoScaleMode.Dpi,ClientSize=new Size(482,206)
                }){
                    var info=new Label{Location=new Point(18,16),Size=new Size(450,122),
                        Text="为当前用户安装 Word 桌面版标注导航。\r\n\r\n请先保存文档，退出 Word 和旧版标注导航。\r\n安装后，重新打开 Word 即可使用“标注导航”选项卡。\r\n卸载将保留你的偏好设置。"};
                    var install=new Button{Text="安装 / 修复",Location=new Point(115,147),Size=new Size(130,40)};
                    var remove=new Button{Text="卸载",Location=new Point(253,147),Size=new Size(100,40)};
                    var close=new Button{Text="关闭",Location=new Point(361,147),Size=new Size(100,40)};
                    install.Click+=(s,e)=>{if(Run(true,false)==0)form.Close();};
                    remove.Click+=(s,e)=>{if(Run(false,false)==0)form.Close();};
                    close.Click+=(s,e)=>form.Close();
                    form.Controls.AddRange(new Control[]{info,install,remove,close});
                    form.AcceptButton=install;form.CancelButton=close;
                    Application.Run(form);
                }
                return 0;
            }
            if(args.Length>2||(args.Length==2&&args[1]!="--quiet")||
               (args[0]!="--install"&&args[0]!="--uninstall"))return 2;
            return Run(args[0]=="--install",args.Length==2);
        }
        static int Run(bool install,bool quiet){
            try{
                CheckOwnership();
                if(install)Install();else Remove();
                if(!quiet)MessageBox.Show(install?"安装完成。请重新打开 Word，在功能区选择“标注导航”。":"已卸载 Word 标注导航 2.3。",Names.Display,MessageBoxButtons.OK,MessageBoxIcon.Information);
                return 0;
            }catch(Exception ex){
                string msg=(install?"安装":"卸载")+"未完成。\r\n"+ex.Message+"\r\n请保存文档，关闭 Word 和标注导航后再试。";
                if(!quiet)MessageBox.Show(msg,Names.Display,MessageBoxButtons.OK,MessageBoxIcon.Warning);
                else Console.Error.WriteLine(msg);
                return 1;
            }
        }
        static void CheckOwnership(){
            foreach(string sub in owned)
                using(var key=user.OpenSubKey(sub)){
                    if(key!=null&&(key.GetValue(marker) as string)!=id)
                        throw new InvalidOperationException("已有其他注册信息占用相同的加载项标识，已停止操作。");
                }
            if(Directory.Exists(folder)&&(File.GetAttributes(folder)&FileAttributes.ReparsePoint)!=0)
                throw new IOException("安装目录是链接，无法安全更新。");
            foreach(string file in files){
                var dest=Target(file);
                if(!File.Exists(dest))continue;
                if((File.GetAttributes(dest)&FileAttributes.ReparsePoint)!=0||
                   AssemblyName.GetAssemblyName(dest).Name!=Path.GetFileNameWithoutExtension(file))
                    throw new IOException("安装目录存在同名的其他文件，已停止操作。");
            }
        }
        static void Install(){
            foreach(var file in files){
                string src=Input(file);
                if(!File.Exists(src))throw new FileNotFoundException("请将压缩包完整解压。缺少 "+file+"。");
                var m=AssemblyName.GetAssemblyName(src);
                if(m.Name!=Path.GetFileNameWithoutExtension(file)||m.Version!=version)
                    throw new IOException(file+" 的版本与安装程序不匹配。");
            }
            var assembly=AssemblyName.GetAssemblyName(Input(Names.Dll));
            Directory.CreateDirectory(folder);
            var undo=new Stack<Action>();
            try{
                foreach(string file in files){
                    string dest=Target(file);
                    byte[] original=File.Exists(dest)?File.ReadAllBytes(dest):null;
                    byte[] next=File.ReadAllBytes(Input(file));
                    if(original!=null&&original.SequenceEqual(next))continue;
                    File.WriteAllBytes(dest,next);
                    undo.Push(()=>{if(original==null)File.Delete(dest);else File.WriteAllBytes(dest,original);});
                }
                foreach(var sub in owned)Put(sub,marker,id,undo);
                Put(prog,"",Names.Display,undo);
                Put(prog+@"\CLSID","",id,undo);
                Put(cls,"",Names.ClassName,undo);
                Put(cls+@"\ProgId","",Names.ProgID,undo);
                string server=cls+@"\InprocServer32";
                Put(server,"","mscoree.dll",undo);
                Put(server,"ThreadingModel","Both",undo);
                foreach(string key in new[]{server,server+@"\"+version}){
                    Put(key,"Class",Names.ClassName,undo);
                    Put(key,"Assembly",assembly.FullName,undo);
                    Put(key,"RuntimeVersion","v4.0.30319",undo);
                    Put(key,"CodeBase",new Uri(Target(Names.Dll)).AbsoluteUri,undo);
                }
                Put(entry,"FriendlyName",Names.Display,undo);
                Put(entry,"Description","在 Word 导航中查看高亮并跳转到标注文字。",undo);
                Put(entry,"CommandLineSafe",0,undo);
                Put(entry,"LoadBehavior",3,undo);
            }catch{
                while(undo.Count>0)try{undo.Pop()();}catch{}
                throw;
            }
        }
        static void Put(string path,string name,object value,Stack<Action> undo){
            using(var prior=user.OpenSubKey(path)){
                if(prior==null)undo.Push(()=>user.DeleteSubKey(path,false));
            }
            using(var k=user.CreateSubKey(path)){
                object old=k.GetValue(name,null,RegistryValueOptions.DoNotExpandEnvironmentNames);
                RegistryValueKind kind=old==null?RegistryValueKind.None:k.GetValueKind(name);
                k.SetValue(name,value);
                undo.Push(()=>{
                    using(var reset=user.OpenSubKey(path,true)){
                        if(old==null)reset.DeleteValue(name,false);
                        else reset.SetValue(name,old,kind);
                    }
                });
            }
        }
        static void Remove(){
            // Never touch Office resiliency / trust policy, user documents or preferences.
            foreach(var file in files){
                string dest=Target(file);
                if(File.Exists(dest))using(File.Open(dest,FileMode.Open,FileAccess.ReadWrite,FileShare.None)){}
            }
            foreach(var path in new[]{entry,prog,cls})
                user.DeleteSubKeyTree(path,false);
            foreach(string file in files)if(File.Exists(Target(file)))File.Delete(Target(file));
            if(Directory.Exists(folder)&&!Directory.EnumerateFileSystemEntries(folder).Any())Directory.Delete(folder);
        }
    }
}
