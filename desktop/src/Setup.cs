using System;
using System.Reflection;
using System.IO;
using Microsoft.Win32;
using System.Diagnostics;
using System.Windows.Forms;
using System.Text;
using System.Runtime.InteropServices;
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyTitle("用例预览安装与卸载")]
internal static class Setup {
    const string Product="CaseLens.Preview", Control="CaseLens.EvidencePane";
    const string Clsid="{9F13CD0D-459E-4686-942D-E3941BD612B7}",Ctlid="{5E138F18-9803-414F-9897-0183F29A84CE}";
    const string Owner="CaseLensInstaller",Marker="CaseLens.Preview.1";
    const string Classes=@"Software\Classes\",Addin=@"Software\Microsoft\Office\Excel\Addins\CaseLens.Preview";
    static string Folder=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"CaseLens","Preview");
    static string Dll=Path.Combine(Folder,"CasePreview.Excel.dll"),Source=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"CasePreview.Excel.dll");
    static string[] Roots=new[]{Classes+@"CLSID\"+Clsid,Classes+Product,Classes+@"CLSID\"+Ctlid,Classes+Control,Addin};
    static RegistryKey User;
    // A packaged launcher may virtualize both LocalAppData and HKCU. A successful
    // in-process readback in that environment cannot prove discovery by desktop Excel.
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode)]
    static extern int GetCurrentPackageFullName(ref int length, StringBuilder name);
    static bool HasPackageIdentity(){
        int length=0;
        try{return GetCurrentPackageFullName(ref length,null)==122 && length>0;}
        catch(EntryPointNotFoundException){return false;}
    }
    static bool Foreign(string relative){
        using(var k=User.OpenSubKey(relative))return k!=null && (string)k.GetValue(Owner)!=Marker;
    }
    static void RegisterClass(string progId,string id,AssemblyName asm,bool panel){
        using(var prog=User.CreateSubKey(Classes+progId)){
            prog.SetValue(Owner,Marker);prog.SetValue("",progId);
            using(var key=prog.CreateSubKey("CLSID"))key.SetValue("",id);
        }
        using(var cls=User.CreateSubKey(Classes+@"CLSID\"+id)){
            cls.SetValue(Owner,Marker);cls.SetValue("",progId);
            using(var key=cls.CreateSubKey("ProgId"))key.SetValue("",progId);
            if(panel)using(var control=cls.CreateSubKey("Control")){}
            using(var server=cls.CreateSubKey("InprocServer32")){
                server.SetValue("","mscoree.dll");server.SetValue("ThreadingModel","Both");
                server.SetValue("Class",progId);server.SetValue("Assembly",asm.FullName);
                server.SetValue("CodeBase",new Uri(Dll).AbsoluteUri);
                server.SetValue("RuntimeVersion","v4.0.30319");
            }
        }
    }
    static bool Exists(string path){using(var k=User.OpenSubKey(path))return k!=null;}
    static void Remove(){
        for(int j=Roots.Length-1;j>=0;j--){
            string root=Roots[j];
            if(!Exists(root))continue;
            if(Foreign(root))throw new InvalidOperationException("遇到非本加载项的注册信息，已停止。");
            using(var k=User.OpenSubKey(root)){

            }
            User.DeleteSubKeyTree(root,false);
        }
        if(File.Exists(Dll)){
            if(!File.Exists(Source)||!SameFile(Dll,Source))throw new IOException("已解除注册，保留不同版本的 DLL。");
            File.Delete(Dll);
        }
        if(Directory.Exists(Folder)&&Directory.GetFileSystemEntries(Folder).Length==0)Directory.Delete(Folder);
        var par=Path.GetDirectoryName(Folder);
        if(Directory.Exists(par)&&Directory.GetFileSystemEntries(par).Length==0)Directory.Delete(par);
        const string dataKey=@"Software\Microsoft\Office\Excel\AddinsData\CaseLens.Preview";
        using(var k=User.OpenSubKey(dataKey)){
            if(k==null||k.SubKeyCount>0||k.ValueCount!=1||Array.IndexOf(k.GetValueNames(),"LoadCount")<0)return;
        }
        User.DeleteSubKey(dataKey,false);
    }
    static bool SameFile(string a,string b){
        using(var sha=System.Security.Cryptography.SHA256.Create()){
            return Convert.ToBase64String(sha.ComputeHash(File.ReadAllBytes(a)))==Convert.ToBase64String(sha.ComputeHash(File.ReadAllBytes(b)));
        }
    }
    static void Install(){
        foreach(var root in Roots) if(Exists(root))throw new InvalidOperationException("当前用户已有同名注册项，请先核实已有安装。");
        if(Directory.Exists(Folder)||File.Exists(Folder))throw new InvalidOperationException("安装目录已存在，未覆盖。");
        using(var sha=System.Security.Cryptography.SHA256.Create()) {
            if(BitConverter.ToString(sha.ComputeHash(File.ReadAllBytes(Source))).Replace("-","")!="__DLL_SHA256__")
                throw new InvalidDataException("组件与本安装包不匹配。请使用同一版本的完整压缩包。");
        }
        var asm=AssemblyName.GetAssemblyName(Source);
        if(asm.Name!="CasePreview.Excel") throw new InvalidDataException();
        foreach(var dep in new[]{"office, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c","Microsoft.Office.Interop.Excel, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c","Extensibility, Version=7.0.3300.0, Culture=neutral, PublicKeyToken=b03f5f7f11d50a3a"}) Assembly.Load(dep);
        try{
            Directory.CreateDirectory(Folder); File.Copy(Source,Dll,false);
            RegisterClass(Product,Clsid,asm,false);RegisterClass(Control,Ctlid,asm,true);
            using(var k=User.CreateSubKey(Addin)){
                k.SetValue(Owner,Marker);
                k.SetValue("FriendlyName","用例预览");
                k.SetValue("Description","在右侧预览验收工作簿内的截图、录屏与测试记录。");
                k.SetValue("LoadBehavior",3,RegistryValueKind.DWord);
            }

        }catch{Remove();throw;}
    }
    [STAThread]
    static int Main(string[] args){

        var title="Excel 用例预览";
        try{
            if(HasPackageIdentity()){
                MessageBox.Show("当前启动方式可能将加载项安装到隔离环境。请在 Windows 文件资源管理器中双击安装程序，再从那里打开 Excel。未修改安装。",title,MessageBoxButtons.OK,MessageBoxIcon.Information);
                return 2;
            }
            User=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,RegistryView.Registry64);
            bool remove=Exists(Addin);
            foreach(var key in Roots)if(Foreign(key))throw new InvalidOperationException("发现同名注册项，未修改。");

            {
                if(Process.GetProcessesByName("EXCEL").Length>0)throw new InvalidOperationException("请保存并关闭 Excel 后重试。");
                var confirm=remove?"从当前 Windows 用户卸载用例预览？工作簿将保持不变。":"为当前用户安装 Excel 用例预览？\n\n适用于 Windows 64 位桌面 Excel。插件仅在专用验收工作簿中显示侧栏，不会修改文档。";
                if(MessageBox.Show(confirm,title,MessageBoxButtons.YesNo,MessageBoxIcon.Question)!=DialogResult.Yes)return 0;
            }
            if(remove)Remove();else Install();
            MessageBox.Show(remove?"已卸载。":"已安装。请用 Excel 打开归档。关闭预览后，双击 B 列用例编号可再次打开。再次运行本程序可卸载。",title);
            return 0;
        }catch(Exception ex){
            MessageBox.Show(ex.Message,title,MessageBoxButtons.OK,MessageBoxIcon.Warning);
            return 1;
        }finally{if(User!=null)User.Close();}
    }
}
