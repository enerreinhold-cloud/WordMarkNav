using System;
using System.Diagnostics;
using System.IO;
using System.IO.Pipes;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Text;
using System.Threading;
using Microsoft.Win32.SafeHandles;

// The ribbon sends verbs and window identifiers only. No document content
// crosses this channel. Restrict the endpoint to this user and the Word PID.
internal sealed class OfficeBridge : IDisposable {
    [DllImport("kernel32.dll")] static extern bool GetNamedPipeClientProcessId(SafePipeHandle pipe,out uint id);
    readonly string name="WordMarkNav23."+Process.GetCurrentProcess().SessionId;
    readonly Func<int,IntPtr,string,string> command;
    volatile bool stopping;
    NamedPipeServerStream current;
    internal OfficeBridge(Func<int,IntPtr,string,string> handler){
        command=handler;
        new Thread(Run){IsBackground=true,Name="Word 标注功能区通信"}.Start();
    }
    internal static bool IsWord(int pid){
        if(pid<=0)return false;
        try{
            using(var p=Process.GetProcessById(pid))return !p.HasExited&&p.ProcessName.Equals("WINWORD",StringComparison.OrdinalIgnoreCase);
        }catch{return false;}
    }
    void Run(){
        var acl=new PipeSecurity();
        using(var id=WindowsIdentity.GetCurrent())
            acl.AddAccessRule(new PipeAccessRule(id.User,PipeAccessRights.FullControl,AccessControlType.Allow));
        while(!stopping){
            try{
                using(var pipe=new NamedPipeServerStream(name,PipeDirection.InOut,1,PipeTransmissionMode.Byte,
                    PipeOptions.Asynchronous,256,256,acl)){
                    current=pipe;if(stopping)return;
                    pipe.WaitForConnection();
                    var bytes=new byte[128];int n=0;
                    while(n<bytes.Length){
                        var read=pipe.ReadAsync(bytes,n,bytes.Length-n);
                        if(!read.Wait(1400)||read.Result==0)break;
                        n+=read.Result;if(bytes[n-1]==10)break;
                    }
                    if(n==0||bytes[n-1]!=10)continue;
                    var parts=Encoding.UTF8.GetString(bytes,0,n).Trim().Split(' ');
                    int pid;long handle;uint client;
                    if(parts.Length!=3||!int.TryParse(parts[0],out pid)||!long.TryParse(parts[1],out handle)||
                       !GetNamedPipeClientProcessId(pipe.SafePipeHandle,out client)||pid!=client||!IsWord(pid))continue;
                    var hwnd=(IntPtr)handle;
                    if(hwnd!=IntPtr.Zero&&Desktop.Pid(hwnd)!=pid)hwnd=IntPtr.Zero;
                    var answer=Encoding.UTF8.GetBytes(command(pid,hwnd,parts[2])+"\n");
                    pipe.Write(answer,0,answer.Length);
                }
            }catch(Exception ex){
                if(!stopping){Diagnostic.Note("pipe error "+ex.HResult.ToString("X"));Thread.Sleep(120);}
            }finally{current=null;}
        }
    }
    public void Dispose(){stopping=true;var s=current;if(s!=null)try{s.Dispose();}catch(IOException){}}
}
