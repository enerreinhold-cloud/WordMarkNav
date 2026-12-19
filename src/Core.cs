using System;
using System.Text;
using System.Runtime.InteropServices;
using System.Diagnostics;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;

internal sealed class HighlightSpan {
    public int Start,End,Color;
    public string Text;
    public bool InHeading;
    internal bool Same(HighlightSpan b){
        return Start==b.Start&&End==b.End&&Color==b.Color&&Text==b.Text&&InHeading==b.InHeading;
    }
}
internal sealed class Mark {
    public HighlightSpan[] Spans = new HighlightSpan[0];
    public int Start,Level;
    public string Text;
    public int[] Colors;
}

internal sealed class View {
    public IntPtr Word;
    public int Dpi,Active;
    public Rectangle[] Tabs;
    public Rectangle Tab,Items;
    public Dictionary<int,Rectangle> Rows = new Dictionary<int, Rectangle>();
    public bool Dark;
    public View Move(int dx, int dy){
        return new View {
            Word=Word,Dpi=Dpi,Active=Active,Dark=Dark,Tab=Geo.Shift(Tab,dx,dy),
            Items=Geo.Shift(Items,dx,dy),Tabs=Tabs.Select(r=>Geo.Shift(r,dx,dy)).ToArray()
        };
    }
}

internal static class Geo {
    public static int Px(int units,int dpi){return (int)Math.Round(units*dpi/96.0,MidpointRounding.AwayFromZero);}
    public static Rectangle Shift(Rectangle r, int dx,int dy){
        if(!r.IsEmpty)r.Offset(dx,dy);
        return r;
    }
    public static Rectangle TabAfter(Rectangle[] tabs, Rectangle strip, int dpi){
        if(tabs==null || tabs.Length!=3 || tabs.Any(t=>t.Width<1||t.Height<1))return Rectangle.Empty;
        Rectangle last=tabs[2];
        int stride=Math.Max(tabs[2].Left-tabs[1].Left,Px(38,dpi));
        int w=Math.Min(stride,strip.Right-last.Right-Px(1,dpi));
        if(w<Px(29,dpi))return Rectangle.Empty;
        int x=Math.Min(last.Left+stride,strip.Right-w);
        x=Math.Max(last.Right,x);
        return new Rectangle(x,last.Top,Math.Min(w,strip.Right-x),last.Height);
    }
    public static string Key(string s){
        if(string.IsNullOrEmpty(s))return "";
        return string.Concat(s.Where(c=>!char.IsWhiteSpace(c)&&c!='\u200e'&&c!='\u200f'&&c!='\u200b'&&c!='\u00ad'));
    }
    public static void Project(View result,Dictionary<int,Rectangle> relative, Rectangle tree){
        if(result.Active!=0 || tree.IsEmpty)return;
        foreach(var entry in relative){
            var v=Shift(entry.Value,tree.Left,tree.Top);
            var clipped=Rectangle.Intersect(v,result.Items);
            if(clipped.Height>=Math.Max(2,Px(4,result.Dpi)) && clipped.Width>0)result.Rows.Add(entry.Key,clipped);
        }
    }
}
internal static class Desktop {
    public static readonly IntPtr Zero=IntPtr.Zero;
    [StructLayout(LayoutKind.Sequential)] struct Rect {public int L,T,R,B;}
    [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr handle,out Rect rect);
    [DllImport("user32.dll")] internal static extern bool IsWindow(IntPtr handle);
    [DllImport("user32.dll")] internal static extern bool IsWindowVisible(IntPtr handle);
    [DllImport("user32.dll")] internal static extern bool IsIconic(IntPtr handle);
    [DllImport("user32.dll")] internal static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] internal static extern uint GetWindowThreadProcessId(IntPtr handle,out int pid);
    [DllImport("user32.dll")] internal static extern bool IsWindowEnabled(IntPtr handle);
    [DllImport("user32.dll")] static extern int GetDpiForWindow(IntPtr handle);
    [DllImport("user32.dll")] static extern bool SetProcessDpiAwarenessContext(IntPtr context);
    [DllImport("user32.dll")] static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr handle,StringBuilder text,int max);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetWindowText(IntPtr handle,StringBuilder text,int max);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr root,Visit callback,IntPtr data);
    [DllImport("user32.dll")] static extern bool IsChild(IntPtr root,IntPtr child);
    [DllImport("user32.dll")] static extern IntPtr GetDC(IntPtr w);
    [DllImport("user32.dll")] static extern int ReleaseDC(IntPtr w,IntPtr dc);
    [DllImport("gdi32.dll")] static extern uint GetPixel(IntPtr dc,int x,int y);
    delegate bool Visit(IntPtr h,IntPtr data);
    internal static int Pid(IntPtr hwnd){int id;GetWindowThreadProcessId(hwnd,out id);return id;}
    internal static string Class(IntPtr h){var b=new StringBuilder(128);GetClassName(h,b,128);return b.ToString();}
    internal static void Awareness(bool process){
        try{if(process)SetProcessDpiAwarenessContext((IntPtr)(-4));SetThreadDpiAwarenessContext((IntPtr)(-4));}
        catch(EntryPointNotFoundException){}
    }
    internal static int Dpi(IntPtr h){
        try{int v=GetDpiForWindow(h);if(v>=72&&v<=768)return v;}
        catch(EntryPointNotFoundException){}
        using(var g=Graphics.FromHwnd(h))return Math.Max(96,(int)g.DpiX);
    }
    internal static Rectangle Bounds(IntPtr h){
        Rect r;return h!=Zero && GetWindowRect(h,out r)?Rectangle.FromLTRB(r.L,r.T,r.R,r.B):Rectangle.Empty;
    }
    internal static bool IsWord(IntPtr h){
        if(h==Zero || !IsWindowVisible(h)||IsIconic(h)||!IsWindowEnabled(h)||Class(h)!="OpusApp")return false;
        try{using(var p=Process.GetProcessById(Pid(h)))return p.ProcessName.Equals("WINWORD",StringComparison.OrdinalIgnoreCase);}
        catch{return false;}
    }
    internal static bool Belongs(IntPtr h, IntPtr outer){return h!=Zero && IsWindowVisible(h) && IsChild(outer,h);}
    internal static IntPtr WorkPane(IntPtr word){
        IntPtr found=Zero;
        EnumChildWindows(word,(h,d)=>{
            if(!IsWindowVisible(h)||Class(h)!="MsoCommandBar")return true;
            var buf=new StringBuilder(128);GetWindowText(h,buf,128);
            var name=buf.ToString().Trim();
            if(name!="导航"&&name!="導覽"&&name!="導航"&&!string.Equals(name,"Navigation",StringComparison.OrdinalIgnoreCase))return true;
            EnumChildWindows(h,(child,p)=>{
                if(!IsWindowVisible(child)||Class(child)!="NetUIHWND")return true;
                found=child;return false;
            },Zero);
            return found==Zero;
        },Zero);
        return found;
    }
    internal static bool Dark(IntPtr pane) {
        // Only sample the solid margin inside Word's own navigation pane.
        var dc=GetDC(pane);if(dc==Zero)return false;
        try{uint p=GetPixel(dc,3,3);return p!=uint.MaxValue && (p&255)+((p>>8)&255)+((p>>16)&255)<360;}
        finally{ReleaseDC(pane,dc);}
    }
}
