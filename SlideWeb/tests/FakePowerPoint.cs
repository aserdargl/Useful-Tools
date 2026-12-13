using System;
using System.IO;
public class FakePowerPoint {
    public FakePowerPoint ActivePresentation {get{return this;}}
    public FakePowerPoint ActiveWindow {get{return this;}}
    public FakePowerPoint View {get{return this;}}
    public FakePowerPoint Slide {get{return this;}}
    public FakePowerPoint Slides {get{return this;}}
    public FakePowerPoint Shapes {get{return this;}}
    public FakePowerPoint PageSetup {get{return this;}}
    public int SlideIndex=2, Count=4, Destination=-1, LockAspectRatio=-1;
    public float Left=20,Top=20,Width,Height,SlideWidth=960,SlideHeight=540;
    public string FileName;
    public FakePowerPoint this[int index] {get{return this;}}
    public int InsertFromFile(string path,int after,int first,int last) {
        if (!File.Exists(path) || first!=1 || last!=1 || after!=SlideIndex) throw new Exception("Insert failed");
        FileName=Path.GetFileNameWithoutExtension(path);
        return 1;
    }
    public void GotoSlide(int index) { Destination=index; }
}
