{ Pencereli program. }
program SpssAktarici;

{$mode objfpc}{$H+}{$codepage utf8}

uses
  {$ifdef unix}cthreads, cwstring,{$endif}
  Interfaces, Forms, LazUTF8, mainform;

{$R *.res}

{$ifdef windows}
  { DEP (0x100) ve ASLR (0x40); ASLR için exe'de yer değiştirme tablosu gerekir. }
  {$SetPEOptFlags $0140}
{$endif}

begin
  Application.Scaled := False; { ölçekleme TMainForm.Create içinde }
  Application.Title := 'SPSS Aktarıcı';
  Application.Initialize;
  Application.CreateForm(TMainForm, Main);
  Main.Show;
  if ParamCount > 0 then
    Main.OpenFile(ParamStrUTF8(1));
  Application.Run;
end.
