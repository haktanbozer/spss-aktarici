{ Kodlu veri + syntax dosyalarını birlikte yazar. }
unit ssexport;

{$mode objfpc}{$H+}{$codepage utf8}

interface

uses Classes, ssanalyze, sssyntax;

{ SourceFile'ın üstüne yazmayı reddeder. Opt.DataFile boş bırakılırsa syntax
  veriyi açmaz ama kodlu veri dosyası yine yazılır. }
procedure ExportFiles(A: TAnalysis; const Opt: TSyntaxOptions;
  const SourceFile, DataFile, SyntaxFile: string; Warnings: TStrings);

{ Var olan dosyaları ezmemek için sonuna (2), (3)... ekler. }
procedure PickNames(const Base: string; Overwrite: Boolean; out DataFile, SyntaxFile: string);

{ KVKK kayıtları için: hangi sütuna ne yapıldığı. Veri değeri içermez. }
procedure WriteReport(A: TAnalysis; const SourceFile, FileName: string);

implementation

uses SysUtils, sssheet, sswritexlsx;

procedure PickNames(const Base: string; Overwrite: Boolean; out DataFile, SyntaxFile: string);
var
  N: Integer;
  Suffix: string;
begin
  N := 1;
  Suffix := '';
  repeat
    DataFile := Base + '_kodlu' + Suffix + '.xlsx';
    SyntaxFile := Base + '_syntax' + Suffix + '.sps';
    Inc(N);
    Suffix := ' (' + IntToStr(N) + ')';
  until Overwrite or not (FileExists(DataFile) or FileExists(SyntaxFile));
end;

procedure WriteReport(A: TAnalysis; const SourceFile, FileName: string);
var
  L: TStringList;
  I: Integer;
  T: string;
begin
  L := TStringList.Create;
  try
    L.TextLineBreakStyle := tlbsCRLF;
    L.Add(#$FEFF'SPSS Aktarıcı - işlem raporu');
    L.Add('Tarih: ' + FormatDateTime('dd"."mm"."yyyy hh":"nn', Now));
    L.Add('Kaynak dosya: ' + ExtractFileName(SourceFile));
    L.Add('Kayıt sayısı: ' + IntToStr(A.CaseCount));
    L.Add('');
    for I := 0 to A.Count - 1 do
    begin
      if not A[I].Included then
        T := 'çıkarıldı'
      else if A[I].Pseudonym then
        T := 'takma kodla değiştirildi'
      else
        T := 'alındı';
      T := A[I].Name + ' ("' + A[I].Caption + '"): ' + T;
      if A[I].Personal <> '' then
        T := T + ' [olası kişisel veri: ' + A[I].Personal + ']';
      L.Add(T);
    end;
    L.Add('');
    L.Add('Kişisel veri işaretleri başlık ve biçime bakan otomatik bir taramadan gelir; eksik olabilir.');
    L.Add('Takma kodlu veri KVKK''ya göre anonim değildir: kaynak dosyayla eşleştirilebilir.');
    try
      L.SaveToFile(FileName);
    except
      on EStreamError do
        raise EUserError.Create('Rapor yazılamadı: ' + FileName);
    end;
  finally
    L.Free;
  end;
end;

{ Hedef Excel'de ya da SPSS'te açıksa silinemez ve olduğu gibi kalır. }
procedure Replace(const Tmp, Target: string);
begin
  if FileExists(Target) and not DeleteFile(Target) then
    raise EFCreateError.Create(Target);
  if not RenameFile(Tmp, Target) then
    raise EFCreateError.Create(Target);
end;

procedure ExportFiles(A: TAnalysis; const Opt: TSyntaxOptions;
  const SourceFile, DataFile, SyntaxFile: string; Warnings: TStrings);
var
  DataTmp, SyntaxTmp: string;
  F: TFileStream;
  S: RawByteString;
begin
  if SameText(DataFile, SourceFile) or SameText(SyntaxFile, SourceFile) then
    raise EUserError.Create('Kaynak dosyanın üstüne yazılmaz; başka bir ad seç.');
  if A.IncludedCount = 0 then
    raise EUserError.Create('Hiç sütun seçilmemiş.');
  S := BuildSyntax(A, Opt, Warnings);
  { Önce geçici adlara yazılır: disk dolarsa eski dosyalar bozulmaz. }
  DataTmp := DataFile + '.tmp';
  SyntaxTmp := SyntaxFile + '.tmp';
  try
    try
      WriteCodedXlsx(A, DataTmp);
      F := TFileStream.Create(SyntaxTmp, fmCreate);
      try
        F.WriteBuffer(S[1], Length(S));
      finally
        F.Free;
      end;
      Replace(DataTmp, DataFile);
      Replace(SyntaxTmp, SyntaxFile);
    finally
      DeleteFile(DataTmp);
      DeleteFile(SyntaxTmp);
    end;
  except
    on E: EStreamError do
      raise EUserError.Create('Dosya yazılamadı. Dosya Excel''de ya da SPSS''te açıksa kapat, '
        + 'klasöre yazma iznin olduğundan emin ol.');
  end;
end;

end.
