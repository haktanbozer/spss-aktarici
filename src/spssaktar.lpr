{ Komut satırı programı. Windows'ta Excel dosyasını simgesinin üstüne bırakmak yeterli. }
program spssaktar;

{$mode objfpc}{$H+}{$codepage utf8}

{$ifdef windows}
  { DEP (0x100) ve ASLR (0x40); ASLR için exe'de yer değiştirme tablosu gerekir. }
  {$SetPEOptFlags $0140}
{$endif}

uses
  {$ifdef unix}cwstring,{$endif}
  {$ifdef windows}Windows, ShellApi,{$endif}
  SysUtils, Classes, sstext, sssheet, ssload, ssanalyze, sscodebook, sssyntax, ssexport;

var
  Args: TStringList;

{$ifdef windows}
{ ParamStr dosya adını ANSI'ye çevirip Türkçe dışı harfleri bozabilir. }
procedure LoadArgs;
var
  P: PPWideChar;
  I: Integer;
  N: LongInt;
begin
  P := PPWideChar(CommandLineToArgvW(GetCommandLineW, @N));
  for I := 1 to N - 1 do
    Args.Add(UTF8Encode(UnicodeString(P[I])));
end;
{$else}
procedure LoadArgs;
var
  I: Integer;
begin
  for I := 1 to ParamCount do
    Args.Add(ParamStr(I));
end;
{$endif}

procedure Usage;
begin
  WriteLn('Kullanım: spssaktar DOSYA [seçenekler]');
  WriteLn;
  WriteLn('  DOSYA             .xlsx, .xls veya .csv');
  WriteLn('  --spss 20         SPSS 20 için Windows-1254 yazar (verilmezse 21-32: UTF-8)');
  WriteLn('  --sayfa AD        sayfa adı veya sırası (verilmezse ilk sayfa)');
  WriteLn('  --baslik N        başlıkların olduğu satır (verilmezse kendisi bulur)');
  WriteLn('  --kod-kitabi DOSYA  kod kitabını başka bir Excel dosyasından alır');
  WriteLn('  --cikti KLASÖR    çıktı klasörü (verilmezse dosyanın yanı)');
  WriteLn('  --sayi DEĞİŞKEN   "1,234 (2025)" gibi yazılardan sayıyı alır');
  WriteLn('  --yalniz-etiket   syntax''a veri açma komutu (GET DATA) koymaz');
  WriteLn('  --uzerine-yaz     önceki çıktıların üstüne yazar');
end;

procedure Report(A: TAnalysis; Names: TStrings);
const
  LevelNames: array[TLevel] of string = ('NOMINAL', 'ORDINAL', 'SCALE');
var
  I: Integer;
  T: string;
begin
  WriteLn('Sayfa   : ', A.Sheet.SheetName, ' (dosyada ', Names.Count, ' sayfa var)');
  WriteLn('Kayıt   : ', A.CaseCount);
  WriteLn('Değişken: ', A.Count);
  for I := 0 to A.Sheet.Notes.Count - 1 do
    WriteLn(A.Sheet.Notes[I]);
  WriteLn;
  for I := 0 to A.Count - 1 do
  begin
    case A[I].VarType of
      vtString: T := 'metin';
      vtDate: T := 'tarih';
      vtTime: T := 'saat';
    else
      T := 'sayı';
      if A[I].TextCoded then
        T := 'yazıdan koda çevrildi';
    end;
    WriteLn('  ', A[I].Name, '  [', LevelNames[A[I].Level], ', ', T, ']');
  end;
end;

procedure Run(Interactive: Boolean);
var
  BookFile, FileName, Wanted, OutDir, S, DataFile, SyntaxFile: string;
  Header, I: Integer;
  LabelsOnly, Overwrite: Boolean;
  Opt: TSyntaxOptions;
  Names, Warnings, Numeric: TStringList;
  K, Exact, Vague: Integer;
  Sheet: TSheet;
  A: TAnalysis;

  function NextArg: string;
  begin
    Inc(I);
    if I >= Args.Count then
      raise EUserError.Create(Args[I - 1] + ' seçeneğinden sonra değer yazmalısın.');
    Result := Args[I];
  end;

begin
  BookFile := '';
  Numeric := TStringList.Create;
  FileName := '';
  Wanted := '';
  OutDir := '';
  Header := 0; { kendisi bulsun }
  LabelsOnly := False;
  Overwrite := False;
  Opt.Legacy := False;
  Opt.DataFile := '';
  I := 0;
  while I < Args.Count do
  begin
    S := Args[I];
    if S = '--sayfa' then
      Wanted := NextArg
    else if S = '--baslik' then
    begin
      if not TryStrToInt(NextArg, Header) or (Header < 1) then
        raise EUserError.Create('--baslik için 1 veya daha büyük bir satır numarası ver.');
    end
    else if S = '--spss' then
    begin
      S := NextArg;
      if not (StrToIntDef(S, 0) in [20..32]) then
        raise EUserError.Create('--spss için 20 ile 32 arasında bir sürüm ver.');
      Opt.Legacy := S = '20';
    end
    else if S = '--kod-kitabi' then
      BookFile := ExpandFileName(NextArg)
    else if S = '--sayi' then
      Numeric.Add(NextArg)
    else if S = '--cikti' then
      OutDir := NextArg
    else if S = '--yalniz-etiket' then
      LabelsOnly := True
    else if S = '--uzerine-yaz' then
      Overwrite := True
    else if Copy(S, 1, 2) = '--' then
      raise EUserError.Create('Bilinmeyen seçenek: ' + S)
    else if FileName = '' then
      FileName := S
    else
      raise EUserError.Create('Tek seferde bir dosya verebilirsin.');
    Inc(I);
  end;
  if FileName = '' then
    raise EUserError.Create('Dosya adı vermedin.');
  FileName := ExpandFileName(FileName);
  if not FileExists(FileName) then
    raise EUserError.Create('Dosya bulunamadı: ' + FileName);
  if OutDir = '' then
    OutDir := ExtractFileDir(FileName);
  OutDir := ExpandFileName(OutDir);
  if not DirectoryExists(OutDir) then
    raise EUserError.Create('Çıktı klasörü yok: ' + OutDir);
  if Interactive then
  begin
    Write('SPSS sürümün 20 mi? (e/h, bilmiyorsan Enter): ');
    ReadLn(S);
    Opt.Legacy := LowerCase(Trim(S)) = 'e';
    WriteLn;
  end;

  Names := TStringList.Create;
  Warnings := TStringList.Create;
  Sheet := nil;
  A := nil;
  try
    Sheet := LoadSheet(FileName, Wanted, Names);
    A := TAnalysis.Create(Sheet, Header - 1);
    if BookFile <> '' then
      ApplyCodebookFile(A, BookFile)
    else
      ApplyCodebook(A, FileName, Names);
    PickNames(IncludeTrailingPathDelimiter(OutDir) + ChangeFileExt(ExtractFileName(FileName), ''),
      Overwrite, DataFile, SyntaxFile);
    if not LabelsOnly then
      Opt.DataFile := DataFile;
    for K := 0 to Numeric.Count - 1 do
    begin
      I := 0;
      while (I < A.Count) and not SameText(A[I].Name, Numeric[K]) do
        Inc(I);
      if I = A.Count then
        raise EUserError.Create('--sayi: böyle bir değişken yok: ' + Numeric[K]);
      if not A[I].IsText or not A.ExtractNumbers(A[I], Exact, Vague) then
        raise EUserError.Create('--sayi: bu sütun sayıya çevrilemez: ' + Numeric[K]);
      A.DropWarnings(A[I]);
      Warnings.Add(Format('%s: %d hücre sayıya çevrildi, kesin olmayan %d hücre boş kaldı.',
        [A[I].Name, Exact, Vague]));
    end;
    Warnings.AddStrings(A.Warnings);
    for I := 0 to A.Count - 1 do
      if A[I].Personal <> '' then
        Warnings.Add('KVKK: ' + A[I].Name + ' sütununda kişisel veri olabilir: ' + A[I].Personal + '.');
    ExportFiles(A, Opt, FileName, DataFile, SyntaxFile, Warnings);
    Report(A, Names);
    if Warnings.Count > 0 then
    begin
      WriteLn;
      WriteLn('Kontrol et:');
      for I := 0 to Warnings.Count - 1 do
        WriteLn('  - ', Warnings[I]);
    end;
    WriteLn;
    WriteLn('Kodlu veri: ', DataFile);
    WriteLn('Syntax    : ', SyntaxFile);
  finally
    A.Free;
    Sheet.Free;
    Names.Free;
    Numeric.Free;
    Warnings.Free;
  end;
end;

var
  Interactive: Boolean;
begin
  SetMultiByteConversionCodePage(CP_UTF8);
  SetMultiByteRTLFileSystemCodePage(CP_UTF8);
  {$ifdef windows}
  { Ekranda konsolun kendi kodlaması, dosyaya yönlendirilince UTF-8. }
  if GetFileType(GetStdHandle(STD_OUTPUT_HANDLE)) = FILE_TYPE_CHAR then
    SetTextCodePage(Output, GetConsoleOutputCP)
  else
    SetTextCodePage(Output, CP_UTF8);
  {$else}
  SetTextCodePage(Output, CP_UTF8);
  {$endif}
  Args := TStringList.Create;
  LoadArgs;
  if (Args.Count = 0) or (Args[0] = '--yardim') or (Args[0] = '--help') then
  begin
    Usage;
    Interactive := {$ifdef windows}Args.Count = 0{$else}False{$endif};
  end
  else
  begin
    { Simgenin üstüne dosya bırakılınca yalnızca dosya adı gelir. }
    Interactive := {$ifdef windows}(Args.Count = 1){$else}False{$endif};
    try
      Run(Interactive);
    except
      on E: EUserError do
      begin
        WriteLn('HATA: ', E.Message);
        ExitCode := 1;
      end;
      on E: Exception do
      begin
        WriteLn('Beklenmeyen hata: ', E.ClassName, ': ', E.Message);
        ExitCode := 2;
      end;
    end;
  end;
  Args.Free;
  if Interactive then
  begin
    WriteLn;
    Write('Kapatmak için Enter''a bas.');
    ReadLn;
  end;
end.
