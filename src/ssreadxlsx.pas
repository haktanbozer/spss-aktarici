{ .xlsx / .xlsm okuyucu. Excel kurulu olması gerekmez. }
unit ssreadxlsx;

{$mode objfpc}{$H+}{$codepage utf8}

interface

uses Classes, sssheet;

{ SheetIndex 0'dan başlar. Names'e bütün sayfa adları yazılır. }
function ReadXlsx(const FileName: string; const Wanted: string; Names: TStrings): TSheet;
{ Sayfayı adıyla ya da (1'den başlayan) sırasıyla bulur. Wanted boşsa ilk sayfa. }
function FindSheet(const Wanted: string; Names: TStrings): Integer;

implementation

uses SysUtils, Zipper, XmlUtils, XmlReader, XmlTextReader, sstext;

const
  MaxPart = 256 * 1024 * 1024;

type
  { Zip başlığındaki boyut yalan olabilir; asıl sınır açılırken uygulanır. }
  TCappedStream = class(TMemoryStream)
  public
    function Write(const Buffer; Count: LongInt): LongInt; override;
  end;

  TZipReader = class
  private
    FZip: TUnZipper;
    FStream: TMemoryStream;
    procedure DoCreate(Sender: TObject; var AStream: TStream; AItem: TFullZipFileEntry);
    procedure DoDone(Sender: TObject; var AStream: TStream; AItem: TFullZipFileEntry);
  public
    constructor Create(const FileName: string);
    destructor Destroy; override;
    { Parça yoksa nil döner. Sonucu çağıran serbest bırakır. }
    function Part(const Name: string): TMemoryStream;
  end;

  { Adları yerel (öneksiz) adla karşılaştıran ince sarmalayıcı. FPC okuyucusu
    <a/> için de başlangıç ve bitiş olayını ayrı ayrı verir. }
  TXml = class
  private
    FStream: TStream;
    FSettings: TXMLReaderSettings;
    FReader: TXMLTextReader;
  public
    constructor Create(AStream: TStream);
    destructor Destroy; override;
    function Next: Boolean;
    function IsStart(const Name: string): Boolean;
    function IsEnd(const Name: string): Boolean;
    function Attr(const Name: string): string;
    { Açık olan öğenin içindeki metni, öğe kapanana kadar toplar. }
    function InnerText(const Name: string): string;
    { <si> / <is>: <t> parçalarını birleştirir, <rPh> okunuşlarını atlar. }
    function RichText(const Name: string): string;
  end;

function TCappedStream.Write(const Buffer; Count: LongInt): LongInt;
begin
  if Position + Count > MaxPart then
    raise EUserError.Create('Excel dosyası bu program için fazla büyük.');
  Result := inherited Write(Buffer, Count);
end;

constructor TZipReader.Create(const FileName: string);
begin
  FZip := TUnZipper.Create;
  FZip.FileName := FileName;
  FZip.OnCreateStream := @DoCreate;
  FZip.OnDoneStream := @DoDone;
  FZip.Examine;
end;

destructor TZipReader.Destroy;
begin
  FZip.Free;
  inherited Destroy;
end;

procedure TZipReader.DoCreate(Sender: TObject; var AStream: TStream; AItem: TFullZipFileEntry);
begin
  FStream := TCappedStream.Create;
  AStream := FStream;
end;

procedure TZipReader.DoDone(Sender: TObject; var AStream: TStream; AItem: TFullZipFileEntry);
begin
  AStream := nil; { akış bize ait, Zipper silmesin }
end;

function TZipReader.Part(const Name: string): TMemoryStream;
var
  I: Integer;
  List: TStringList;
begin
  Result := nil;
  for I := 0 to FZip.Entries.Count - 1 do
    if SameText(StringReplace(FZip.Entries[I].ArchiveFileName, '\', '/', [rfReplaceAll]), Name) then
    begin
      if FZip.Entries[I].Size > MaxPart then
        raise EUserError.Create('Excel dosyası bu program için fazla büyük.');
      List := TStringList.Create;
      try
        List.Add(FZip.Entries[I].ArchiveFileName);
        FStream := nil;
        FZip.UnZipFiles(List);
        Result := FStream;
        FStream := nil;
        if Result <> nil then
          Result.Position := 0;
      finally
        List.Free;
      end;
      Exit;
    end;
end;

constructor TXml.Create(AStream: TStream);
begin
  FStream := AStream;
  FSettings := TXMLReaderSettings.Create;
  FSettings.PreserveWhitespace := True;
  FSettings.Namespaces := True;
  FSettings.DisallowDoctype := True;
  FReader := TXMLTextReader.Create(AStream, '', FSettings);
end;

destructor TXml.Destroy;
begin
  FReader.Free;
  FSettings.Free;
  FStream.Free;
  inherited Destroy;
end;

function TXml.Next: Boolean;
begin
  Result := FReader.Read;
end;

function TXml.IsStart(const Name: string): Boolean;
begin
  Result := (FReader.NodeType = ntElement) and (UTF8Encode(FReader.LocalName) = Name);
end;

function TXml.IsEnd(const Name: string): Boolean;
begin
  Result := (FReader.NodeType = ntEndElement) and (UTF8Encode(FReader.LocalName) = Name);
end;

function TXml.Attr(const Name: string): string;
begin
  Result := '';
  if FReader.MoveToFirstAttribute then
  begin
    repeat
      if UTF8Encode(FReader.LocalName) = Name then
      begin
        Result := UTF8Encode(FReader.Value);
        Break;
      end;
    until not FReader.MoveToNextAttribute;
    FReader.MoveToElement;
  end;
end;

function TXml.InnerText(const Name: string): string;
begin
  Result := '';
  while Next do
    case FReader.NodeType of
      ntText, ntCDATA, ntWhitespace, ntSignificantWhitespace:
        Result := Result + UTF8Encode(FReader.Value);
      ntEndElement:
        if IsEnd(Name) then
          Exit;
    end;
end;

{ Excel denetim karakterlerini _x000D_ biçiminde yazar. }
function Unescape(const S: string): string;
var
  P, Code: Integer;
begin
  Result := S;
  P := Pos('_x', Result);
  while P > 0 do
  begin
    if (Copy(Result, P + 6, 1) = '_') and TryStrToInt('$' + Copy(Result, P + 2, 4), Code) then
      Result := Copy(Result, 1, P - 1) + string(UTF8Encode(UnicodeString(WideChar(Code))))
        + Copy(Result, P + 7, MaxInt);
    P := Pos('_x', Result, P + 1);
  end;
end;

function TXml.RichText(const Name: string): string;
var
  Phonetic: Boolean;
begin
  Result := '';
  Phonetic := False;
  while Next do
  begin
    if IsStart('rPh') then
      Phonetic := True
    else if IsEnd('rPh') then
      Phonetic := False
    else if IsStart('t') then
    begin
      if Phonetic then
        InnerText('t')
      else
        Result := Result + InnerText('t');
    end
    else if IsEnd(Name) then
      Break;
  end;
  Result := Unescape(Result);
end;

function FindSheet(const Wanted: string; Names: TStrings): Integer;
var
  I: Integer;
begin
  if Names.Count = 0 then
    raise EUserError.Create('Dosyada okunabilir sayfa yok.');
  if Wanted = '' then
    Exit(0);
  for I := 0 to Names.Count - 1 do
    if FoldKey(Names[I]) = FoldKey(Wanted) then
      Exit(I);
  if TryStrToInt(Wanted, I) and (I >= 1) and (I <= Names.Count) then
    Exit(I - 1);
  raise EUserError.CreateFmt('"%s" adında bir sayfa yok. Sayfalar: %s',
    [Wanted, StringReplace(Trim(Names.Text), LineEnding, ', ', [rfReplaceAll])]);
end;

function ColFromRef(const Ref: string; out Row, Col: Integer): Boolean;
var
  I: Integer;
begin
  Col := 0;
  I := 1;
  while (I <= Length(Ref)) and (I <= 3) and (Ref[I] in ['A'..'Z']) do
  begin
    Col := Col * 26 + Ord(Ref[I]) - 64;
    Inc(I);
  end;
  Dec(Col);
  Result := TryStrToInt(Copy(Ref, I, MaxInt), Row) and (Col >= 0);
  Dec(Row);
end;

function IsTrue(const S: string): Boolean;
begin
  Result := (S = '1') or (S = 'true');
end;

function ReadXlsx(const FileName: string; const Wanted: string; Names: TStrings): TSheet;
var
  Zip: TZipReader;
  Ids, Rels, Shared: TStringList;
  DateStyle: array of Boolean;
  Shift1904: Double;

  function OpenPart(const Name: string; Required: Boolean): TXml;
  var
    S: TMemoryStream;
  begin
    S := Zip.Part(Name);
    if S = nil then
    begin
      if Required then
        raise EUserError.Create('Bu dosya geçerli bir .xlsx dosyası değil.');
      Exit(nil);
    end;
    Result := TXml.Create(S);
  end;

  procedure ReadWorkbook;
  var
    X: TXml;
  begin
    X := OpenPart('xl/workbook.xml', True);
    try
      while X.Next do
        if X.IsStart('sheet') then
        begin
          Names.Add(X.Attr('name'));
          Ids.Add(X.Attr('id'));
        end
        else if X.IsStart('workbookPr') and IsTrue(X.Attr('date1904')) then
          Shift1904 := 1462;
    finally
      X.Free;
    end;
    X := OpenPart('xl/_rels/workbook.xml.rels', True);
    try
      while X.Next do
        if X.IsStart('Relationship') then
          Rels.Values[X.Attr('Id')] := X.Attr('Target');
    finally
      X.Free;
    end;
  end;

  procedure ReadStyles;
  var
    X: TXml;
    Formats: TStringList;
    InXfs: Boolean;
    Id: Integer;
  begin
    X := OpenPart('xl/styles.xml', False);
    if X = nil then
      Exit;
    Formats := TStringList.Create;
    try
      InXfs := False;
      while X.Next do
        if X.IsStart('numFmt') then
          Formats.Values[X.Attr('numFmtId')] := X.Attr('formatCode')
        else if X.IsStart('cellXfs') then
          InXfs := True
        else if X.IsEnd('cellXfs') then
          InXfs := False
        else if InXfs and X.IsStart('xf') then
        begin
          Id := StrToIntDef(X.Attr('numFmtId'), 0);
          SetLength(DateStyle, Length(DateStyle) + 1);
          DateStyle[High(DateStyle)] := IsDateFormat(Id, Formats.Values[IntToStr(Id)]);
        end;
    finally
      Formats.Free;
      X.Free;
    end;
  end;

  procedure ReadShared;
  var
    X: TXml;
  begin
    X := OpenPart('xl/sharedStrings.xml', False);
    if X = nil then
      Exit;
    try
      while X.Next do
        if X.IsStart('si') then
          Shared.Add(X.RichText('si'));
    finally
      X.Free;
    end;
  end;

  procedure AddCell(Row, Col: Integer; const T, Value: string; Style: Integer);
  var
    Num: Double;
    Idx, E: Integer;
  begin
    if T = 's' then
    begin
      if TryStrToInt(Value, Idx) and (Idx >= 0) and (Idx < Shared.Count) then
        Result.Put(Row, Col, ckText, 0, Shared[Idx]);
    end
    else if (T = 'str') or (T = 'inlineStr') then
      Result.Put(Row, Col, ckText, 0, Unescape(Value))
    else if T = 'e' then
      Result.Put(Row, Col, ckError, 0, '')
    else if T = 'd' then
      Result.Put(Row, Col, ckText, 0, Copy(Value, 1, 10))
    else if Value <> '' then
    begin
      Val(Value, Num, E);
      if E <> 0 then
        Exit;
      if T = 'b' then
        Result.Put(Row, Col, ckBool, Num, '')
      else if (Style >= 0) and (Style < Length(DateStyle)) and DateStyle[Style] then
        Result.Put(Row, Col, ckDate, Num + Shift1904, '')
      else
        Result.Put(Row, Col, ckNumber, Num, '');
    end;
  end;

  procedure ReadCells(X: TXml);
  var
    Row, Col, R, C, Style: Integer;
    T, Value: string;
    HasFormula: Boolean;
    Uncomputed: Integer;
  begin
    Uncomputed := 0;
    Row := -1;
    Col := -1;
    while X.Next do
      if X.IsStart('row') then
      begin
        Row := StrToIntDef(X.Attr('r'), Row + 2) - 1;
        Col := -1;
      end
      else if X.IsStart('c') then
      begin
        if ColFromRef(X.Attr('r'), R, C) then
        begin
          Row := R;
          Col := C;
        end
        else
          Inc(Col);
        T := X.Attr('t');
        Style := StrToIntDef(X.Attr('s'), 0);
        Value := '';
        HasFormula := False;
        while X.Next do
          if X.IsStart('f') then
            HasFormula := True
          else if X.IsStart('v') then
            Value := X.InnerText('v')
          else if X.IsStart('is') then
            Value := X.RichText('is')
          else if X.IsEnd('c') then
            Break;
        if HasFormula and (Value = '') and (T <> 'str') then
          Inc(Uncomputed);
        AddCell(Row, Col, T, Value, Style);
      end;
    if Uncomputed > 0 then
      Result.Notes.Add(Format('DİKKAT: %d hücrede sonucu kaydedilmemiş formül var, boş sayıldı. '
        + 'Dosyayı Excel''de açıp kaydet, sonra yeniden dene.', [Uncomputed]));
  end;

var
  Idx: Integer;
  Target: string;
  X: TXml;
begin
  Result := nil;
  Shift1904 := 0;
  DateStyle := nil;
  Zip := nil;
  Ids := TStringList.Create;
  Rels := TStringList.Create;
  Shared := TStringList.Create;
  try
    Zip := TZipReader.Create(FileName);
    ReadWorkbook;
    Idx := FindSheet(Wanted, Names);
    Target := Rels.Values[Ids[Idx]];
    if Copy(Target, 1, 1) = '/' then
      Delete(Target, 1, 1)
    else
      Target := 'xl/' + Target;
    ReadStyles;
    ReadShared;
    X := OpenPart(Target, True);
    try
      Result := TSheet.Create;
      Result.SheetName := Names[Idx];
      try
        ReadCells(X);
      except
        FreeAndNil(Result);
        raise;
      end;
    finally
      X.Free;
    end;
  finally
    Zip.Free;
    Ids.Free;
    Rels.Free;
    Shared.Free;
  end;
end;

end.
