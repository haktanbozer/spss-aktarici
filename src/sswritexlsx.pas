{ SPSS'in açacağı kodlanmış Excel dosyasını yazar: ilk satır değişken adları. }
unit sswritexlsx;

{$mode objfpc}{$H+}{$codepage utf8}

interface

uses ssanalyze;

procedure WriteCodedXlsx(A: TAnalysis; const FileName: string);

implementation

uses SysUtils, Classes, Contnrs, Zipper, sssheet;

const
  Head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'#10;
  Main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  Rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  PkgRel = 'http://schemas.openxmlformats.org/package/2006/relationships';
  Ct = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';

function Esc(const S: string): string;
var
  I: Integer;
begin
  Result := StringReplace(S, '&', '&amp;', [rfReplaceAll]);
  Result := StringReplace(Result, '<', '&lt;', [rfReplaceAll]);
  Result := StringReplace(Result, '>', '&gt;', [rfReplaceAll]);
  for I := 1 to Length(Result) do
    if Result[I] < ' ' then
      Result[I] := ' ';
end;

function ColName(C: Integer): string;
begin
  Result := '';
  Inc(C);
  while C > 0 do
  begin
    Result := Chr(65 + (C - 1) mod 26) + Result;
    C := (C - 1) div 26;
  end;
end;

procedure WriteCodedXlsx(A: TAnalysis; const FileName: string);
var
  Zip: TZipper;
  Streams: TObjectList;
  Vars: TFPList;
  Shared: TStringList;
  Body: TMemoryStream;
  Row, I, R: Integer;
  Style: array of Integer;
  C: TCell;

  procedure Put(S: TStream; const T: string);
  begin
    if T <> '' then
      S.WriteBuffer(T[1], Length(T));
  end;

  procedure AddPart(const Name, Text: string);
  var
    M: TMemoryStream;
  begin
    M := TMemoryStream.Create;
    Streams.Add(M);
    Put(M, Text);
    M.Position := 0;
    Zip.Entries.AddFileEntry(M, Name);
  end;

  procedure PutText(Row, Col: Integer; const T: string);
  var
    Idx: Integer;
  begin
    Shared.Find(T, Idx); { CollectShared hepsini eklemişti }
    Put(Body, '<c r="' + ColName(Col) + IntToStr(Row) + '" t="s"><v>'
      + IntToStr(Idx) + '</v></c>');
  end;

  { SPSS ortak metin tablosu bekler; her farklı metne bir sıra numarası verilir. }
  procedure CollectShared;
  var
    K, J: Integer;
    Cell: TCell;
  begin
    for J := 0 to Vars.Count - 1 do
    begin
      Shared.Add(TVariable(Vars[J]).Name);
      if TVariable(Vars[J]).OutType = vtString then
        for K := A.HeaderRow + 1 to A.Sheet.RowCount - 1 do
        begin
          Cell := A.Value(TVariable(Vars[J]), K);
          if Cell.Kind = ckText then
            Shared.Add(Cell.Text);
        end;
    end;
  end;

  function SharedXml: string;
  var
    B: TStringStream;
    K: Integer;
  begin
    B := TStringStream.Create('');
    try
      Put(B, Head + '<sst xmlns="' + Main + '" uniqueCount="' + IntToStr(Shared.Count) + '">');
      for K := 0 to Shared.Count - 1 do
        Put(B, '<si><t xml:space="preserve">' + Esc(Shared[K]) + '</t></si>');
      Put(B, '</sst>');
      Result := B.DataString;
    finally
      B.Free;
    end;
  end;

begin
  Vars := TFPList.Create;
  for I := 0 to A.Count - 1 do
    if A[I].Included then
      Vars.Add(A[I]);
  Zip := TZipper.Create;
  Streams := TObjectList.Create(True);
  Shared := TStringList.Create;
  Body := TMemoryStream.Create;
  try
    Shared.CaseSensitive := True;
    Shared.UseLocale := False;
    Shared.Sorted := True;
    Shared.Duplicates := dupIgnore;
    Streams.Add(Body);
    CollectShared;

    { 0 genel, 1 tarih, 2 tarih+saat, 3 saat }
    SetLength(Style, Vars.Count);
    for I := 0 to Vars.Count - 1 do
      case TVariable(Vars[I]).OutType of
        vtTime: Style[I] := 3;
        vtDate:
          begin
            Style[I] := 1;
            for R := A.HeaderRow + 1 to A.Sheet.RowCount - 1 do
              if Frac(A.Value(TVariable(Vars[I]), R).Num) <> 0 then
                Style[I] := 2;
          end;
      end;

    Put(Body, Head + '<worksheet xmlns="' + Main + '"><sheetData><row r="1">');
    for I := 0 to Vars.Count - 1 do
      PutText(1, I, TVariable(Vars[I]).Name);
    Put(Body, '</row>');
    Row := 1;
    for R := A.HeaderRow + 1 to A.Sheet.RowCount - 1 do
    begin
      if A.Sheet.RowIsEmpty(R) then
        Continue;
      Inc(Row);
      Put(Body, '<row r="' + IntToStr(Row) + '">');
      for I := 0 to Vars.Count - 1 do
      begin
        C := A.Value(TVariable(Vars[I]), R);
        case C.Kind of
          ckEmpty: ;
          ckText: PutText(Row, I, C.Text);
        else
          Put(Body, '<c r="' + ColName(I) + IntToStr(Row) + '" s="' + IntToStr(Style[I])
            + '"><v>' + NumToStr(C.Num) + '</v></c>');
        end;
      end;
      Put(Body, '</row>');
    end;
    Put(Body, '</sheetData></worksheet>');
    Body.Position := 0;

    AddPart('[Content_Types].xml', Head
      + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/xl/workbook.xml" ContentType="' + Ct + 'sheet.main+xml"/>'
      + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="' + Ct + 'worksheet+xml"/>'
      + '<Override PartName="/xl/styles.xml" ContentType="' + Ct + 'styles+xml"/>'
      + '<Override PartName="/xl/sharedStrings.xml" ContentType="' + Ct + 'sharedStrings+xml"/>'
      + '</Types>');
    AddPart('_rels/.rels', Head + '<Relationships xmlns="' + PkgRel + '">'
      + '<Relationship Id="rId1" Type="' + Rel + '/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    AddPart('xl/workbook.xml', Head + '<workbook xmlns="' + Main + '" xmlns:r="' + Rel + '">'
      + '<sheets><sheet name="Veri" sheetId="1" r:id="rId1"/></sheets></workbook>');
    AddPart('xl/_rels/workbook.xml.rels', Head + '<Relationships xmlns="' + PkgRel + '">'
      + '<Relationship Id="rId1" Type="' + Rel + '/worksheet" Target="worksheets/sheet1.xml"/>'
      + '<Relationship Id="rId2" Type="' + Rel + '/styles" Target="styles.xml"/>'
      + '<Relationship Id="rId3" Type="' + Rel + '/sharedStrings" Target="sharedStrings.xml"/>'
      + '</Relationships>');
    AddPart('xl/styles.xml', Head + '<styleSheet xmlns="' + Main + '">'
      + '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
      + '<fills count="2"><fill><patternFill patternType="none"/></fill>'
      + '<fill><patternFill patternType="gray125"/></fill></fills>'
      + '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
      + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
      + '<cellXfs count="4">'
      + '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
      + '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
      + '<xf numFmtId="22" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
      + '<xf numFmtId="21" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
      + '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>');
    AddPart('xl/sharedStrings.xml', SharedXml);
    Zip.Entries.AddFileEntry(Body, 'xl/worksheets/sheet1.xml');
    Zip.FileName := FileName;
    Zip.ZipAllFiles;
  finally
    Zip.Free;
    Streams.Free;
    Shared.Free;
    Vars.Free;
  end;
end;

end.
