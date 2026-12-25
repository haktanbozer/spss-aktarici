{ Dosyayı uzantısına değil içeriğine bakarak doğru okuyucuya verir. }
unit ssload;

{$mode objfpc}{$H+}{$codepage utf8}

interface

uses Classes, sssheet;

function LoadSheet(const FileName, Wanted: string; Names: TStrings): TSheet;
function ReadAll(const FileName: string): RawByteString;

implementation

uses SysUtils, sstext, ssreadcsv, ssreadxlsx, ssreadxls;

function ReadAll(const FileName: string): RawByteString;
var
  F: TFileStream;
begin
  try
    F := TFileStream.Create(FileName, fmOpenRead or fmShareDenyNone);
  except
    on EFOpenError do
      raise EUserError.Create('Dosya açılamadı: ' + FileName);
  end;
  try
    if F.Size > 512 * 1024 * 1024 then
      raise EUserError.Create('Dosya bu program için fazla büyük.');
    Result := '';
    SetLength(Result, F.Size);
    if Result <> '' then
      F.ReadBuffer(Result[1], Length(Result));
  finally
    F.Free;
  end;
end;

function LoadSheet(const FileName, Wanted: string; Names: TStrings): TSheet;
var
  Raw: RawByteString;
  Start: string;
begin
  Raw := ReadAll(FileName);
  if Raw = '' then
    raise EUserError.Create('Dosya boş.');
  if Copy(Raw, 1, 2) = 'PK' then
  begin
    Raw := '';
    try
      Result := ReadXlsx(FileName, Wanted, Names);
    except
      on EUserError do
        raise;
      on E: Exception do
        raise EUserError.Create('Excel dosyası okunamadı, bozuk olabilir (' + E.ClassName + ').');
    end;
  end
  else if StartsWithBytes(Raw, [$D0, $CF, $11, $E0]) then
    Result := ReadXls(Raw, Wanted, Names)
  else
  begin
    Start := LowerCase(TrimLeft(Copy(Raw, 1, 200)));
    if (Pos('<html', Start) > 0) or (Pos('<table', Start) > 0) or (Pos('<?xml', Start) > 0) then
      raise EUserError.Create('Bu dosyanın adı Excel gibi görünse de içi web sayfası/XML. '
        + 'Excel''de açıp .xlsx olarak kaydet.');
    Result := ReadCsv(Raw);
    Names.Add(Result.SheetName);
  end;
end;

end.
