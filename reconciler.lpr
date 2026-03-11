program reconciler;

{$mode objfpc}{$H+}

uses
  SysUtils, Math, DateUtils, fpspreadsheet, xlsxooxml, fpsTypes;

type
  TDataRow = record
    Cells: array of string;
    Amt: Double;
    Date: TDateTime;
  end;
  TDataArray = array of TDataRow;

var
  MyWB: TsWorkbook;
  InSheet, OutSheet: TsWorksheet;
  FilePath, ColIn: string;
  DS1, DS2: TDataArray;
  ColAmt1, ColDate1, ColAmt2, ColDate2, GapCol, c, p1, p2, outR: Integer;

// Converts Excel column letters (A, B, C...) to 0-based index
function ColToIdx(ColName: string): Integer;
var i: Integer;
begin
  Result := 0;
  ColName := UpperCase(ColName);
  for i := 1 to Length(ColName) do
    Result := Result * 26 + (Ord(ColName[i]) - Ord('A') + 1);
  Dec(Result); // Convert to 0-based
end;

function LoadStructure(StartCol, EndCol, AmtCol, DateCol: Integer): TDataArray;
var i, actualRows, rowIdx: Integer;
    TempAmt: Double;
begin
  actualRows := InSheet.GetLastRowIndex;
  SetLength(Result, actualRows);
  for i := 1 to actualRows do begin
    rowIdx := i - 1;
    SetLength(Result[rowIdx].Cells, EndCol - StartCol + 1);
    for c := StartCol to EndCol do
      Result[rowIdx].Cells[c - StartCol] := InSheet.ReadAsText(i, c);

    // Safety check: Read number and handle potential NaN/Empty
    TempAmt := InSheet.ReadAsNumber(i, AmtCol);
    if IsNaN(TempAmt) then Result[rowIdx].Amt := 0
    else Result[rowIdx].Amt := SimpleRoundTo(TempAmt, -2);

    InSheet.ReadAsDateTime(i, DateCol, Result[rowIdx].Date);
  end;
end;

begin
  Write('Enter File Path: '); Readln(FilePath);
  FilePath := StringReplace(FilePath, '"', '', [rfReplaceAll]);
  if not FileExists(FilePath) then Exit;

  MyWB := TsWorkbook.Create;
  try
    MyWB.ReadFromFile(FilePath, sfOOXML);
    InSheet := MyWB.GetFirstWorksheet;

    GapCol := 0;
    while InSheet.ReadAsText(0, GapCol) <> '' do inc(GapCol);

    Writeln('Table 1 ends at col ', GapCol-1, '. Table 2 starts at ', GapCol+1);

    Write('Table 1 Amt Col (e.g. C): '); Readln(ColIn); ColAmt1 := ColToIdx(ColIn);
    Write('Table 1 Date Col (e.g. B): '); Readln(ColIn); ColDate1 := ColToIdx(ColIn);
    Write('Table 2 Amt Col (e.g. G): '); Readln(ColIn); ColAmt2 := ColToIdx(ColIn);
    Write('Table 2 Date Col (e.g. F): '); Readln(ColIn); ColDate2 := ColToIdx(ColIn);

    DS1 := LoadStructure(0, GapCol - 1, ColAmt1, ColDate1);
    DS2 := LoadStructure(GapCol + 1, InSheet.GetLastColIndex, ColAmt2, ColDate2);

    OutSheet := MyWB.AddWorksheet('Reconciled');
    p1 := 0; p2 := 0; outR := 0; // Starting at 0 to include a header or data

    while (p1 <= High(DS1)) or (p2 <= High(DS2)) do begin
      if (p1 <= High(DS1)) and (p2 <= High(DS2)) and (Abs(DS1[p1].Amt - DS2[p2].Amt) <= 0.98) then begin
         if Abs(DaysBetween(DS1[p1].Date, DS2[p2].Date)) <= 2 then begin
           for c := 0 to High(DS1[p1].Cells) do OutSheet.WriteText(outR, c, DS1[p1].Cells[c]);
           for c := 0 to High(DS2[p2].Cells) do OutSheet.WriteText(outR, GapCol + 1 + c, DS2[p2].Cells[c]);
           inc(p1); inc(p2);
         end
         else if DS1[p1].Date < DS2[p2].Date then begin
           for c := 0 to High(DS1[p1].Cells) do OutSheet.WriteText(outR, c, DS1[p1].Cells[c]);
           inc(p1);
         end else begin
           for c := 0 to High(DS2[p2].Cells) do OutSheet.WriteText(outR, GapCol + 1 + c, DS2[p2].Cells[c]);
           inc(p2);
         end;
      end
      else if (p1 <= High(DS1)) and ((p2 > High(DS2)) or (DS1[p1].Amt > DS2[p2].Amt)) then begin
        for c := 0 to High(DS1[p1].Cells) do OutSheet.WriteText(outR, c, DS1[p1].Cells[c]);
        inc(p1);
      end
      else begin
        for c := 0 to High(DS2[p2].Cells) do OutSheet.WriteText(outR, GapCol + 1 + c, DS2[p2].Cells[c]);
        inc(p2);
      end;
      inc(outR);
    end;

    MyWB.WriteToFile(ChangeFileExt(FilePath, '_RECON.xlsx'), sfOOXML, True);
    Writeln('Success: _RECON.xlsx created.');
  finally
    MyWB.Free;
  end;
  Readln;
end.
