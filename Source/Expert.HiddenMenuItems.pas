(*
 * Copyright (c) 2026 Ian Branch (github.com/ijbranch)
 *
 * This Source Code Form is subject to the terms of the Mozilla Public
 * License, v. 2.0. If a copy of the MPL was not distributed with this
 * file, You can obtain one at https://mozilla.org/MPL/2.0/.
 *)
/// <summary>
///  Remembers the IDE's own menu items the plugin hides, so they can be shown
///  again, and forgets each one the moment the IDE frees it. With a bare
///  pointer, <c>Visible := True</c> would then write into freed memory, and
///  a try..except does not notice that.
/// </summary>
unit Expert.HiddenMenuItems;

interface

uses
  System.Classes, Vcl.Menus;

type
  /// <summary>The menu items hidden by us that are still alive.</summary>
  THiddenMenuItems = class(TComponent)
  private
    FItems: TArray<TMenuItem>;
    function GetCount: Integer;
  protected
    procedure Notification(AComponent: TComponent; Operation: TOperation); override;
  public
    /// <summary>Hides and remembers AItem. An item that is already hidden
    ///  was not hidden by us, so it is left alone.</summary>
    procedure Hide(AItem: TMenuItem);
    /// <summary>Shows every item that is still alive and forgets them all.</summary>
    procedure Restore;
    property Count: Integer read GetCount;
  end;

implementation

function THiddenMenuItems.GetCount: Integer;
begin
  Result := Length(FItems);
end;

procedure THiddenMenuItems.Notification(AComponent: TComponent; Operation: TOperation);
var
  I: Integer;
begin
  inherited;
  if Operation <> opRemove then Exit;
  for I := High(FItems) downto 0 do
    if FItems[I] = AComponent then Delete(FItems, I, 1);
end;

procedure THiddenMenuItems.Hide(AItem: TMenuItem);
var
  It: TMenuItem;
  Known: Boolean;
begin
  if not AItem.Visible then Exit;
  Known := False;   // known already when the IDE showed it again meanwhile
  for It in FItems do if It = AItem then begin Known := True; Break; end;
  if not Known then
  begin
    AItem.FreeNotification(Self);
    FItems := FItems + [AItem];
  end;
  AItem.Visible := False;
end;

procedure THiddenMenuItems.Restore;
var
  It: TMenuItem;
begin
  // One at a time off the list: showing an item runs menu code, which may
  // free another one.
  while Length(FItems) > 0 do
  begin
    It := FItems[High(FItems)];
    SetLength(FItems, High(FItems));
    It.RemoveFreeNotification(Self);
    try It.Visible := True; except end;
  end;
end;

end.
