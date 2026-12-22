(*
 * Copyright (c) 2026 Ian Branch (github.com/ijbranch)
 *
 * This Source Code Form is subject to the terms of the Mozilla Public
 * License, v. 2.0. If a copy of the MPL was not distributed with this
 * file, You can obtain one at https://mozilla.org/MPL/2.0/.
 *)
/// <summary>
///  The IDE menu items the plugin hides: shown again later, but never touched
///  once the IDE has freed them.
/// </summary>
unit Test.HiddenMenuItems;

interface

uses
  DUnitX.TestFramework, Vcl.Menus, Expert.HiddenMenuItems;

type
  [TestFixture]
  THiddenMenuItemsTests = class
  private
    FMenu: TPopupMenu;   // stands for the IDE's menu; owns the items
    FHidden: THiddenMenuItems;
    function AddItem(AVisible: Boolean = True): TMenuItem;
  public
    [Setup] procedure Setup;
    [TearDown] procedure TearDown;
    [Test] procedure Restore_ShowsWhatWasHidden;
    [Test] procedure FreedItem_IsForgotten;
    [Test] procedure FreedItem_OthersAreStillShown;
    [Test] procedure ItemHiddenByTheIde_StaysHidden;
    [Test] procedure HiddenTwice_IsRememberedOnce;
  end;

implementation

procedure THiddenMenuItemsTests.Setup;
begin
  FMenu := TPopupMenu.Create(nil);
  FHidden := THiddenMenuItems.Create(nil);
end;

procedure THiddenMenuItemsTests.TearDown;
begin
  FHidden.Free;
  FMenu.Free;
end;

function THiddenMenuItemsTests.AddItem(AVisible: Boolean): TMenuItem;
begin
  Result := TMenuItem.Create(FMenu);
  Result.Visible := AVisible;
  FMenu.Items.Add(Result);
end;

procedure THiddenMenuItemsTests.Restore_ShowsWhatWasHidden;
var
  Item: TMenuItem;
begin
  Item := AddItem;
  FHidden.Hide(Item);
  Assert.IsFalse(Item.Visible, 'hidden');
  FHidden.Restore;
  Assert.IsTrue(Item.Visible, 'shown again');
  Assert.AreEqual(0, FHidden.Count);
end;

procedure THiddenMenuItemsTests.FreedItem_IsForgotten;
var
  Item: TMenuItem;
begin
  Item := AddItem;
  FHidden.Hide(Item);
  Item.Free;
  Assert.AreEqual(0, FHidden.Count);
end;

procedure THiddenMenuItemsTests.FreedItem_OthersAreStillShown;
var
  First, Second, Third: TMenuItem;
begin
  First := AddItem;
  Second := AddItem;
  Third := AddItem;
  FHidden.Hide(First);
  FHidden.Hide(Second);
  FHidden.Hide(Third);
  Second.Free;
  Assert.AreEqual(2, FHidden.Count);
  FHidden.Restore;
  Assert.IsTrue(First.Visible, 'first');
  Assert.IsTrue(Third.Visible, 'third');
end;

procedure THiddenMenuItemsTests.ItemHiddenByTheIde_StaysHidden;
var
  Item: TMenuItem;
begin
  Item := AddItem(False);
  FHidden.Hide(Item);
  FHidden.Restore;
  Assert.IsFalse(Item.Visible);
end;

procedure THiddenMenuItemsTests.HiddenTwice_IsRememberedOnce;
var
  Item: TMenuItem;
begin
  Item := AddItem;
  FHidden.Hide(Item);
  Item.Visible := True;   // the IDE shows it again
  FHidden.Hide(Item);
  Assert.IsFalse(Item.Visible, 'hidden again');
  Assert.AreEqual(1, FHidden.Count);
end;

initialization
  TDUnitX.RegisterTestFixture(THiddenMenuItemsTests);

end.
