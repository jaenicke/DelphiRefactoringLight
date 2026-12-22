/// <summary>
///  Headless DUnitX runner for the IDE-free layer of Delphi Refactoring
///  Light: scanners, parsers, the uses editor, the quick-fix providers,
///  file encoding, URI conversion. No IDE and no DelphiLSP needed.
///
///  The Test.WithScanner / WithRewriter / UnitIndexGenerics /
///  UsesEditorMinimalWrite / AutoImportGenericResolve / InheritedDefectFixes
///  fixtures were written by Ian Branch (issue #10, MPL-2.0);
///  Test.RegressionSuite ports cases from the project's console suite.
///
///  Build and run: run-tests.cmd (or open the .dproj). Exit code 0 = all
///  passed, 1 = failures, 2 = the runner itself failed.
/// </summary>
program DelphiRefactoringLightTests;

{$APPTYPE CONSOLE}
{$STRONGLINKTYPES ON}

uses
  System.SysUtils,
  DUnitX.Loggers.Console,
  DUnitX.Loggers.Xml.NUnit,
  DUnitX.TestFramework,
  Delphi.FileEncoding in '..\Source\Delphi.FileEncoding.pas',
  Lsp.Uri in '..\Source\Lsp.Uri.pas',
  Lsp.Protocol in '..\Source\Lsp.Protocol.pas',
  Lsp.Client in '..\Source\Lsp.Client.pas',
  Expert.IdeThemes in '..\Source\Expert.IdeThemes.pas',
  Expert.PluginSettings in '..\Source\Expert.PluginSettings.pas',
  Expert.WithScanner in '..\Source\Expert.WithScanner.pas',
  Expert.WithRewriter in '..\Source\Expert.WithRewriter.pas',
  Expert.UnitIndex in '..\Source\Expert.UnitIndex.pas',
  Expert.UsesEditor in '..\Source\Expert.UsesEditor.pas',
  Expert.UsesCleanup in '..\Source\Expert.UsesCleanup.pas',
  Expert.AutoImport in '..\Source\Expert.AutoImport.pas',
  Expert.DfmEventCheck in '..\Source\Expert.DfmEventCheck.pas',
  Expert.VcsBlame in '..\Source\Expert.VcsBlame.pas',
  Expert.WorkerLatch in '..\Source\Expert.WorkerLatch.pas',
  Expert.RestartHint in '..\Source\Expert.RestartHint.pas',
  Expert.IntfVisualizer in '..\Source\Expert.IntfVisualizer.pas',
  Rename.WorkspaceEdit in '..\Source\Rename.WorkspaceEdit.pas',
  Test.LspReadiness in 'Test.LspReadiness.pas',
  Test.WithScanner in 'Test.WithScanner.pas',
  Test.WithRewriter in 'Test.WithRewriter.pas',
  Test.WithRewriteText in 'Test.WithRewriteText.pas',
  Test.UnitIndexGenerics in 'Test.UnitIndexGenerics.pas',
  Test.UsesEditorMinimalWrite in 'Test.UsesEditorMinimalWrite.pas',
  Test.AutoImportGenericResolve in 'Test.AutoImportGenericResolve.pas',
  Test.InheritedDefectFixes in 'Test.InheritedDefectFixes.pas',
  Test.MoveToUnitBody in 'Test.MoveToUnitBody.pas',
  Expert.SignatureCheck in '..\Source\Expert.SignatureCheck.pas',
  Expert.InterfaceGuidCheck in '..\Source\Expert.InterfaceGuidCheck.pas',
  Expert.StatementRefactor in '..\Source\Expert.StatementRefactor.pas',
  Expert.UnitUsageProbe in '..\Source\Expert.UnitUsageProbe.pas',
  Expert.SafeDeletePlan in '..\Source\Expert.SafeDeletePlan.pas',
  Expert.PascalScanner in '..\Source\Expert.PascalScanner.pas',
  Expert.IncludeExpansion in '..\Source\Expert.IncludeExpansion.pas',
  Expert.InterfaceLinks in '..\Source\Expert.InterfaceLinks.pas',
  Expert.PropertyConvert in '..\Source\Expert.PropertyConvert.pas',
  Expert.SignatureEdit in '..\Source\Expert.SignatureEdit.pas',
  Expert.MethodEdit in '..\Source\Expert.MethodEdit.pas',
  Expert.DebugConsistency in '..\Source\Expert.DebugConsistency.pas',
  Expert.UnusedUnits in '..\Source\Expert.UnusedUnits.pas',
  // The installer's own rule for where a build may write (forum
  // report 2026-10-15: Delphi installed by another account).
  DIH.Types in '..\dih\DIH.Types.pas',
  DIH.Placeholders in '..\dih\DIH.Placeholders.pas',
  DIH.Builder in '..\dih\DIH.Builder.pas',
  DIH.Logger in '..\dih\DIH.Logger.pas',
  DIH.FileOps in '..\dih\DIH.FileOps.pas',
  Expert.ReferenceKind in '..\Source\Expert.ReferenceKind.pas',
  Expert.SemanticReplace in '..\Source\Expert.SemanticReplace.pas',
  Mcp.Protocol in '..\Source\Mcp.Protocol.pas',
  Mcp.PipeServer in '..\Source\Mcp.PipeServer.pas',
  Test.UserIdeas13 in 'Test.UserIdeas13.pas',
  Test.RepoHygiene in 'Test.RepoHygiene.pas',
  Test.RegressionSuite in 'Test.RegressionSuite.pas',
  Test.AuditReproRemoveWith in 'Test.AuditReproRemoveWith.pas',
  Test.AuditReproSearch in 'Test.AuditReproSearch.pas',
  Test.AuditReproChecks in 'Test.AuditReproChecks.pas',
  Test.AuditReproRefactorings in 'Test.AuditReproRefactorings.pas',
  Test.Issue11 in 'Test.Issue11.pas',
  Test.ChangeSignature in 'Test.ChangeSignature.pas',
  Standalone.EditorHelper in '..\Standalone\Standalone.EditorHelper.pas',
  Test.StandaloneState in 'Test.StandaloneState.pas',
  Expert.SelectionValidator in '..\Source\Expert.SelectionValidator.pas',
  Expert.ExtractMethod in '..\Source\Expert.ExtractMethod.pas',
  Test.ExtractMethod in 'Test.ExtractMethod.pas',
  Expert.ExtractInterface in '..\Source\Expert.ExtractInterface.pas',
  Expert.EventGen in '..\Source\Expert.EventGen.pas',
  Test.UnusedUnits in 'Test.UnusedUnits.pas',
  Test.ExtractInterface in 'Test.ExtractInterface.pas',
  Test.EventGenPlan in 'Test.EventGenPlan.pas',
  Test.ParameterRename in 'Test.ParameterRename.pas',
  Test.ReloadReport in 'Test.ReloadReport.pas',
  Test.IntfVisualizer in 'Test.IntfVisualizer.pas',
  Test.ConstParams in 'Test.ConstParams.pas',
  Expert.HiddenMenuItems in '..\Source\Expert.HiddenMenuItems.pas',
  Test.HiddenMenuItems in 'Test.HiddenMenuItems.pas';

var
  Runner: ITestRunner;
  Results: IRunResults;
  ConsoleLogger: ITestLogger;
  NUnitLogger: ITestLogger;
begin
  try
    TDUnitX.CheckCommandLine;

    Runner := TDUnitX.CreateRunner;
    // Fixtures are registered explicitly in each test unit's initialization.
    // RTTI discovery would find them a second time and run every test twice.
    Runner.UseRTTI := False;
    Runner.FailsOnNoAsserts := True;

    ConsoleLogger := TDUnitXConsoleLogger.Create(True);
    Runner.AddLogger(ConsoleLogger);

    NUnitLogger := TDUnitXXMLNUnitFileLogger.Create(TDUnitX.Options.XMLOutputFile);
    Runner.AddLogger(NUnitLogger);

    Results := Runner.Execute;

    if Results.AllPassed then
      ExitCode := 0
    else
      ExitCode := 1;

    if TDUnitX.Options.ExitBehavior = TDUnitXExitBehavior.Pause then
    begin
      Write('Done - press <Enter> to quit.');
      Readln;
    end;
  except
    on E: Exception do
    begin
      Writeln(E.ClassName, ': ', E.Message);
      ExitCode := 2;
    end;
  end;
end.
