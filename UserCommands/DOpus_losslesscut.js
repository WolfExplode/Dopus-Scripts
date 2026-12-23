// LosslessCut launcher for Directory Opus (JScript):
// - No file selected -> start LosslessCut with no arguments
// - One or more files -> open the first in LosslessCut (see DOpus.Output if multiple)
//
// Uses tab.selected_files and Item.realpath (not Tab.selected / raw path strings)
// to avoid 0x8000ffff COM issues in JScript.

var LOSSLESSCUT_REPO = "C:\\Users\\WXP\\Documents\\GitHub\\lossless-cut";

function OnClick(clickData) {
    var tab = clickData.func.sourcetab;
    if (!tab) {
        DOpus.dlg.message("No source folder tab.", "LosslessCut");
        return;
    }

    var shell = new ActiveXObject("WScript.Shell");
    var fso = new ActiveXObject("Scripting.FileSystemObject");
    var repo = shell.ExpandEnvironmentStrings(LOSSLESSCUT_REPO);
    var exe = fso.BuildPath(repo, "node_modules\\electron\\dist\\electron.exe");
    var entry = fso.BuildPath(repo, "out\\main\\index.js");

    if (!fso.FileExists(exe) || !fso.FileExists(entry)) {
        DOpus.dlg.message("LosslessCut build or Electron runtime missing in:\n" + repo, "LosslessCut");
        return;
    }

    // The checkout resolves its bundled FFmpeg relative to its working directory.
    shell.CurrentDirectory = repo;
    var launch = '"' + exe + '" "."';

    if (tab.selstats.selfiles === 0) {
        DOpus.Output("LosslessCut: " + launch);
        shell.Run(launch, 1, false);
        return;
    }

    var paths = [];
    var en = new Enumerator(tab.selected_files);
    for (; !en.atEnd(); en.moveNext()) {
        var pathObj = en.item().realpath;
        pathObj.Resolve();
        paths.push(pathObj + "");
    }

    if (paths.length === 0) {
        DOpus.Output("LosslessCut (no paths after enumerate): " + launch);
        shell.Run(launch, 1, false);
        return;
    }

    var targetPath = paths[0];
    if (paths.length > 1) {
        DOpus.Output("LosslessCut: " + paths.length + " files selected; opening first only: " + targetPath);
    }

    var exec = launch + ' "' + targetPath + '"';
    DOpus.Output("LosslessCut: " + exec);
    shell.Run(exec, 1, false);
}
