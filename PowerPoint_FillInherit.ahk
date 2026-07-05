#NoEnv
#SingleInstance Force
SetWorkingDir %A_ScriptDir%

; ============================================================
; PowerPoint 図形 塗りつぶし継承スクリプト (AutoHotkey v1.1)
;
; 使い方:
;   1. 塗りつぶしを変更したい図形(継承先)を選択して F9 を押す
;      -> 「継承元の図形を選択してください」と表示される
;   2. 塗りつぶしパターンをコピーしたい図形(継承元)を選択して F9 を押す
;      -> 継承元の塗りつぶし情報が継承先の図形(1.で選んだ図形)に反映される
;   ※ 待機中に Esc を押すとキャンセルできる
;
; 前提:
;   - PowerPointが起動しており、スライド上で図形を選択できる状態であること
; ============================================================

global targetShape := ""
global waitingForSource := false

F9::
    if (!GetPowerPoint(ppApp)) {
        ShowTip("PowerPointが起動していません。")
        return
    }

    shp := GetSelectedShape(ppApp)
    if (shp = "") {
        ShowTip("図形を1つ選択してください。")
        return
    }

    if (!waitingForSource) {
        ; 1回目: 継承先(塗りつぶしを変更したい図形)を記憶する
        targetShape := shp
        waitingForSource := true
        ShowTip("継承先を記憶しました。`n次に継承元の図形を選択して F9 を押してください。(Escでキャンセル)")
    } else {
        ; 2回目: 選択中の図形(継承元)の塗りつぶしを継承先にコピーする
        try {
            CopyFillPattern(shp, targetShape)
            ShowTip("塗りつぶしを継承しました。")
        } catch e {
            ShowTip("エラーが発生しました: " . e.Message)
        }
        targetShape := ""
        waitingForSource := false
    }
return

Esc::
    if (waitingForSource) {
        targetShape := ""
        waitingForSource := false
        ShowTip("継承をキャンセルしました。")
    }
return

; --------------------------------------------------------------
; 起動中のPowerPointアプリケーションを取得する
; --------------------------------------------------------------
GetPowerPoint(ByRef ppApp) {
    try {
        ppApp := ComObjActive("PowerPoint.Application")
    } catch e {
        return false
    }
    return true
}

; --------------------------------------------------------------
; 現在選択されている図形(先頭の1つ)を取得する
; --------------------------------------------------------------
GetSelectedShape(ppApp) {
    try {
        sel := ppApp.ActiveWindow.Selection
        if (sel.Type != 2)  ; ppSelectionShapes = 2
            return ""
        if (sel.ShapeRange.Count < 1)
            return ""
        return sel.ShapeRange.Item(1)
    } catch e {
        return ""
    }
}

; --------------------------------------------------------------
; srcShape の塗りつぶし情報を dstShape にコピーする
; --------------------------------------------------------------
CopyFillPattern(srcShape, dstShape) {
    srcFill := srcShape.Fill
    dstFill := dstShape.Fill

    dstFill.Visible := srcFill.Visible
    if (srcFill.Visible != -1)  ; msoFalse: 塗りつぶしなしの場合はここで終了
        return

    dstFill.Transparency := srcFill.Transparency

    fillType := srcFill.Type
    ; msoFillSolid=1, msoFillPatterned=2, msoFillGradient=3, msoFillTextured=4, msoFillBackground=5

    if (fillType = 2) {
        ; パターン塗りつぶし
        dstFill.Patterned(srcFill.Pattern)
        dstFill.ForeColor.RGB := srcFill.ForeColor.RGB
        dstFill.BackColor.RGB := srcFill.BackColor.RGB
    } else if (fillType = 1) {
        ; 単色塗りつぶし
        dstFill.Solid()
        dstFill.ForeColor.RGB := srcFill.ForeColor.RGB
    } else if (fillType = 3) {
        ; グラデーション
        try dstFill.OneColorGradient(srcFill.GradientStyle, srcFill.GradientVariant, srcFill.GradientDegree)
        dstFill.ForeColor.RGB := srcFill.ForeColor.RGB
    } else if (fillType = 4) {
        ; テクスチャ
        try dstFill.PresetTextured(srcFill.PresetTexture)
    } else if (fillType = 5) {
        ; 背景と同じ
        dstFill.Background()
    }
}

; --------------------------------------------------------------
; ツールチップ表示
; --------------------------------------------------------------
ShowTip(msg) {
    ToolTip, %msg%
    SetTimer, RemoveToolTip, -2000
}

RemoveToolTip:
    ToolTip
return
