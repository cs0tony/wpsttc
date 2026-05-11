// WPS Excel 翻译加载项

function OnAddinLoad(ribbonUI) {
    if (typeof (window.Application.ribbonUI) != "object") {
        window.Application.ribbonUI = ribbonUI
    }

    if (typeof (window.Application.Enum) != "object") {
        window.Application.Enum = WPS_Enum
    }

    return true
}

function OnAction(control) {
    const eleId = control.Id
    switch (eleId) {
        case "btnTranslateAll":
            translateAllCellsToChinese();
            break
        case "btnTranslateSelect":
            translateSelectedRange();
            break
        default:
            break
    }
    return true
}

function GetImage(control) {
    const eleId = control.Id
    switch (eleId) {
        case "btnTranslateAll":
            return "images/1.svg"
        case "btnTranslateSelect":
            return "images/2.svg"
        default:
            ;
    }
    return "images/1.svg"
}

function OnGetEnabled(control) {
    return true
}

function OnGetVisible(control) {
    return true
}
