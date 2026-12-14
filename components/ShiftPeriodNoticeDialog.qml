import QtQuick
import QtQuick.Controls
import QtQuick.Layouts

AppDialog {
    id: root
    title: "Изменился отчётный период для сменного графика"
    acceptText: "Включить"
    rejectText: "Сделать позже"
    acceptVariant: "primary"
    rejectVariant: "secondary"
    closeOnAccept: true
    width: 540
    closePolicy: Popup.CloseOnEscape

    onAccepted: backend.enableShiftReportingPeriod()
    onRejected: backend.deferShiftReportingPeriod()

    function showIfNeeded() {
        if (backend.shiftPeriodNoticePending && !root.opened)
            root.showCentered()
    }

    Column {
        width: root.width - AppTheme.spaceL * 2
        spacing: AppTheme.spaceM

        Text {
            width: parent.width
            text: "<b><i>В новой версии учётный период для сотрудников со сменным графиком можно настроить отдельно от ежедневного графика.</i></b>"
            textFormat: Text.RichText
            color: AppTheme.textPrimary
            font.family: AppTheme.fontFamily
            font.pixelSize: AppTheme.sizeBodyLarge
            wrapMode: Text.WordWrap
            lineHeight: 1.25
        }

        Text {
            width: parent.width
            text: "<b><i>Чтобы итоги считались правильно, включите начало периода для сменного графика. По умолчанию оно будет установлено на 1 декабря. Остаток, накопленный до этой даты, сохранится как остаток предыдущего периода.</i></b>"
            textFormat: Text.RichText
            color: AppTheme.textSecondary
            font.family: AppTheme.fontFamily
            font.pixelSize: AppTheme.sizeBody
            wrapMode: Text.WordWrap
            lineHeight: 1.3
        }

        Text {
            width: parent.width
            text: "<b><i>Настройку можно изменить позже в параметрах программы.</i></b>"
            textFormat: Text.RichText
            color: AppTheme.textSecondary
            font.family: AppTheme.fontFamily
            font.pixelSize: AppTheme.sizeBody
            wrapMode: Text.WordWrap
            lineHeight: 1.3
        }
    }
}
