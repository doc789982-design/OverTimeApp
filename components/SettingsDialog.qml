import QtQuick
import QtQuick.Controls
import QtQuick.Layouts
import QtQuick.Controls.impl
import QtQuick.Dialogs
import Qt5Compat.GraphicalEffects

AppLargeModal {
    id: root
    title: "Настройки программы"

    // ==========================================
    // ПРОПОРЦИОНАЛЬНЫЙ РАЗМЕР
    // Окно настроек масштабируется относительно главного окна программы:
    // на маленьком окне настроек меньше, на развёрнутом — больше, но не
    // бесконечно (ограничены минимумом/максимумом, чтобы не было неудобно).
    // ==========================================
    readonly property int minW: 760
    readonly property int maxW: 1200
    readonly property int minH: 520
    readonly property int maxH: 880

    width:  ApplicationWindow.window
        ? Math.max(minW, Math.min(maxW, ApplicationWindow.window.width  * 0.88))
        : maxW
    height: ApplicationWindow.window
        ? Math.max(minH, Math.min(maxH, ApplicationWindow.window.height * 0.88))
        : maxH

    function openTab(index) {
        settingsMenuList.currentIndex = index
        settingsStack.currentIndex = index
    }

    Row {
        anchors.fill: parent

        // ==========================================
        // ЛЕВОЕ МЕНЮ
        // ==========================================
        Rectangle {
            id: settingsMenuPanel
            width: Math.min(240, parent.width * 0.24)
            height: parent.height
            color: AppTheme.bgPanel

            Rectangle {
                width: 1
                color: AppTheme.borderDivider
                anchors.right: parent.right
                anchors.top: parent.top
                anchors.bottom: parent.bottom
            }

            Column {
                anchors.fill: parent
                anchors.topMargin: AppTheme.spaceL
                anchors.bottomMargin: AppTheme.spaceL
                spacing: 0

                Item {
                    width: parent.width
                    height: 48

                    Text {
                        anchors.left: parent.left
                        anchors.leftMargin: AppTheme.spaceL
                        anchors.verticalCenter: parent.verticalCenter
                        text: "РАЗДЕЛЫ"
                        color: AppTheme.textTertiary
                        font.family: AppTheme.fontFamily
                        font.pixelSize: AppTheme.sizeMicro
                        font.weight: AppTheme.weightBold
                        font.letterSpacing: 1.2
                    }
                }

                ListView {
                    id: settingsMenuList
                    width: parent.width
                    height: contentHeight
                    interactive: false
                    property int currentIndex: 0

                    model: [
                        { title: "Внешний вид",          icon: "../icons/layout.svg",    desc: "Тема и элементы" },
                        { title: "Горячие клавиши",      icon: "../icons/command.svg",   desc: "Сочетания клавиш" },
                        { title: "Управление базами",    icon: "../icons/database.svg",  desc: "Подключение и экспорт" },
                        { title: "Данные подразделения", icon: "../icons/briefcase.svg", desc: "Реквизиты отдела" },
                        { title: "Уведомления",          icon: "../icons/bell.svg",      desc: "Напоминания программы" },
                        { title: "Обновление",           icon: "../icons/sparkle.svg",   desc: "Новая версия с флешки" },
                        { title: "Отчётный период",      icon: "../icons/calendar.svg",  desc: "Начало учёта по графикам" }
                    ]

                    delegate: Item {
                        width: ListView.view.width
                        height: 56
                        property bool isSelected: settingsMenuList.currentIndex === index

                        Rectangle {
                            visible: isSelected
                            anchors.left: parent.left
                            anchors.verticalCenter: parent.verticalCenter
                            width: 3
                            height: 32
                            radius: 2
                            color: AppTheme.accentBrand
                        }

                        Rectangle {
                            id: itemBg
                            anchors.fill: parent
                            anchors.leftMargin: 1
                            anchors.rightMargin: AppTheme.spaceS
                            color: isSelected ? AppTheme.stateSelected : (menuHover.pressed ? AppTheme.statePress : (menuHover.containsMouse ? AppTheme.stateHover : "transparent"))
                            radius: AppTheme.radiusMedium
                            Behavior on color { ColorAnimation { duration: AppTheme.durMicro } }
                        }

                        Row {
                            anchors.verticalCenter: parent.verticalCenter
                            anchors.left: parent.left
                            anchors.leftMargin: AppTheme.spaceL
                            spacing: AppTheme.spaceM

                            Rectangle {
                                width: 32
                                height: 32
                                radius: AppTheme.radiusSmall
                                color: isSelected ? AppTheme.accentBrand : AppTheme.bgBase
                                anchors.verticalCenter: parent.verticalCenter
                                Behavior on color { ColorAnimation { duration: AppTheme.durMicro } }

                                IconImage {
                                    anchors.centerIn: parent
                                    source: modelData.icon
                                    width: AppTheme.iconMedium
                                    height: AppTheme.iconMedium
                                    color: isSelected ? AppTheme.textOnAccent : AppTheme.textSecondary
                                }
                            }

                            Column {
                                anchors.verticalCenter: parent.verticalCenter
                                spacing: 1

                                Text {
                                    text: modelData.title
                                    color: isSelected ? AppTheme.accentBrand : AppTheme.textPrimary
                                    font.family: AppTheme.fontFamily
                                    font.pixelSize: AppTheme.sizeBody
                                    font.weight: isSelected ? AppTheme.weightBold : AppTheme.weightMedium
                                }

                                Text {
                                    text: modelData.desc
                                    color: AppTheme.textTertiary
                                    font.family: AppTheme.fontFamily
                                    font.pixelSize: AppTheme.sizeMicro
                                }
                            }
                        }

                        HoverHandler { cursorShape: Qt.PointingHandCursor }
                        MouseArea {
                            id: menuHover
                            anchors.fill: parent
                            hoverEnabled: true
                            cursorShape: Qt.PointingHandCursor
                            onClicked: {
                                settingsMenuList.currentIndex = index
                                settingsStack.currentIndex = index
                            }
                        }
                    }
                }
            }
        }

        // ==========================================
        // ПРАВАЯ ОБЛАСТЬ КОНТЕНТА
        // ==========================================
        Item {
            width: parent.width - settingsMenuPanel.width
            height: parent.height

            Rectangle {
                anchors.fill: parent
                color: AppTheme.bgBase
            }

            StackLayout {
                id: settingsStack
                anchors.fill: parent
                currentIndex: settingsMenuList.currentIndex

                // ── 1. Внешний вид ────────────────────────
                SettingsPage {
                    title: "Внешний вид"
                    description: "Тема оформления и режим ввода времени."

                    AppSwitch {
                        text: "Тёмная тема"
                        checked: backend.isDarkTheme
                        // onToggled срабатывает только от клика человека —
                        // обновление от программы не зациклит переключение
                        onToggled: backend.toggleTheme()
                    }

                    AppSwitch {
                        // настройка описывает включённое состояние:
                        // включено — фоновых движений нет
                        text: "Меньше анимаций"
                        checked: backend.reducedMotion
                        onToggled: backend.setReducedMotion(checked)
                    }

                    AppComboBox {
                        width: 340
                        label: "Режим ввода времени дежурств:"
                        cutoutColor: AppTheme.bgBase
                        model: [
                            { text: "Горизонтальный ползунок (Слайдер)", value: "slider" },
                            { text: "Крутящиеся барабаны (Как в iOS)",   value: "tumbler" }
                        ]
                        textRole: "text"
                        valueRole: "value"
                        Component.onCompleted: currentIndex = backend.timeInputMode === "tumbler" ? 1 : 0
                        onActivated: function(index) { backend.setTimeInputMode(currentValue) }
                    }
                }

                // ── 2. Горячие клавиши ────────────────────
                HotkeySettingsPanel {
                    Layout.fillWidth: true
                    Layout.fillHeight: true
                }

                // ── 3. Управление базами ──────────────────
                SettingsPage {
                    FileDialog {
                        id: importFileDialog
                        title: "Выберите базу для импорта"
                        nameFilters: ["SQLite файлы (*.sqlite *.db)", "Все файлы (*)"]
                        onAccepted: backend.importDatabaseCopy(importFileDialog.selectedFile)
                    }
                    FileDialog {
                        id: attachDbDialog
                        title: "Выберите файл базы"
                        nameFilters: ["SQLite файлы (*.sqlite *.db)", "Все файлы (*)"]
                        onAccepted: backend.attachDatabase(attachDbDialog.selectedFile)
                    }
                    FolderDialog {
                        id: changeStorageDialog
                        title: "Выберите новую папку хранения"
                        property string pendingFolder: ""
                        onAccepted: {
                            pendingFolder = changeStorageDialog.selectedFolder
                            mainWindow.askConfirm(
                                "Перенести все базы?",
                                "Файлы всех подразделений будут физически перенесены в выбранную папку.",
                                "Перенести",
                                function() { backend.changeDbDirectory(changeStorageDialog.pendingFolder) },
                                false
                            )
                        }
                    }
                    FolderDialog {
                        id: exportFolderDialog
                        title: "Выберите папку для сохранения копии"
                        property string pathToExport: ""
                        onAccepted: backend.exportDatabaseCopy(pathToExport, exportFolderDialog.selectedFolder)
                    }
                    title: "Управление базами"
                    description: "Переключайтесь между подразделениями, создавайте новые и управляйте существующими базами."

                    // Единая панель вместо отдельных карточек:
                    // один фон, внутри разделы с едва заметными разделителями.
                    Rectangle {
                        width: parent.width
                        // Высота панели = высота содержимого + поля, чтобы поля
                        // не накладывались друг на друга.
                        height: dbPanelContent.implicitHeight + AppTheme.spaceL * 2
                        color: AppTheme.bgSurface
                        radius: AppTheme.radiusLarge
                        border.color: AppTheme.borderDivider
                        border.width: 1

                                ColumnLayout {
                                    id: dbPanelContent
                                    anchors.left: parent.left
                                    anchors.right: parent.right
                                    anchors.top: parent.top
                                    anchors.margins: AppTheme.spaceL
                                    spacing: AppTheme.spaceL

                                    Text {
                                        text: "Подключённые базы"
                                        color: AppTheme.textTertiary
                                        font.family: AppTheme.fontFamily
                                        font.pixelSize: AppTheme.sizeSmall
                                        font.weight: AppTheme.weightBold
                                        font.letterSpacing: 0.8
                                    }

                                    Item {
                                        Layout.fillWidth: true
                                        // Минимум 120px — чтобы сообщение о пустом списке не пряталось
                                        implicitHeight: Math.max(120, dbSettingsList.contentHeight)

                                        Column {
                                            visible: backend.dbList.length === 0
                                            anchors.centerIn: parent
                                            spacing: AppTheme.spaceS

                                            IconImage {
                                                source: "../icons/database.svg"
                                                width: 40
                                                height: 40
                                                color: AppTheme.textTertiary
                                                anchors.horizontalCenter: parent.horizontalCenter
                                                opacity: 0.5
                                            }
                                            Text {
                                                text: "Нет подключённых баз данных"
                                                color: AppTheme.textTertiary
                                                font.family: AppTheme.fontFamily
                                                font.pixelSize: AppTheme.sizeBody
                                                anchors.horizontalCenter: parent.horizontalCenter
                                            }
                                        }

                                        ListView {
                                            id: dbSettingsList
                                            anchors.fill: parent
                                            spacing: AppTheme.spaceXS
                                            clip: true
                                            model: backend.dbList

                                            delegate: Rectangle {
                                                width: ListView.view.width
                                                height: 64
                                                color: dbHoverArea.containsMouse ? AppTheme.stateHover : "transparent"
                                                Behavior on color { ColorAnimation { duration: AppTheme.durMicro } }

                                                property bool isActive: backend.activeDepartmentName === modelData.name

                                                // Тонкий разделитель между строками (не карточка)
                                                Rectangle {
                                                    visible: index < dbSettingsList.count - 1
                                                    anchors.left: parent.left
                                                    anchors.right: parent.right
                                                    anchors.bottom: parent.bottom
                                                    height: 1
                                                    color: AppTheme.borderDivider
                                                }

                                                Rectangle {
                                                    visible: isActive
                                                    anchors.left: parent.left
                                                    anchors.top: parent.top
                                                    anchors.bottom: parent.bottom
                                                    width: 3
                                                    color: AppTheme.accentBrand
                                                }

                                                RowLayout {
                                                    anchors.fill: parent
                                                    anchors.leftMargin: AppTheme.spaceM + (isActive ? 6 : 0)
                                                    anchors.rightMargin: AppTheme.spaceM
                                                    spacing: AppTheme.spaceM

                                                    IconImage {
                                                        source: "../icons/database.svg"
                                                        Layout.preferredWidth: 20
                                                        Layout.preferredHeight: 20
                                                        color: isActive ? AppTheme.accentBrand : AppTheme.textTertiary
                                                        Layout.alignment: Qt.AlignVCenter
                                                    }

                                                    ColumnLayout {
                                                        Layout.fillWidth: true
                                                        spacing: 2

                                                        RowLayout {
                                                            Layout.fillWidth: true
                                                            spacing: AppTheme.spaceXS

                                                            Text {
                                                                Layout.fillWidth: true
                                                                text: modelData.name
                                                                color: AppTheme.textPrimary
                                                                font.family: AppTheme.fontFamily
                                                                font.pixelSize: AppTheme.sizeBody
                                                                font.weight: AppTheme.weightBold
                                                                elide: Text.ElideRight
                                                            }

                                                            Rectangle {
                                                                visible: isActive
                                                                Layout.preferredHeight: 18
                                                                Layout.preferredWidth: activeLabel.implicitWidth + 12
                                                                radius: 9
                                                                color: AppTheme.bgBrandSoft
                                                                Layout.alignment: Qt.AlignVCenter

                                                                Text {
                                                                    id: activeLabel
                                                                    anchors.centerIn: parent
                                                                    text: "Активна"
                                                                    color: AppTheme.accentBrand
                                                                    font.family: AppTheme.fontFamily
                                                                    font.pixelSize: AppTheme.sizeMicro
                                                                    font.weight: AppTheme.weightBold
                                                                }
                                                            }

                                                        }

                                                        Text {
                                                            Layout.fillWidth: true
                                                            text: modelData.path
                                                            color: AppTheme.textTertiary
                                                            font.family: AppTheme.fontFamily
                                                            font.pixelSize: AppTheme.sizeMicro
                                                            elide: Text.ElideMiddle
                                                        }
                                                    }

                                                    AppButton {
                                                        text: "Папка"
                                                        Layout.preferredWidth: 88
                                                        variant: "secondary"
                                                        onClicked: backend.openDbFolder(modelData.path)
                                                    }
                                                    AppButton {
                                                        text: "Экспорт"
                                                        Layout.preferredWidth: 92
                                                        variant: "secondary"
                                                        onClicked: {
                                                            exportFolderDialog.pathToExport = modelData.path
                                                            exportFolderDialog.open()
                                                        }
                                                    }
                                                    AppButton {
                                                        text: "Открыть"
                                                        Layout.preferredWidth: 96
                                                        variant: "primary"
                                                        onClicked: {
                                                            backend.openDatabase(modelData.path)
                                                            root.close()
                                                        }
                                                    }
                                                    AppButton {
                                                        text: "Убрать"
                                                        Layout.preferredWidth: 84
                                                        variant: "ghost"
                                                        onClicked: {
                                                            let dbPath = modelData.path
                                                            mainWindow.askConfirm(
                                                                "Убрать базу из списка?",
                                                                "Подразделение «" + modelData.name + "» исчезнет из списка выбора.\nСам файл на диске удалён НЕ будет — его можно подключить обратно.",
                                                                "Убрать",
                                                                function() { backend.removeDatabaseFromList(dbPath) }
                                                            )
                                                        }
                                                    }
                                                }

                                                MouseArea {
                                                    id: dbHoverArea
                                                    anchors.fill: parent
                                                    hoverEnabled: true
                                                    propagateComposedEvents: true
                                                    onPressed: mouse.accepted = false
                                                }
                                            }
                                        }
                                    }

                                    // Разделитель разделов
                                    Rectangle {
                                        Layout.fillWidth: true
                                        Layout.preferredHeight: 1
                                        color: AppTheme.borderDivider
                                        opacity: 0.6
                                    }

                                    Text {
                                        text: "Создать или подключить"
                                        color: AppTheme.textTertiary
                                        font.family: AppTheme.fontFamily
                                        font.pixelSize: AppTheme.sizeSmall
                                        font.weight: AppTheme.weightBold
                                        font.letterSpacing: 0.8
                                    }

                                    RowLayout {
                                        Layout.fillWidth: true
                                        spacing: AppTheme.spaceS

                                        AppTextField {
                                            id: newDbNameInput
                                            Layout.fillWidth: true
                                            placeholderText: "Название нового отдела..."
                                            cutoutColor: AppTheme.bgSurface
                                            Keys.onReturnPressed: {
                                                if (text.trim() !== "") {
                                                    backend.createNewDatabase(text)
                                                    text = ""
                                                }
                                            }
                                        }

                                        AppButton {
                                            text: "Создать базу"
                                            Layout.preferredWidth: 150
                                            variant: "primary"
                                            onClicked: {
                                                backend.createNewDatabase(newDbNameInput.text)
                                                newDbNameInput.text = ""
                                            }
                                        }
                                    }

                                    RowLayout {
                                        Layout.fillWidth: true
                                        spacing: AppTheme.spaceS

                                        AppButton {
                                            text: "Подключить файл..."
                                            Layout.preferredWidth: 160
                                            variant: "secondary"
                                            onClicked: attachDbDialog.open()
                                        }
                                        AppButton {
                                            text: "Импорт копии..."
                                            Layout.preferredWidth: 150
                                            variant: "secondary"
                                            onClicked: importFileDialog.open()
                                        }
                                        AppButton {
                                            text: "Изменить путь хранения..."
                                            Layout.fillWidth: true
                                            variant: "secondary"
                                            onClicked: changeStorageDialog.open()
                                        }
                                    }
                                }
                            }
                }

                // ── 4. Данные подразделения ───────────────
                SettingsPage {
                    title: "Данные подразделения"
                    description: "Эти данные используются в шапке и подписях при экспорте документов."

                    // Единая панель с разделами и разделителями
                    Rectangle {
                        width: parent.width
                        // Высота панели = высота содержимого + поля, чтобы поля
                        // не накладывались друг на друга.
                        height: deptPanelContent.implicitHeight + AppTheme.spaceL * 2
                        color: AppTheme.bgSurface
                        radius: AppTheme.radiusLarge
                        border.color: AppTheme.borderDivider
                        border.width: 1

                                ColumnLayout {
                                    id: deptPanelContent
                                    anchors.left: parent.left
                                    anchors.right: parent.right
                                    anchors.top: parent.top
                                    anchors.margins: AppTheme.spaceL
                                    spacing: AppTheme.spaceL

                                    SettingsFormSection {
                                        title: "Организация"
                                        Layout.fillWidth: true

                                        AppTextField {
                                            id: deptNameInput
                                            width: parent.width
                                            label: "Название отдела:"
                                            text: backend.departmentData.department_name || ""
                                            cutoutColor: AppTheme.bgSurface
                                        }
                                    }

                                    Rectangle {
                                        Layout.fillWidth: true
                                        Layout.preferredHeight: 1
                                        color: AppTheme.borderDivider
                                        opacity: 0.6
                                    }

                                    SettingsFormSection {
                                        title: "Ответственное лицо"
                                        Layout.fillWidth: true

                                        // Должность — самое широкое поле (≈62% строки);
                                        // размеры фиксированы пропорциями, от текста не зависят
                                        RowLayout {
                                            width: parent.width
                                            spacing: AppTheme.spaceM

                                            AppTextField {
                                                id: deptPosInput
                                                Layout.preferredWidth: parent.width * 0.62
                                                Layout.fillWidth: true
                                                Layout.minimumWidth: 240
                                                label: "Должность:"
                                                text: backend.departmentData.resp_position || ""
                                                cutoutColor: AppTheme.bgSurface
                                            }
                                            AppTextField {
                                                id: deptRankInput
                                                Layout.preferredWidth: parent.width * 0.38
                                                Layout.fillWidth: true
                                                Layout.minimumWidth: 140
                                                label: "Звание:"
                                                text: backend.departmentData.resp_rank || ""
                                                cutoutColor: AppTheme.bgSurface
                                            }
                                        }

                                        RowLayout {
                                            width: parent.width
                                            spacing: AppTheme.spaceM

                                            AppTextField {
                                                id: deptLastInput
                                                Layout.preferredWidth: parent.width / 3
                                                Layout.fillWidth: true
                                                label: "Фамилия:"
                                                text: backend.departmentData.resp_last_name || ""
                                                cutoutColor: AppTheme.bgSurface
                                            }
                                            AppTextField {
                                                id: deptFirstInput
                                                Layout.preferredWidth: parent.width / 3
                                                Layout.fillWidth: true
                                                label: "Имя:"
                                                text: backend.departmentData.resp_first_name || ""
                                                cutoutColor: AppTheme.bgSurface
                                            }
                                            AppTextField {
                                                id: deptMidInput
                                                Layout.preferredWidth: parent.width / 3
                                                Layout.fillWidth: true
                                                label: "Отчество:"
                                                text: backend.departmentData.resp_middle_name || ""
                                                cutoutColor: AppTheme.bgSurface
                                            }
                                        }
                                    }
                                }
                            }

                            RowLayout {
                                width: parent.width

                                Item { Layout.fillWidth: true }

                                AppButton {
                                    text: "Сохранить изменения"
                                    iconSource: "../icons/check.svg"
                                    Layout.preferredWidth: 220
                                    variant: "primary"
                                    onClicked: backend.saveDepartmentData(
                                        deptNameInput.text,
                                        deptPosInput.text,
                                        deptRankInput.text,
                                        deptLastInput.text,
                                        deptFirstInput.text,
                                        deptMidInput.text
                                    )
                                }
                            }
                }

                // ── 5. Уведомления ────────────────────────
                SettingsPage {
                    title: "Уведомления"
                    description: "Настройте, как программа напоминает о важных делах."

                    Text {
                        width: parent.width
                        text: "Напоминание о сдаче табеля"
                        color: AppTheme.textPrimary
                        font.family: AppTheme.fontFamily
                        font.pixelSize: AppTheme.sizeBodyLarge
                        font.weight: AppTheme.weightBold
                    }
                    Text {
                        width: parent.width
                        text: "С 28-го числа текущего месяца по 5-е число следующего программа напоминает подготовить табель, ознакомить с ним сотрудников и сдать его в кадровое подразделение. Напоминание появляется не чаще одного раза в 3 часа."
                        color: AppTheme.textSecondary
                        font.family: AppTheme.fontFamily
                        font.pixelSize: AppTheme.sizeBody
                        wrapMode: Text.WordWrap
                    }

                    AppSwitch {
                        text: "Напоминать о сдаче табеля"
                        checked: backend.reminderEnabled
                        onCheckedChanged: backend.setReminderEnabled(checked)
                    }

                    Text {
                        width: parent.width
                        text: "Напоминание об отдыхе за прошлый год"
                        color: AppTheme.textPrimary
                        font.family: AppTheme.fontFamily
                        font.pixelSize: AppTheme.sizeBodyLarge
                        font.weight: AppTheme.weightBold
                    }
                    Text {
                        width: parent.width
                        text: "Программа сравнивает неиспользованный отдых за прошлый год с рабочими днями, оставшимися до 31 декабря: выходные и праздники не считаются. Если дней отдыха останется не меньше, чем рабочих дней, появится напоминание со списком сотрудников."
                        color: AppTheme.textSecondary
                        font.family: AppTheme.fontFamily
                        font.pixelSize: AppTheme.sizeBody
                        wrapMode: Text.WordWrap
                    }

                    AppSwitch {
                        text: "Напоминать об отдыхе за прошлый год"
                        checked: backend.expiringRestReminderEnabled
                        onCheckedChanged: backend.setExpiringRestReminderEnabled(checked)
                    }
                }

                // ── 6. Обновление ─────────────────────────
                SettingsPage {
                    FileDialog {
                        id: updateZipDialog
                        title: "Выберите архив новой версии"
                        nameFilters: ["Архивы OVERTIMETAB (*.zip)", "Все файлы (*)"]
                        onAccepted: backend.prepareUpdateFromPath(updateZipDialog.selectedFile)
                    }
                    FolderDialog {
                        id: updateFolderDialog
                        title: "Выберите папку с новой версией"
                        onAccepted: backend.prepareUpdateFromPath(updateFolderDialog.selectedFolder)
                    }

                    title: "Обновление"
                    description: "Базы, горячие клавиши и тема остаются на месте. Меняется только сама программа."

                        Text {
                            width: parent.width
                            text: "Сейчас стоит " + AppTheme.appVersionFull
                            color: AppTheme.textPrimary
                            font.family: AppTheme.fontFamily
                            font.pixelSize: AppTheme.sizeBodyLarge
                            font.weight: AppTheme.weightBold
                        }

                        AppSwitch {
                            text: "Обновлять при запуске"
                            checked: backend.startupUpdateEnabled
                            onCheckedChanged: backend.setStartupUpdateEnabled(checked)
                        }
                        Text {
                            width: parent.width
                            text: "При запуске программа тихо проверит обновления и, если вышла новая версия, сама скачает и установит её до открытия табеля. Если обновление было скачано, но не установлено — поставится при следующем запуске. Когда сети нет, программа просто открывается как обычно."
                            color: AppTheme.textSecondary
                            font.family: AppTheme.fontFamily
                            font.pixelSize: AppTheme.sizeBody
                            wrapMode: Text.WordWrap
                        }
                        Text {
                            width: parent.width
                            text: "Обновиться можно и без интернета: положите zip-архив новой версии рядом с программой или на флешку — программа заметит его сама и покажет кнопку обновления. Можно указать архив или папку вручную."
                            color: AppTheme.textSecondary
                            font.family: AppTheme.fontFamily
                            font.pixelSize: AppTheme.sizeBody
                            wrapMode: Text.WordWrap
                        }

                        // Кнопки переносятся строками — не вылезают за края
                        Flow {
                            width: parent.width
                            spacing: AppTheme.spaceS

                            AppButton {
                                text: "Проверить обновления"
                                variant: "secondary"
                                width: 190
                                enabled: !backend.updateBusy
                                onClicked: backend.checkAllUpdateSources()
                            }
                            AppButton {
                                text: "Указать архив .zip"
                                variant: "secondary"
                                width: 190
                                enabled: !backend.updateBusy
                                onClicked: updateZipDialog.open()
                            }
                            AppButton {
                                text: "Указать папку"
                                variant: "secondary"
                                width: 190
                                enabled: !backend.updateBusy
                                onClicked: updateFolderDialog.open()
                            }
                        }

                        AppButton {
                            visible: backend.updateReady
                            text: backend.updateVersion
                                  ? ("Перезапустить и обновить до " + backend.updateVersion)
                                  : "Перезапустить и обновить"
                            variant: "primary"
                            width: Math.min(parent.width, 420)
                            onClicked: backend.applyReadyUpdate()
                        }

                        Text {
                            visible: backend.updateBusy
                            width: parent.width
                            text: backend.updateStatusText || "Готовим обновление…"
                            color: AppTheme.accentBrand
                            font.family: AppTheme.fontFamily
                            font.pixelSize: AppTheme.sizeBody
                        }
                    }

                // ── 7. Отчётный период ────────────────────
                SettingsPage {
                    title: "Отчётный период"
                    description: "Для сменного и ежедневного графиков начало периода задаётся отдельно. Годовой период начинается первого числа выбранного месяца."

                    Text {
                        width: parent.width
                        text: "Смена месяца пересчитает остатки по новой границе периода. Записи и приказы останутся на месте."
                        color: AppTheme.textSecondary
                        font.family: AppTheme.fontFamily
                        font.pixelSize: AppTheme.sizeBody
                        wrapMode: Text.WordWrap
                    }

                    AppComboBox {
                        id: shiftPeriodMonthBox
                        width: Math.min(parent.width, 420)
                        label: "Сменный график: период начинается с"
                        cutoutColor: AppTheme.bgBase
                        model: backend.reportPeriodMonths
                        textRole: "text"
                        valueRole: "value"
                        Component.onCompleted: currentIndex = Math.max(0, backend.shiftReportPeriodMonth - 1)
                        onActivated: function(index) { backend.setReportPeriodMonth(true, currentValue) }
                    }

                    AppComboBox {
                        id: dailyPeriodMonthBox
                        width: Math.min(parent.width, 420)
                        label: "Ежедневный график: период начинается с"
                        cutoutColor: AppTheme.bgBase
                        model: backend.reportPeriodMonths
                        textRole: "text"
                        valueRole: "value"
                        Component.onCompleted: currentIndex = Math.max(0, backend.dailyReportPeriodMonth - 1)
                        onActivated: function(index) { backend.setReportPeriodMonth(false, currentValue) }
                    }
                }
            }

            Connections {
                target: backend
                function onReportPeriodSettingsChanged() {
                    shiftPeriodMonthBox.currentIndex = Math.max(0, backend.shiftReportPeriodMonth - 1)
                    dailyPeriodMonthBox.currentIndex = Math.max(0, backend.dailyReportPeriodMonth - 1)
                }
            }
        }
    }
}
