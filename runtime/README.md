# Office Tools Runtime 0.1.0-beta001

Отдельный комплект .NET Desktop Runtime 10.0.16 Windows x64, Core + Desktop, без SDK. Оба официальных Microsoft ZIP (Core и Desktop) сохранены без изменений вместе с исходными лицензиями/уведомлениями. Собственные сценарии Office Tools лицензированы MIT; условия Microsoft-поставки сохраняются.

1. Распакуйте внешний комплект в произвольную временную папку.
2. Запустите PowerShell в этой папке и выполните `./Deploy-Runtime.ps1`. При использовании обычного GitHub исходного репозитория без бинарных ZIP получите оба официальных ZIP самостоятельно либо явно используйте `-Download`.
3. Скрипт проверяет закреплённые SHA-512 обоих ZIP, безопасно извлекает файлы и разворачивает их в системные Documents/Office Tools/Runtime/dotnet/10.0.16-x64; повтор проверяет содержимое, не меняет существующие файлы.
4. Launcher beta002 показывает локальную среду и использует её для EXE с зависимостью desktop10-x64. Ни SDK, ни MSI, ни административные права не нужны. Не меняются глобальные PATH, DOTNET_ROOT и реестр. Соблюдайте локальные политики запуска PowerShell; не обходите их.

Официальный источник и контрольная сумма:
https://dotnet.microsoft.com/en-us/download/dotnet/thank-you/runtime-desktop-10.0.16-windows-x64-binaries-zip
https://dotnet.microsoft.com/en-us/download/dotnet/thank-you/runtime-10.0.16-windows-x64-binaries-zip
https://builds.dotnet.microsoft.com/dotnet/checksums/10.0.16-sha.txt

Не заменяйте исполняющиеся версии среды. Для автономного запуска Agenda используйте системную Desktop Runtime или standalone; непосредственный запуск из Launcher проверяется отдельно. Автообновления и Authenticode каталога не реализованы.
