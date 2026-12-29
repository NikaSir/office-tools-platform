# Office Tools — два пакета для каждого релиза
Решение владельца от 28.12.2026; NikaSir/office-tools-platform#9.

1. Полный Windows x64 Portable для чистого развёртывания через Launcher.
2. Инкрементальное обновление: только новые и изменённые поставляемые файлы, инструкция и манифест точной базы. Удалённые поставляемые файлы только в отдельном проверяемом списке.
3. Stable сравнивается с непосредственно предыдущей stable, beta — с непосредственно предыдущей beta. Перекрёстное обновление запрещено. При несовпадении базы используется полный пакет в отдельном каталоге.
4. Хеш исходной Portable, её точная ревизия, версия и происхождение закреплены в ci/bundle-inputs.json. Архив базы сохраняется в неизменяемом отдельном входном Git-коммите (части с SHA-256); таким образом CI не зависит от истечения срока хранения артефакта Actions.
5. CI проверяет оба файловых манифеста базы и целевой Portable, содержимое и хеш каждого изменённого файла, отсутствие неизменных файлов в payload и воспроизведение целевого комплекта при наложении. Runtime, Config, пользовательские файлы, журналы и резервные копии не поставляются и не удаляются. Пользовательские WAV нельзя заменять без проверки старого хеша. Проверка не изменяет реальную рабочую папку.
6. Исходники и расширенный проверочный комплект остаются внутренними CI-материалами; для пользователя выдаются два пакета. Обновление надстройки по-прежнему через штатное управление расширениями при закрытых Office.
7. Первая stable на новой схеме использует проверенный плоский комплект 0.1.1 (CI 51726296065, артефакт 17825063055, SHA-256 a29bec8a5e4206a500e3bbc719826067b457dcfcf0aa35c3a0b2e258bffcbb00, тег office-launcher-v0.1.1, ревизия 03ef65ffc1b180ddbaabf101dccf9ec8ea1593c1). Явный layout legacy-flat-0.1.1 сверяет исходный манифест и приводит 25 поставляемых файлов к относительному пути Office Tools/. Другие плоские пакеты не принимаются. Stable публикуется только после полноценной приёмки на Windows.

## 0.1.3 candidate
The previous stable 0.1.2 Portable is retrieved from its published release asset and verified against its exact SHA-256, source revision and manifests before delta generation. The original verified asset is also retained in the owner Library. Component input commit remains unchanged.


## 0.1.4 recovery candidate (not a release)
The mandatory comparison against published stable 0.1.2 remains. A separate trial delta from the exact 0.1.3 Portable (run 52285937021, artifact 18044274548, SHA-256 pinned in trial_update_base) is generated only after verifying both archives and exact file transformation. No stable publication or component updates. The trial artifact must be available; otherwise the trial gateway fails closed.
