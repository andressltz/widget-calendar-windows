Stop-Process -Name UnifiedCalendarWidget -Force -ErrorAction SilentlyContinue
dotnet build UnifiedCalendarWidget.csproj -c Debug -p:Platform=x64
$manifest = Get-ChildItem .\bin -Filter AppxManifest.xml -Recurse | Select-Object -First 1 -ExpandProperty FullName
Add-AppxPackage -Register $manifest -ForceApplicationShutdown
