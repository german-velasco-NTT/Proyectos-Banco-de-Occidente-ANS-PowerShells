echo off
cd "C:\Users\jcastisi\NTT DATA EMEAL\ITS&S DevSecOps - Documents\Proyectos\Banco de Occidente\ANS\PowerShells\PSModules"
xcopy "C:\Users\jcastisi\OneDrive - everis\Proyectos\.BanOccidente\ANS\PowerShells\PSModules\*.psm1" /c /q /d /y 

cd "C:\Users\jcastisi\NTT DATA EMEAL\ITS&S DevSecOps - Documents\Proyectos\Banco de Occidente\ANS\PowerShells"
xcopy "C:\Users\jcastisi\OneDrive - everis\Proyectos\.BanOccidente\ANS\PowerShells\*.ps1" /c /q /d /y 
xcopy "C:\Users\jcastisi\OneDrive - everis\Proyectos\.BanOccidente\ANS\PowerShells\*.json" /c /q /d /y 