Option Explicit

Dim fso, shell, destino, respPasta, respPermissao
Dim pyExiste, codigoSaida, cmdInstalarPython, urlPython, caminhoInstaladorPy
Dim arqPy, arqBat, c

Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")

destino = fso.BuildPath(shell.SpecialFolders("Desktop"), "David Legacy Launcher")

respPasta = InputBox( _
    "Assistente de Instalacao - David Legacy Launcher" & vbCrLf & vbCrLf & _
    "Escolha o caminho da pasta onde deseja instalar o David Legacy Launcher:", _
    "Caminho de Instalacao", _
    destino _
)

If Trim(respPasta) = "" Then
    MsgBox "Instalacao cancelada.", vbInformation, "Assistente de Instalacao - David Legacy Launcher"
    WScript.Quit
End If

destino = Trim(respPasta)

respPermissao = MsgBox( _
    "Voce PERMITE que o Assistente de Instalacao instale o Python 3.15 (se necessario) e o David Legacy Launcher nesta pasta do Windows?" & vbCrLf & vbCrLf & _
    "Pasta permitida: " & destino, _
    vbYesNo + vbQuestion, _
    "Permissao de Instalacao" _
)

If respPermissao <> vbYes Then
    MsgBox "Permissao negada. Nenhuma alteracao foi feita no seu computador.", vbExclamation, "Assistente de Instalacao - David Legacy Launcher"
    WScript.Quit
End If

' 1. Verifica se o Python 3.15 ja esta instalado no Windows
On Error Resume Next
codigoSaida = shell.Run("cmd /c py -3.15 --version >nul 2>&1", 0, True)
If codigoSaida <> 0 Then
    codigoSaida = shell.Run("cmd /c python --version | findstr /C:""3.15"" >nul 2>&1", 0, True)
End If
On Error GoTo 0

pyExiste = (codigoSaida = 0)

' 2. Instala o Python 3.15 primeiro caso ainda nao esteja instalado
If Not pyExiste Then
    MsgBox "O Python 3.15 sera instalado primeiro agora." & vbCrLf & vbCrLf & _
           "Aguarde a conclusao. Assim que o Python 3.15 terminar, o David Legacy Launcher sera instalado automaticamente.", _
           vbInformation, "Instalando Python 3.15"

    cmdInstalarPython = "cmd /c winget install -e --id Python.Python.3.15 --accept-source-agreements --accept-package-agreements"
    codigoSaida = shell.Run(cmdInstalarPython, 1, True)

    ' Verifica novamente apos o winget
    On Error Resume Next
    codigoSaida = shell.Run("cmd /c py -3.15 --version >nul 2>&1", 0, True)
    If codigoSaida <> 0 Then
        codigoSaida = shell.Run("cmd /c python --version >nul 2>&1", 0, True)
    End If
    On Error GoTo 0

    ' Plano B: se o winget nao estiver disponivel, baixa e instala direto do python.org
    If codigoSaida <> 0 Then
        caminhoInstaladorPy = fso.BuildPath(shell.ExpandEnvironmentStrings("%TEMP%"), "python-3.15-installer.exe")
        urlPython = "https://www.python.org/ftp/python/3.15.0/python-3.15.0-amd64.exe"
        shell.Run "powershell -NoProfile -ExecutionPolicy Bypass -Command ""Invoke-WebRequest -Uri '" & urlPython & "' -OutFile '" & caminhoInstaladorPy & "'""", 1, True

        If fso.FileExists(caminhoInstaladorPy) Then
            shell.Run """" & caminhoInstaladorPy & """ /passive InstallAllUsers=0 PrependPath=1 Include_test=0", 1, True
        End If
    End If

    ' Conferencia final do Python
    On Error Resume Next
    codigoSaida = shell.Run("cmd /c py -3.15 --version >nul 2>&1", 0, True)
    If codigoSaida <> 0 Then
        codigoSaida = shell.Run("cmd /c python --version >nul 2>&1", 0, True)
    End If
    On Error GoTo 0

    If codigoSaida <> 0 Then
        MsgBox "Nao foi possivel concluir a instalacao automatica do Python 3.15. Verifique sua conexao com a internet e tente novamente.", vbCritical, "Erro ao Instalar Python 3.15"
        WScript.Quit
    End If

    MsgBox "Python 3.15 instalado com sucesso! Agora o assistente vai instalar o David Legacy Launcher.", vbInformation, "Python 3.15 Concluido"
End If

' 3. Cria a pasta permitida e instala o David Legacy Launcher junto
On Error Resume Next
If Not fso.FolderExists(destino) Then
    fso.CreateFolder destino
    If Err.Number <> 0 Then
        MsgBox "Nao foi possivel criar a pasta permitida:" & vbCrLf & destino & vbCrLf & vbCrLf & "Erro: " & Err.Description, vbCritical, "Erro de Permissao"
        WScript.Quit
    End If
End If

Set arqPy = fso.OpenTextFile(fso.BuildPath(destino, "DavidLegacyLaunchcer.py"), 2, True)
If Err.Number <> 0 Then
    MsgBox "Nao foi possivel gravar o David Legacy Launcher na pasta permitida." & vbCrLf & vbCrLf & "Erro: " & Err.Description, vbCritical, "Erro de Permissao"
    WScript.Quit
End If

' Escreve o codigo completo do DavidLegacyLaunchcer.py embutido
arqPy.WriteLine "import sys"
arqPy.WriteLine "import subprocess"
arqPy.WriteLine ""
arqPy.WriteLine "try:"
arqPy.WriteLine "    import minecraft_launcher_lib"
arqPy.WriteLine "except ImportError:"
arqPy.WriteLine "    try:"
arqPy.WriteLine "        startupinfo = None"
arqPy.WriteLine "        creationflags = 0"
arqPy.WriteLine "        if sys.platform == ""win32"":"
arqPy.WriteLine "            startupinfo = subprocess.STARTUPINFO()"
arqPy.WriteLine "            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW"
arqPy.WriteLine "            creationflags = subprocess.CREATE_NO_WINDOW"
arqPy.WriteLine "        subprocess.check_call([sys.executable, ""-m"", ""pip"", ""install"", ""--quiet"", ""minecraft-launcher-lib""], startupinfo=startupinfo, creationflags=creationflags)"
arqPy.WriteLine "        import minecraft_launcher_lib"
arqPy.WriteLine "    except Exception:"
arqPy.WriteLine "        try:"
arqPy.WriteLine "            subprocess.check_call([sys.executable, ""-m"", ""pip"", ""install"", ""--upgrade"", ""minecraft-launcher-lib""], startupinfo=startupinfo, creationflags=creationflags)"
arqPy.WriteLine "            import minecraft_launcher_lib"
arqPy.WriteLine "        except Exception:"
arqPy.WriteLine "            try:"
arqPy.WriteLine "                subprocess.check_call([sys.executable, ""-m"", ""pip"", ""install"", ""minecraft-launcher-lib"", ""--trusted-host"", ""pypi.org"", ""--trusted-host"", ""files.pythonhosted.org""], startupinfo=startupinfo, creationflags=creationflags)"
arqPy.WriteLine "                import minecraft_launcher_lib"
arqPy.WriteLine "            except Exception:"
arqPy.WriteLine "                import tkinter as tk"
arqPy.WriteLine "                from tkinter import messagebox"
arqPy.WriteLine "                root = tk.Tk()"
arqPy.WriteLine "                root.withdraw()"
arqPy.WriteLine "                messagebox.showerror(""Erro de Instalacao"", ""Nao foi possivel baixar os arquivos automaticamente. Verifique sua conexao com a internet!"")"
arqPy.WriteLine "                sys.exit(1)"
arqPy.WriteLine ""
arqPy.WriteLine "import tkinter as tk"
arqPy.WriteLine "from tkinter import messagebox, ttk"
arqPy.WriteLine "import threading"
arqPy.WriteLine "import os"
arqPy.WriteLine "import ssl"
arqPy.WriteLine ""
arqPy.WriteLine "try:"
arqPy.WriteLine "    _create_unverified_https_context = ssl._create_unverified_context"
arqPy.WriteLine "except AttributeError:"
arqPy.WriteLine "    pass"
arqPy.WriteLine "else:"
arqPy.WriteLine "    ssl._create_default_https_context = _create_unverified_https_context"
arqPy.WriteLine ""
arqPy.WriteLine "def iniciar_minecraft_real():"
arqPy.WriteLine "    usuario = ""Player"""
arqPy.WriteLine "    versao = combo_versao.get()"
arqPy.WriteLine "    btn_entrar.config(state=""disabled"", text=""Baixando e Iniciando..."")"
arqPy.WriteLine "    def rodar_jogo():"
arqPy.WriteLine "        try:"
arqPy.WriteLine "            minecraft_dir = minecraft_launcher_lib.utils.get_minecraft_directory()"
arqPy.WriteLine "            minecraft_launcher_lib.install.install_minecraft_version(versao, minecraft_dir)"
arqPy.WriteLine "            opcoes = {""username"": usuario, ""uuid"": ""00000000-0000-0000-0000-000000000000"", ""token"": """"}"
arqPy.WriteLine "            comando = minecraft_launcher_lib.command.get_minecraft_command(versao, minecraft_dir, opcoes)"
arqPy.WriteLine "            subprocess.Popen(comando)"
arqPy.WriteLine "            btn_entrar.config(state=""normal"", text=""Enter the game"")"
arqPy.WriteLine "        except Exception as e:"
arqPy.WriteLine "            messagebox.showerror(""Erro ao iniciar"", f""Ocorreu um erro ao abrir o jogo:\n{e}"")"
arqPy.WriteLine "            btn_entrar.config(state=""normal"", text=""Enter the game"")"
arqPy.WriteLine "    threading.Thread(target=rodar_jogo, daemon=True).start()"
arqPy.WriteLine ""
arqPy.WriteLine "app = tk.Tk()"
arqPy.WriteLine "app.title(""David Legacy Launcher"")"
arqPy.WriteLine "app.geometry(""600x400"")"
arqPy.WriteLine "app.configure(bg=""#2c2c2c"")"
arqPy.WriteLine ""
arqPy.WriteLine "titulo = tk.Label(app, text=""David Legacy Launcher"", font=(""Arial"", 18, ""bold""), fg=""white"", bg=""#2c2c2c"")"
arqPy.WriteLine "titulo.pack(pady=20)"
arqPy.WriteLine ""
arqPy.WriteLine "frame_inputs = tk.Frame(app, bg=""#2c2c2c"")"
arqPy.WriteLine "frame_inputs.pack(pady=20)"
arqPy.WriteLine ""
arqPy.WriteLine "lbl_versao = tk.Label(frame_inputs, text=""Versao:"", fg=""white"", bg=""#2c2c2c"", font=(""Arial"", 10))"
arqPy.WriteLine "lbl_versao.grid(row=0, column=0, padx=5, sticky=""w"", pady=15)"
arqPy.WriteLine ""
arqPy.WriteLine "versoes = [""1.8"", ""1.8.8"", ""1.12.2""]"
arqPy.WriteLine "combo_versao = ttk.Combobox(frame_inputs, values=versoes, width=20, font=(""Arial"", 10), state=""readonly"")"
arqPy.WriteLine "combo_versao.grid(row=0, column=1, padx=5, pady=15)"
arqPy.WriteLine "combo_versao.set(""1.8"")"
arqPy.WriteLine ""
arqPy.WriteLine "btn_entrar = tk.Button(app, text=""Enter the game"", font=(""Arial"", 14, ""bold""), bg=""#f1c40f"", fg=""black"", command=iniciar_minecraft_real, relief=""raised"", bd=3)"
arqPy.WriteLine "btn_entrar.pack(pady=20, ipadx=20, ipady=5)"
arqPy.WriteLine ""
arqPy.WriteLine "rodape = tk.Label(app, text=""Pronto para jogar com amigos!"", fg=""#888888"", bg=""#2c2c2c"", font=(""Arial"", 8))"
arqPy.WriteLine "rodape.pack(side=""bottom"", pady=10)"
arqPy.WriteLine ""
arqPy.WriteLine "app.mainloop()"
arqPy.Close

' Cria tambem o iniciador direto para a pessoa abrir o jogo facilmente
Set arqBat = fso.OpenTextFile(fso.BuildPath(destino, "Abrir David Legacy Launcher.bat"), 2, True)
arqBat.WriteLine "@echo off"
arqBat.WriteLine "title David Legacy Launcher"
arqBat.WriteLine "cd /d ""%~dp0"""
arqBat.WriteLine "py -3.15 ""DavidLegacyLaunchcer.py"" || python ""DavidLegacyLaunchcer.py"""
arqBat.WriteLine "if errorlevel 1 pause"
arqBat.Close
On Error GoTo 0

MsgBox "Instalado com sucesso! O Python 3.15 e o David Legacy Launcher foram instalados na pasta permitida do Windows:" & vbCrLf & vbCrLf & destino, vbInformation, "Instalacao Concluida com Sucesso"
shell.Run "explorer.exe """ & destino & """"