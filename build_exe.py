import os
import sys
import subprocess
from pathlib import Path

def build():
    print("Iniciando processo de build do PyInstaller...")
    
    app_dir = Path(__file__).parent
    main_script = app_dir / "app_native.py"
    
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--name", "Board Meeting App",
        "--onedir",
        "--noconsole",
        "--clean",
        "--noconfirm",
        "--workpath", str(app_dir / "build2"),
        "--distpath", str(app_dir / "dist2"),
        
        # Coleta de dependências leves do novo motor C++
        "--collect-all", "faster_whisper",
        "--collect-all", "ctranslate2",
        "--collect-all", "customtkinter",
        "--collect-all", "networkx",
        
        # Coleta de DLLs CUDA do pip (~1.5 GB) para habilitar GPU standalone
        "--collect-all", "nvidia.cublas",
        "--collect-all", "nvidia.cudnn",
        "--collect-all", "nvidia.cuda_nvrtc",
        
        # Imports ocultos que o PyInstaller pode perder
        "--hidden-import", "google.generativeai",
        "--hidden-import", "wordcloud",
        
        # Inclui dependências locais
        "--add-data", f"{app_dir / 'pipeline.py'};.",
        
        # Script principal do novo app nativo
        str(main_script)
    ]
    
    print(f"Comando PyInstaller: {' '.join(cmd)}")
    result = subprocess.run(cmd, cwd=str(app_dir))
    
    if result.returncode == 0:
        print("Build finalizado com sucesso! Procure o executável na pasta 'dist2/Board Meeting App'.")
    else:
        print("Erro durante o build.")

if __name__ == "__main__":
    build()
