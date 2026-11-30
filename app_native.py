import os
import sys
import threading
import multiprocessing
import time
from pathlib import Path
import customtkinter as ctk
from customtkinter import filedialog

# Imports do pipeline original
import pipeline
try:
    import ctranslate2
    CUDA_DISPONIVEL = bool(ctranslate2.get_cuda_device_count())
    GPU_NOME = "GPU (CUDA)" if CUDA_DISPONIVEL else None
except Exception:
    CUDA_DISPONIVEL = False
    GPU_NOME = None

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

class PrintRedirector:
    """Redireciona o stdout para a caixa de texto da GUI de forma thread-safe."""
    def __init__(self, textbox):
        self.textbox = textbox
        self.original_stdout = sys.stdout

    def write(self, text):
        # Apenas as GUIs podem atualizar widgets, então agendamos na thread principal
        if text.strip() or text == "\n":
            self.textbox.after(0, self._append_text, text)
        
        try:
            self.original_stdout.write(text)
            self.original_stdout.flush()
        except UnicodeEncodeError:
            try:
                # Fallback to ascii/replace for windows cmd prompt if it uses cp1252
                safe_text = text.encode("ascii", "replace").decode("ascii")
                self.original_stdout.write(safe_text)
                self.original_stdout.flush()
            except Exception:
                pass
        except Exception:
            pass

    def _append_text(self, text):
        self.textbox.configure(state="normal")
        self.textbox.insert(ctk.END, text)
        self.textbox.see(ctk.END)
        self.textbox.configure(state="disabled")

    def flush(self):
        try:
            if self.original_stdout:
                self.original_stdout.flush()
        except Exception:
            pass

class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.is_running = False
        self.start_time = 0
        
        self.title("Board Meeting App")
        self.geometry("900x700")
        self.minsize(800, 600)
        
        # Grid layout: 2 colunas
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        
        # --- FRAME LATERAL (Configurações) ---
        self.sidebar_frame = ctk.CTkFrame(self, width=280, corner_radius=0)
        self.sidebar_frame.grid(row=0, column=0, sticky="nsew")
        self.sidebar_frame.grid_rowconfigure(13, weight=1)
        
        self.logo_label = ctk.CTkLabel(self.sidebar_frame, text="Board Meeting App", font=ctk.CTkFont(size=20, weight="bold"))
        self.logo_label.grid(row=0, column=0, padx=20, pady=(20, 10))
        
        # GPU Status
        if CUDA_DISPONIVEL:
            gpu_texto = f"✅ Acelerado por GPU\n{GPU_NOME}"
            gpu_cor = "green"
        else:
            gpu_texto = "⚡ Rodando na CPU\n(Placa de vídeo não detectada)"
            gpu_cor = "orange"
            
        self.gpu_label = ctk.CTkLabel(self.sidebar_frame, text=gpu_texto, text_color=gpu_cor)
        self.gpu_label.grid(row=1, column=0, padx=20, pady=10)
        
        # Whisper Model Selection
        self.whisper_label = ctk.CTkLabel(self.sidebar_frame, text="Modelo de Transcrição:", anchor="w")
        self.whisper_label.grid(row=2, column=0, padx=20, pady=(20, 0), sticky="w")
        
        self.whisper_var = ctk.StringVar(value="tiny")
        self.whisper_menu = ctk.CTkOptionMenu(self.sidebar_frame, values=["tiny", "base", "small", "medium"], variable=self.whisper_var)
        self.whisper_menu.grid(row=3, column=0, padx=20, pady=(10, 10))
        
        # Max Workers
        self.workers_label = ctk.CTkLabel(self.sidebar_frame, text="Arquivos em Paralelo:", anchor="w")
        self.workers_label.grid(row=4, column=0, padx=20, pady=(10, 0), sticky="w")
        
        self.workers_var = ctk.IntVar(value=1)
        self.workers_menu = ctk.CTkOptionMenu(self.sidebar_frame, values=["1", "2", "3", "4"], variable=ctk.StringVar(value="1"), command=self.set_workers)
        self.workers_menu.grid(row=5, column=0, padx=20, pady=(10, 10))
        
        # Pastas de Áudio e Saída
        self.audio_label = ctk.CTkLabel(self.sidebar_frame, text="Pasta de Áudios:", anchor="w")
        self.audio_label.grid(row=6, column=0, padx=20, pady=(15, 0), sticky="w")
        
        self.audio_frame = ctk.CTkFrame(self.sidebar_frame, fg_color="transparent")
        self.audio_frame.grid(row=7, column=0, padx=20, pady=(5, 5), sticky="ew")
        self.audio_var = ctk.StringVar(value=str(pipeline.AUDIO_DIR))
        self.audio_entry = ctk.CTkEntry(self.audio_frame, textvariable=self.audio_var, width=150)
        self.audio_entry.pack(side="left", fill="x", expand=True)
        self.audio_btn = ctk.CTkButton(self.audio_frame, text="📂", width=30, command=self.select_audio_dir)
        self.audio_btn.pack(side="right", padx=(5, 0))

        self.output_label = ctk.CTkLabel(self.sidebar_frame, text="Pasta de Saída:", anchor="w")
        self.output_label.grid(row=8, column=0, padx=20, pady=(10, 0), sticky="w")
        
        self.output_frame = ctk.CTkFrame(self.sidebar_frame, fg_color="transparent")
        self.output_frame.grid(row=9, column=0, padx=20, pady=(5, 10), sticky="ew")
        self.output_var = ctk.StringVar(value=str(pipeline.OUTPUT_DIR))
        self.output_entry = ctk.CTkEntry(self.output_frame, textvariable=self.output_var, width=150)
        self.output_entry.pack(side="left", fill="x", expand=True)
        self.output_btn = ctk.CTkButton(self.output_frame, text="📂", width=30, command=self.select_output_dir)
        self.output_btn.pack(side="right", padx=(5, 0))

        # Chave da API do Gemini
        self.api_label = ctk.CTkLabel(self.sidebar_frame, text="Chave Gemini (API Key):", anchor="w")
        self.api_label.grid(row=10, column=0, padx=20, pady=(10, 0), sticky="w")
        
        # Tentamos carregar do ambiente caso o usuário tenha setado nas variáveis
        default_api = os.environ.get("GEMINI_API_KEY", "")
        self.api_var = ctk.StringVar(value=default_api)
        self.api_entry = ctk.CTkEntry(self.sidebar_frame, textvariable=self.api_var, width=190, show="*")
        self.api_entry.grid(row=11, column=0, padx=20, pady=(5, 10), sticky="ew")

        # Iniciar Botão
        self.start_button = ctk.CTkButton(self.sidebar_frame, text="▶ Iniciar Pipeline", command=self.start_pipeline_thread, height=40, font=ctk.CTkFont(weight="bold"))
        self.start_button.grid(row=12, column=0, padx=20, pady=20)
        
        # --- FRAME PRINCIPAL ---
        self.main_frame = ctk.CTkFrame(self)
        self.main_frame.grid(row=0, column=1, sticky="nsew", padx=20, pady=20)
        self.main_frame.grid_rowconfigure(2, weight=1)
        self.main_frame.grid_columnconfigure(0, weight=1)
        
        self.header_frame = ctk.CTkFrame(self.main_frame, fg_color="transparent")
        self.header_frame.grid(row=0, column=0, padx=20, pady=(20, 10), sticky="ew")
        
        self.title_label = ctk.CTkLabel(self.header_frame, text="Console de Execução", font=ctk.CTkFont(size=24, weight="bold"))
        self.title_label.pack(side="left")
        
        self.timer_label = ctk.CTkLabel(self.header_frame, text="⏱ 00:00", font=ctk.CTkFont(size=20, weight="bold"), text_color="#4AD8C8")
        self.timer_label.pack(side="right")
        
        self.desc_label = ctk.CTkLabel(self.main_frame, text="Acompanhe o processamento de áudios, transcrição e geração da apresentação.", text_color="gray")
        self.desc_label.grid(row=1, column=0, padx=20, pady=(0, 20), sticky="w")
        
        # Log Console
        self.log_textbox = ctk.CTkTextbox(self.main_frame, state="disabled", font=("Consolas", 12))
        self.log_textbox.grid(row=2, column=0, sticky="nsew", padx=20, pady=(0, 20))
        
        # Redireciona stdout e stderr
        sys.stdout = PrintRedirector(self.log_textbox)
        sys.stderr = sys.stdout

    def set_workers(self, value):
        self.workers_var.set(int(value))

    def select_audio_dir(self):
        dir_path = filedialog.askdirectory(initialdir=self.audio_var.get(), title="Selecione a pasta de Áudios")
        if dir_path:
            self.audio_var.set(dir_path)

    def select_output_dir(self):
        dir_path = filedialog.askdirectory(initialdir=self.output_var.get(), title="Selecione a pasta de Saída")
        if dir_path:
            self.output_var.set(dir_path)

    def start_pipeline_thread(self):
        # Desativa o botão para evitar múltiplos cliques
        self.start_button.configure(state="disabled", text="Processando...")
        self.log_textbox.configure(state="normal")
        self.log_textbox.delete("0.0", "end")
        self.log_textbox.configure(state="disabled")
        
        # Inicia o cronômetro
        self.is_running = True
        self.start_time = time.time()
        self.update_timer()
        
        # Inicia pipeline numa thread separada
        t = threading.Thread(target=self.run_pipeline)
        t.daemon = True
        t.start()

    def update_timer(self):
        if self.is_running:
            elapsed = int(time.time() - self.start_time)
            mins, secs = divmod(elapsed, 60)
            self.timer_label.configure(text=f"⏱ {mins:02d}:{secs:02d}")
            self.after(1000, self.update_timer)

    def run_pipeline(self):
        try:
            print("🚀 Iniciando pipeline...\n")
            print(f"Modelo selecionado: {self.whisper_var.get()}")
            print(f"Arquivos paralelos: {self.workers_var.get()}")
            print(f"Dispositivo: {'GPU (CUDA)' if CUDA_DISPONIVEL else 'CPU'}")
            print("-" * 50)
            
            # Executa
            pipeline.run_pipeline(
                audio_dir=Path(self.audio_var.get()),
                output_dir=Path(self.output_var.get()),
                whisper_model=self.whisper_var.get(),
                max_workers=self.workers_var.get(),
                gemini_api_key=self.api_var.get().strip() or pipeline.GEMINI_API_KEY,
                gemini_model=pipeline.GEMINI_MODEL,
                device="cuda" if CUDA_DISPONIVEL else "cpu",
            )
            
            print("\n🎉 Processo finalizado com sucesso!")
            
        except Exception as e:
            import traceback
            print(f"\n❌ Erro crítico: {e}")
            traceback.print_exc()
        finally:
            self.is_running = False
            # Reativa botão via thread principal
            self.after(0, self.reset_button)

    def reset_button(self):
        self.start_button.configure(state="normal", text="▶ Iniciar Pipeline")

if __name__ == "__main__":
    multiprocessing.freeze_support()
    app = App()
    app.mainloop()
