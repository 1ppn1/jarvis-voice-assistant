import speech_recognition as sr
import subprocess
import time
import sys
import os
import re
import json
import msvcrt
from typing import Optional

GREEN = '\033[92m'
CYAN = '\033[96m'
YELLOW = '\033[93m'
RED = '\033[91m'
PURPLE = '\033[95m'
RESET = '\033[0m'
BOLD = '\033[1m'


class Jarvis:
    def __init__(self):
        self.recognizer = sr.Recognizer()
        self.mic = sr.Microphone(sample_rate=16000)
        self.mic_source = None
        self.engine = None
        self.running = True
        self.active = False
        self.vosk_model = None
        self.mic_open = True
        self.is_speaking = False
        self.local_mode = False
        self.ollama_model = 'gemma2:2b'
        self.opencode_cmd = None

        self._init_tts()
        self._open_mic()
        self._calibrate_mic()
        self._try_vosk()

        if self.engine:
            self.speak("Jarvis initialized")
        else:
            print(f"{RED}TTS unavailable, text only{RESET}")

    def _try_vosk(self):
        try:
            from vosk import Model
            model_path = os.path.join(os.path.dirname(__file__), 'vosk-model')
            if os.path.isdir(model_path):
                self.vosk_model = Model(model_path)
                print(f"{GREEN}Vosk loaded!{RESET}")
        except ImportError:
            pass

    def _init_tts(self):
        try:
            import win32com.client
            self.engine = win32com.client.Dispatch("SAPI.SpVoice")
            voices = self.engine.GetVoices()
            for v in voices:
                desc = v.GetDescription().lower()
                if any(lang in desc for lang in ['portuguese', 'brazilian', 'português']):
                    self.engine.Voice = v
                    break
            self.engine.Rate = 2
            self.engine.Volume = 100
            print(f"{GREEN}TTS initialized (SAPI)!{RESET}")
        except Exception as e:
            print(f"{RED}TTS error: {e}{RESET}")
            self.engine = None

    def _open_mic(self):
        try:
            self.mic_source = self.mic.__enter__()
            print(f"{GREEN}Microphone opened!{RESET}")
        except Exception as e:
            print(f"{RED}Failed to open microphone: {e}{RESET}")
            self.mic_source = None

    def _close_mic(self):
        self.mic_open = False
        if self.mic_source:
            try:
                self.mic.__exit__(None, None, None)
            except:
                pass
            self.mic_source = None

    def _reopen_mic(self):
        if not self.mic_open:
            return
        if not self.mic_source:
            self._open_mic()

    def _calibrate_mic(self):
        print(f"{YELLOW}Calibrating microphone...{RESET}")
        try:
            self.recognizer.dynamic_energy_threshold = False
            self.recognizer.adjust_for_ambient_noise(self.mic_source, duration=2)
            self.recognizer.energy_threshold = max(self.recognizer.energy_threshold, 300)
            print(f"{GREEN}Microphone calibrated! Threshold: {self.recognizer.energy_threshold:.0f}{RESET}")
        except Exception as e:
            print(f"{RED}Calibration error: {e}{RESET}")
            self.recognizer.energy_threshold = 300

    def _clean_speech_text(self, text: str) -> str:
        text = re.sub(r'[`*_#\[\](){}]', '', text)
        text = re.sub(r'\s+', ' ', text)
        text = re.sub(r'^[>\s]+', '', text, flags=re.MULTILINE)
        return text.strip()

    def speak(self, text: str):
        if not text:
            return
        clean = self._clean_speech_text(text)
        if not clean:
            return
        print(f"\n{CYAN}Jarvis: {clean}{RESET}\n")
        if self.engine:
            try:
                self.is_speaking = True
                self.engine.Speak(clean, 1)
                while self.engine.Status.RunningState == 1:
                    time.sleep(0.05)
            except Exception as e:
                print(f"{RED}TTS error: {e}{RESET}")
            finally:
                self.is_speaking = False

    def _key_pressed(self) -> Optional[str]:
        if msvcrt.kbhit():
            return msvcrt.getch().decode('utf-8', errors='ignore')
        return None

    def _recognize(self, audio) -> Optional[str]:
        if not self.local_mode:
            try:
                return self.recognizer.recognize_google(audio, language='pt-BR').lower().strip()
            except:
                pass
        if self.vosk_model:
            try:
                from vosk import KaldiRecognizer
                rec = KaldiRecognizer(self.vosk_model, 16000)
                rec.AcceptWaveform(audio.get_raw_data())
                res = json.loads(rec.Result())
                text = res.get('text', '').strip().lower()
                if text and len(text) > 1:
                    return text
            except:
                pass
        return None

    def listen_phrase(self, timeout=3, phrase_limit=5) -> Optional[str]:
        self._reopen_mic()
        if not self.mic_source:
            return None
        try:
            audio = self.recognizer.listen(self.mic_source, timeout=timeout, phrase_time_limit=phrase_limit)
            return self.recognizer.recognize_google(audio, language='pt-BR').lower().strip()
        except (sr.WaitTimeoutError, sr.UnknownValueError, sr.RequestError):
            return None

    def listen_continuous(self, max_duration=60) -> Optional[str]:
        self._reopen_mic()
        if not self.mic_source:
            return None

        mode_label = "LOCAL" if self.local_mode else "ONLINE"
        print(f"{GREEN}[{mode_label}] Listening... (SPACE=pause  L=local  O=online){RESET}")
        parts = []
        last_speech = time.time()
        start = time.time()

        while self.mic_open and time.time() - start < max_duration:
            if parts and (time.time() - last_speech) > 2.0:
                break

            key = self._key_pressed()
            if key == ' ':
                print(f"\n{YELLOW}Microphone paused{RESET}")
                self._close_mic()
                break
            if key and key.lower() == 'l':
                self.local_mode = True
                self._pick_ollama_model()
                print(f"{GREEN}Local mode active with {self.ollama_model}{RESET}")
                return None
            if key and key.lower() == 'o':
                self.local_mode = False
                print(f"{GREEN}Online mode active{RESET}")
                return None

            try:
                audio = self.recognizer.listen(self.mic_source, timeout=0.5, phrase_time_limit=10)
                text = self._recognize(audio)
                if text:
                    parts.append(text)
                    sys.stdout.write(f"{BOLD}{text}{RESET} ")
                    sys.stdout.flush()
                    last_speech = time.time()
            except sr.WaitTimeoutError:
                continue
            except (sr.UnknownValueError, sr.RequestError):
                continue
            except Exception:
                continue

        if parts:
            print()
            return " ".join(parts)
        return None

    def _start_ollama(self):
        print(f"{YELLOW}Starting Ollama...{RESET}")
        try:
            subprocess.Popen(['ollama', 'serve'], creationflags=subprocess.CREATE_NO_WINDOW)
            for i in range(15):
                time.sleep(1)
                try:
                    r = subprocess.run(['ollama', 'list'], capture_output=True, timeout=5)
                    if r.returncode == 0:
                        print(f"{GREEN}Ollama started!{RESET}")
                        return True
                except:
                    pass
            print(f"{RED}Ollama failed to start on time.{RESET}")
            return False
        except FileNotFoundError:
            print(f"{RED}Ollama not found. Download from https://ollama.com{RESET}")
            return False

    def _list_ollama_models(self):
        try:
            r = subprocess.run(['ollama', 'list'], capture_output=True, text=True, timeout=10)
            if r.returncode != 0:
                err = r.stderr.strip()
                if any(w in err.lower() for w in ['refused', 'connect', 'conect']):
                    if self._start_ollama():
                        return self._list_ollama_models()
                print(f"{YELLOW}Ollama: {err}{RESET}")
                return []
            lines = r.stdout.strip().split('\n')
            models = []
            for line in lines[1:]:
                parts = line.strip().split()
                if parts and parts[0] not in ('NAME', ''):
                    models.append(parts[0])
            return models
        except FileNotFoundError:
            print(f"{RED}Ollama not installed. Download from https://ollama.com{RESET}")
            return []
        except Exception as e:
            print(f"{YELLOW}Error listing models: {e}{RESET}")
            return []

    def _pick_ollama_model(self):
        models = self._list_ollama_models()

        if models:
            print(f"\n{CYAN}Your Ollama models:{RESET}")
            for i, m in enumerate(models, 1):
                sel = ' *' if m == self.ollama_model else ''
                print(f"  {CYAN}[{i}]{RESET} {m}{sel}")
            print(f"  {CYAN}[0]{RESET} type model name manually")
        else:
            print(f"\n{YELLOW}Could not list models.{RESET}")

        print(f"{YELLOW}Current model: {self.ollama_model}{RESET}")
        print(f"{YELLOW}Enter number, model name, or Enter to keep:{RESET} ", end='')
        try:
            choice = input().strip()
            if not choice:
                return
            if choice == '0':
                print(f"{YELLOW}Model name:{RESET} ", end='')
                name = input().strip()
                if name:
                    self.ollama_model = name
            elif models:
                try:
                    idx = int(choice) - 1
                    if 0 <= idx < len(models):
                        self.ollama_model = models[idx]
                    else:
                        self.ollama_model = choice
                except ValueError:
                    self.ollama_model = choice
            else:
                self.ollama_model = choice
        except (ValueError, IndexError):
            pass

    def query_ollama(self, query: str) -> Optional[str]:
        try:
            r = subprocess.run(
                ['ollama', 'run', self.ollama_model, query],
                capture_output=True, text=True, timeout=180,
                encoding='utf-8', errors='replace'
            )
            output = r.stdout or r.stderr or ''
            output = re.sub(r'\033\[[0-9;]*m', '', output)
            return output.strip() or None
        except FileNotFoundError:
            return "Ollama not found. Install from https://ollama.com"
        except subprocess.TimeoutExpired:
            return "Ollama took too long to respond."
        except Exception as e:
            return f"Ollama error: {e}"

    def _find_opencode(self):
        npm_path = os.path.join(os.environ.get('APPDATA', ''), 'npm', 'opencode.cmd')
        if os.path.isfile(npm_path):
            return npm_path
        for cmd in ['opencode', 'opencode.cmd']:
            try:
                subprocess.run([cmd, '--version'], capture_output=True, timeout=5)
                return cmd
            except:
                continue
        return None

    def _clean_response(self, text: str) -> str:
        text = re.sub(r'\033\[[0-9;]*m', '', text)
        lines = [l.strip() for l in text.split('\n') if l.strip() and not l.startswith('>')]
        return '\n'.join(lines).strip()

    def query_opencode(self, query: str) -> Optional[str]:
        if not self.opencode_cmd:
            return None
        try:
            r = subprocess.run(
                [self.opencode_cmd, 'run', query],
                capture_output=True, text=True, timeout=180,
                encoding='utf-8', errors='replace'
            )
            output = self._clean_response(r.stdout or r.stderr or '')
            return output or None
        except FileNotFoundError:
            return "opencode is not installed."
        except subprocess.TimeoutExpired:
            return "opencode took too long to respond."
        except Exception as e:
            return f"Error: {e}"

    def wait_for_wake_word(self):
        self._reopen_mic()
        print(f"\n{PURPLE}Waiting for 'Hey Jarvis' or 'Oi Jarvis'...{RESET}")
        while self.running:
            text = self.listen_phrase(timeout=2, phrase_limit=3)
            if text:
                print(f"  (heard: {text})")
                if any(w in text for w in ['hey jarvis', 'oi jarvis', 'ei jarvis', 'jarvis']):
                    print(f"{GREEN}Activated!{RESET}")
                    return True
        return False

    def activate(self):
        self.opencode_cmd = self._find_opencode()
        if not self.local_mode and not self.opencode_cmd:
            print(f"{YELLOW}opencode not found. Press L for local Ollama mode.{RESET}")

        self.mic_open = True
        self._reopen_mic()
        self.active = True

        self.speak("Hello, Pedro")
        print(f"\n{CYAN}{'='*50}{RESET}")
        print(f"{CYAN}  JARVIS ACTIVE{RESET}")
        print(f"{CYAN}  L = local mode (Ollama)  O = online (opencode){RESET}")
        print(f"{CYAN}  SPACE = pause microphone{RESET}")
        print(f"{CYAN}  'Goodbye Jarvis' = deactivate{RESET}")
        print(f"{CYAN}{'='*50}{RESET}\n")

        while self.active and self.running:
            text = self.listen_continuous(max_duration=60)
            if text is None:
                continue

            print(f"\n{YELLOW}You: {text}{RESET}")

            if any(w in text for w in ['goodbye jarvis', 'bye jarvis', 'shutdown jarvis', 'tchau jarvis', 'ate logo jarvis']):
                self.deactivate()
                return

            if self.local_mode:
                print(f"{CYAN}Querying {self.ollama_model}...{RESET}")
                response = self.query_ollama(text)
            else:
                if not self.opencode_cmd:
                    self.speak("opencode not available. Press L for local mode.")
                    continue
                print(f"{CYAN}Querying opencode...{RESET}")
                response = self.query_opencode(text)

            if response:
                self.speak(response)
            else:
                self.speak("No response received.")

    def deactivate(self):
        self.active = False
        self.mic_open = True
        self._reopen_mic()
        self.speak("Goodbye, Pedro")
        print(f"\n{PURPLE}Back to listening for wake word...{RESET}")

    def run(self):
        print(f"\n{CYAN}Jarvis ready!{RESET}")
        print(f"{YELLOW}Say 'Hey Jarvis' or 'Oi Jarvis' to activate{RESET}")
        print(f"{YELLOW}L = local mode (Ollama) | O = online (opencode){RESET}")
        print(f"{YELLOW}SPACE = pause microphone{RESET}")
        print(f"{RED}Ctrl+C to quit{RESET}\n")

        while self.running:
            try:
                if self.wait_for_wake_word():
                    self.activate()
            except KeyboardInterrupt:
                break
            except Exception as e:
                print(f"{RED}Error: {e}{RESET}")
                time.sleep(1)

        self._close_mic()
        print(f"\n{CYAN}Jarvis stopped.{RESET}")


if __name__ == '__main__':
    try:
        Jarvis().run()
    except KeyboardInterrupt:
        print(f"\n{YELLOW}Jarvis stopped by user.{RESET}")
    except Exception as e:
        print(f"{RED}Fatal error: {e}{RESET}")
        sys.exit(1)
