"""
AudioEngine — Robust Voice & STT System (SAPI5 Edition)
-------------------------------------------------------
- Uses Whisper large-v3 for accurate English speech recognition.
- Uses direct SAPI5 via win32com for rock-solid Windows TTS.
- Dedicated thread-safe worker queue.
"""

import queue
import re
import threading
import time
from typing import Callable, Optional

import numpy as np
import speech_recognition as sr
from faster_whisper import WhisperModel

# Common Whisper hallucinations
HALLUCINATION_PHRASES = {
    "thank you very much", "thank you", "thanks for watching",
    "please subscribe", "subtitles by", "you", "be", "the", "bye",
    "recap by", "watching"
}


class AudioEngine:
    def __init__(
        self,
        output_callback: Optional[Callable[[str], None]] = None,
        wake_words: Optional[list] = None,
        speech_rate: int = 160,
        stt_model_name: str = "large-v3",
    ):
        self.output_callback = output_callback
        self.stt_running = False
        self._conversation_until = 0.0
        
        # TTS Engine Setup (in dedicated thread)
        self._tts_queue = queue.Queue()
        self._stt_model_name = stt_model_name or "large-v3"
        self._speech_rate = speech_rate
        
        self._tts_thread = threading.Thread(target=self._tts_worker, daemon=True)
        self._tts_thread.start()

        self._wake_words = tuple(
            str(word).strip().lower()
            for word in (wake_words or ("computer", "assistant"))
            if str(word).strip()
        ) or ("computer", "assistant")
        
        self._model = None

        # Command queue: ensures commands never overlap
        self._command_queue: queue.Queue = queue.Queue()
        self._command_worker_thread = threading.Thread(
            target=self._command_worker, daemon=True
        )
        self._command_worker_thread.start()

    def _log(self, text: str) -> None:
        if self.output_callback:
            self.output_callback(text)
        else:
            print(text)

    def activate(self, seconds: int = 60) -> None:
        """Manually open the conversation window for `seconds` seconds."""
        self._conversation_until = time.time() + seconds

    def _tts_worker(self) -> None:
        """
        Dedicated TTS thread using direct SAPI5 (win32com).
        This is much more stable than pyttsx3 on Windows.
        """
        try:
            import win32com.client
            import pythoncom
            
            # COM must be initialized in each thread
            pythoncom.CoInitialize()
            
            speaker = win32com.client.Dispatch("SAPI.SpVoice")
            
            # Select best voice
            voices = speaker.GetVoices()
            target_voice = None
            for i in range(voices.Count):
                v = voices.Item(i)
                name = v.GetDescription().lower()
                if "zira" in name:
                    target_voice = v
                    break
                elif "hazel" in name:
                    target_voice = v
            
            if target_voice:
                speaker.Voice = target_voice
                self._log(f"Agent: Selected voice: {target_voice.GetDescription()}")

            sapi_rate = int((self._speech_rate - 160) / 10)
            speaker.Rate = max(-10, min(10, sapi_rate))
            
            self._log("Agent: TTS Engine (SAPI5) initialized.")
            
            while True:
                text = self._tts_queue.get()
                if text is None: break
                try:
                    speaker.Speak(text)
                except Exception as e:
                    self._log(f"TTS Thread Error: {e}")
                finally:
                    self._tts_queue.task_done()
                    
            pythoncom.CoUninitialize()
        except Exception as e:
            self._log(f"TTS Initialization Error: {e}")
            self._tts_worker_pyttsx3()

    def _tts_worker_pyttsx3(self) -> None:
        try:
            import pyttsx3
            engine = pyttsx3.init()
            engine.setProperty("rate", self._speech_rate)
            while True:
                text = self._tts_queue.get()
                if text is None: break
                try:
                    engine.say(text)
                    engine.runAndWait()
                except Exception:
                    pass
                finally:
                    self._tts_queue.task_done()
        except Exception:
            pass

    def speak(self, text: str) -> None:
        self._log(f"Agent: {text}")
        if not text: return
        self._tts_queue.put(text)

    def _command_worker(self) -> None:
        while True:
            item = self._command_queue.get()
            if item is None: break
            callback, text = item
            try:
                callback(text)
            except Exception as e:
                self._log(f"Command worker error: {e}")
            finally:
                self._command_queue.task_done()

    def _dispatch(self, callback: Callable, text: str) -> None:
        self._command_queue.put((callback, text))

    def _load_model(self):
        if self._model is not None:
            return self._model
        try:
            self._log(f"Agent: Loading STT engine ({self._stt_model_name})...")
            # Try float16 first (better quality), fall back to int8 (lower RAM)
            try:
                self._model = WhisperModel(self._stt_model_name, device="cpu", compute_type="float32")
            except Exception:
                self._log("Agent: float32 not available, falling back to int8...")
                self._model = WhisperModel(self._stt_model_name, device="cpu", compute_type="int8")
            self._log("Agent: STT engine ready.")
            return self._model
        except Exception as error:
            self._log(f"STT Loading Error: {error}")
            return None

    def listen_continuously(self, command_callback: Callable[[str], None]) -> None:
        self.stt_running = True
        model = self._load_model()
        if model is None:
            self.stt_running = False
            return

        recognizer = sr.Recognizer()
        # Use dynamic threshold so it adapts to changing noise levels
        recognizer.energy_threshold = 100
        recognizer.dynamic_energy_threshold = True
        recognizer.dynamic_energy_adjustment_ratio = 1.5
        recognizer.pause_threshold = 0.8

        self._log("Agent: Listening (always on)...")

        while self.stt_running:
            try:
                with sr.Microphone(sample_rate=16000) as source:
                    recognizer.adjust_for_ambient_noise(source, duration=1.0)
                    self._log(f"Agent: Mic calibrated (threshold={recognizer.energy_threshold:.0f})")

                    while self.stt_running:
                        try:
                            audio = recognizer.listen(source, timeout=4, phrase_time_limit=12)
                            
                            audio_data = (
                                np.frombuffer(audio.get_raw_data(), dtype=np.int16)
                                .astype(np.float32) / 32768.0
                            )

                            # Skip very short audio (likely noise clicks)
                            if len(audio_data) < 4800:  # less than 0.3 seconds
                                continue
                            
                            segments, info = model.transcribe(
                                audio_data, 
                                language="en", 
                                beam_size=5, 
                                best_of=3,
                                vad_filter=True,
                                vad_parameters=dict(
                                    min_speech_duration_ms=80,
                                    min_silence_duration_ms=400,
                                    speech_pad_ms=200,
                                ),
                                condition_on_previous_text=False,
                                no_speech_threshold=0.4,
                            )
                            text = " ".join([s.text for s in segments]).strip()

                            if not text or text.lower().strip(",.!") in HALLUCINATION_PHRASES:
                                continue

                            # Always process — no wake word needed
                            self._dispatch(command_callback, text)

                        except sr.WaitTimeoutError:
                            continue
                        except Exception as inner_error:
                            if "-9988" in str(inner_error) or "Stream closed" in str(inner_error):
                                raise inner_error
                            self._log(f"Mic error: {inner_error}")
                            time.sleep(0.5)

            except Exception as outer_error:
                if self.stt_running:
                    self._log(f"Mic connection lost: {outer_error}. Restarting stream...")
                    time.sleep(2)

    def _wake_word_detected(self, text: str) -> bool:
        t = text.lower()
        for wake in self._wake_words:
            # \b matches word boundaries, so it matches exactly "computer" and not "computerized"
            if re.search(rf'\b{re.escape(wake)}\b', t):
                return True
        return False

    def _strip_wake_words(self, text: str) -> str:
        cleaned = text.strip()
        for wake in self._wake_words:
            cleaned = re.sub(rf"^\W*{re.escape(wake)}\W*", "", cleaned, flags=re.IGNORECASE).strip()
        return cleaned

    def stop(self) -> None:
        self.stt_running = False
        self._tts_queue.put(None)
        self._command_queue.put(None)
