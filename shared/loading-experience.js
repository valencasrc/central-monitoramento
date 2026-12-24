"use strict";

(function () {
  const messages = [
    "A leitura do Excel acontece neste navegador.",
    "Conferindo os dados das abas selecionadas.",
    "Aguarde a conclusão da análise antes de fechar a página.",
    "Preparando os resultados.",
  ];

  const MESSAGE_INTERVAL_MS = 7000;
  const MAX_MESSAGES_PER_RUN = 4;
  let timer = null;
  let lastMessageIndex = -1;
  let messagesShownThisRun = 0;

  function byId(id) {
    return document.getElementById(id);
  }

  function setHint(text) {
    const el = byId("loadingHint");
    if (el) el.textContent = text;
  }

  function chooseMessage() {
    if (!messages.length || messagesShownThisRun >= MAX_MESSAGES_PER_RUN) return;
    let nextIndex = 0;
    if (messages.length > 1) {
      do {
        nextIndex = Math.floor(Math.random() * messages.length);
      } while (nextIndex === lastMessageIndex);
    }
    lastMessageIndex = nextIndex;
    messagesShownThisRun += 1;
    setHint(messages[nextIndex]);
    if (messagesShownThisRun >= MAX_MESSAGES_PER_RUN) stop();
  }

  function stop() {
    if (timer) clearInterval(timer);
    timer = null;
  }

  function start() {
    stop();
    lastMessageIndex = -1;
    messagesShownThisRun = 0;
    chooseMessage();
    if (messagesShownThisRun < MAX_MESSAGES_PER_RUN) {
      timer = setInterval(chooseMessage, MESSAGE_INTERVAL_MS);
    }
  }

  function success(message = "Análise concluída.") {
    stop();
    setHint(message);
  }

  window.CMLoadingExperience = Object.freeze({ start, stop, success });
})();
