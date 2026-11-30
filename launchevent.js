/*
 * Acompanhar E-mail (ArtData) - evento "ao enviar".
 * Se o e-mail ainda não tem a escolha gravada, segura o envio e mostra o aviso:
 *   - "Acompanhar"          -> abre o painel para escolher cobrar/lembrar e o prazo;
 *   - "Enviar mesmo assim"  -> desconsiderar: o e-mail sai sem acompanhamento.
 * Se já tem a escolha (feita no painel), deixa enviar.
 * Qualquer erro deixa o e-mail sair: o suplemento nunca pode travar o envio.
 */
var PROPRIEDADE = "acompanhar";

function onMessageSendHandler(event) {
  try {
    Office.context.mailbox.item.loadCustomPropertiesAsync(function (r) {
      if (r.status !== Office.AsyncResultStatus.Succeeded) {
        event.completed({ allowEvent: true });
        return;
      }
      if (r.value.get(PROPRIEDADE)) {
        event.completed({ allowEvent: true });
        return;
      }
      event.completed({
        allowEvent: false,
        errorMessage:
          "Quer acompanhar este e-mail? Clique em \"Acompanhar\" para escolher entre cobrar a pessoa " +
          "ou ser lembrado(a), e daqui a quanto tempo. Para enviar sem acompanhamento " +
          "(desconsiderar), clique em \"Enviar mesmo assim\".",
        cancelLabel: "Acompanhar",
        commandId: "msgComposeOpenPaneButton",
        sendModeOverride: Office.MailboxEnums.SendModeOverride.PromptUser
      });
    });
  } catch (e) {
    event.completed({ allowEvent: true });
  }
}

Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
