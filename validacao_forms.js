function aoEnviarFormulario(e) {
  // 1. Mapeamento das Colunas (Baseado no seu ficheiro)
  var linha = e.values;
  var emailDT     = linha[1];
  var tipoReuniao = linha[2]; // Coluna C: "Reunião"
  var nrReuniao   = linha[5]; // Coluna F: "Número da Reunião"
  var anoEscolar  = linha[6] || ""; 
  var letraTurma  = linha[7] || ""; 
  var urlFicheiro = linha[8]; 

  // 2. ID da Pasta de Destino
  var pastaID = "1iatKj3IsfpZFujlJnTHrwVcTFxB61U44"; 
  var pasta   = DriveApp.getFolderById(pastaID);

  try {
    // Validação: se não houver ficheiro, interrompe o script
    if (!urlFicheiro || urlFicheiro === "") return;

    // 3. Normalização dos Números (Adicionar o zero à esquerda)
    
    // Extrai apenas os números do Ano (ex: "9º" vira "9")
    var apenasNumeroAno = anoEscolar.replace(/\D/g, ""); 
    var anoFormatado = apenasNumeroAno ? apenasNumeroAno.padStart(2, '0') : "00";
    
    // Formata o Número da Reunião (ex: "1" -> "01")
    var nrReuniaoFormatado = nrReuniao ? nrReuniao.toString().padStart(2, '0') : "00";

    // 4. Lógica do Prefixo para Encarregados de Educação
    var prefixo = "";
    if (tipoReuniao === "Reunião EncEdu") {
      prefixo = "ee";
    }

    // 5. Definir Nome Normalizado: ee09A_04 ou 09A_04
    var novoNome = prefixo + anoFormatado + letraTurma.trim().toUpperCase() + "_" + nrReuniaoFormatado;
    
    // 6. Processar o Ficheiro no Drive
    // Extrai o ID do ficheiro de forma segura do URL
    var ficheiroID = urlFicheiro.match(/[\w_-]{25,}/)[0];
    var ficheiroOriginal = DriveApp.getFileById(ficheiroID);
    
    // Criar cópia renomeada na pasta de destino definida em pastaID
    var copiaParaPasta = ficheiroOriginal.makeCopy(novoNome, pasta);
    var linkNovoFicheiro = copiaParaPasta.getUrl();

    // 7. Escrever o link do novo ficheiro na Folha de Cálculo (Coluna J = 10)
    var folha = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var linhaAtual = e.range.getRow();
    folha.getRange(linhaAtual, 10).setValue(linkNovoFicheiro);

    // 8. Enviar o Email com o anexo renomeado
    var assunto = "Ata de Reunião - Recebida" + novoNome;
    var corpo   = "Olá,\n\nSegue em anexo a ata da reunião da turma " + anoFormatado + letraTurma + ".\n" +
                  "Tipo: " + tipoReuniao + "\n" +
                  "O ficheiro foi guardado como: " + novoNome;

    MailApp.sendEmail({
      to: emailDT,
      subject: assunto,
      body: corpo,
      attachments: [copiaParaPasta.getAs(MimeType.PDF)]
    });

  } catch (erro) {
    console.log("Erro no processamento: " + erro.toString());
  }
}