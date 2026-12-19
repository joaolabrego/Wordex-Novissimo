# Wordex v463 — homologação do licenciamento

## Instalação segura para testes

1. **Mantenha a instalação v462 em uma pasta separada.** Extraia este ZIP em uma nova pasta.
2. Execute `WORDEX_Servidor_CSharp\Publicar-CSharp.bat` em uma máquina com SDK .NET 10. O projeto usa o pacote Microsoft System.Management 10.0.0, também usado pelo emissor.
3. No seu gerenciador de licenças existente, com o **banco e as chaves originais**, emita uma licença temporária v1 ou pessoal para a máquina de teste. Não inicialize um novo emissor com novas chaves para servir a este binário. Nenhuma licença real foi incluída neste ZIP.
4. Execute `WORDEX_Servidor_CSharp\Iniciar-IA-CSharp.bat --sem-ia`. Abra http://127.0.0.1:8765/wordex.html (encerre antes o servidor antigo que ocupa essa porta).
5. Sem licença, a API inicia e a interface exibe o aviso de aquisição. Em Ajuda → Sobre → Licenciamento, cole a chave ou copie o `license.txt` emitido para a pasta do executável **Wordex.Server.exe** (`server-csharp\bin\publish`). Uma instalação aceita é salva nessa mesma pasta. Não é necessário reiniciar a API.
6. Confirme a ativação, execute `Testar-CSharp.bat`, abra um relatório e gere PDF. Teste também com IA e com Report embarcado.

## Regras

- A API lê a licença a cada nova chamada protegida. A expiração é inclusiva e usa a data local. A temporária (UUID LIBERADO) não precisa de SMBIOS. Pessoal, primeira e adicional exigem o UUID da máquina real por WMI, conforme o contrato do emissor.
- RSA-PSS SHA-256, AES-256-GCM, formato WXLIC1, versão textual esperada fixa v1. A solicitação é WXREQ1 e representa o UUID normalizado. As regras de família e sequência permanecem no emissor.
- IA, histórico e geração de PDF pela API ficam bloqueados se a licença estiver ausente, expirada ou inválida. Estado e instalação continuam disponíveis sob os controles Host/Origin/CORS/token já existentes.
- O editor não apaga ou modifica os arquivos por causa da licença. Edição local não é bloqueada. A geração de PDF na v463 (inclusive embarcada) exige validação positiva nesta sessão; o fallback JavaScript só funciona após essa confirmação e nunca se a última licença reconhecida estiver inválida/expirada. Uma nova sessão sem API não tem confirmação. Um ResultPage já exportado e independente continua autônomo, assim como arquivos antigos: não se modifica retroativamente o conteúdo já distribuído.
- A interface usa a mensagem de aquisição com joaolabrego@gmail.com (e-mail/Pix), código copiável, R$ 300 primeira licença e R$ 100 adicionais. Pagamentos e emissão continuam manuais.
- Uma chave rejeitada não substitui uma chave existente. O material verificador é incorporado ao binário como recurso; não é lido de arquivo externo durante a execução. Para trocar a versão esperada ou o material, é necessário recompilar.

## Segurança da distribuição

O ZIP é o projeto-fonte completo para desenvolvimento do autor, não um pacote comercial final. Distribua somente o cliente e a API publicada, sem Wordex-License-Manager, sem issuer.keys e sem licenses.db. O material verificador contém a chave pública RSA e a chave AES compartilhada, mas não contém a chave privada de assinatura. Nunca distribua a chave privada nem o banco do emissor. A validação offline, como toda proteção executada na máquina do usuário, não torna o produto inviolável contra alteração do próprio executável/HTML, do relógio ou da máquina.

## Testes

- Execute `testes\licenciamento\Executar.bat`: teste C# isolado, com par de chaves de teste gerado em memória, para ausência, expiração inclusiva, quatro modalidades, WMI indisponível (simulado), assinatura adulterada, versão divergente, máquina diferente e preservação da licença anterior.
- Execute `node testes/licenciamento/Testar-Interface.mjs` se tiver Node.js **para os testes de desenvolvimento apenas**; a API não usa Node. O teste executa as funções JavaScript reais da v463 com DOM/HTTP simulados e verifica bloqueio, ativação, fallback e expiração.
- A interface passou nesses testes simulados (11 verificações) e os scripts inline passaram na checagem sintática. Material RSA 3072/AES 256 conferido; ZIP validado.
- **Pendente:** o ambiente de desenvolvimento não disponibilizou o SDK .NET ou o Chromium funcional. A compilação dos fontes C#, os testes C# e HTTP reais, WMI/SMBIOS, a instalação real, integração com o navegador e a geração de PDF real ainda devem ser homologados no Windows antes de qualquer distribuição.
- O ZIP v462 original não continha js/service-worker.js. Não foi inventado um substituto na revisão de licenciamento.

