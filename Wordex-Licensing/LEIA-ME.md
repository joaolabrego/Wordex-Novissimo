# WORDEX — Controle de Licenças

Aplicativo privativo em C# Windows Forms / .NET 10. Não altera o Wordex v462.

## Publicar e iniciar
1. Extraia os arquivos em uma pasta particular (não dentro da distribuição Wordex).
2. Use Visual Studio 2026 com o SDK .NET 10, ou execute Publicar.bat. Na primeira compilação será necessário restaurar os pacotes NuGet.
3. Abra bin\publish\Wordex.LicenseManager.exe. O diretório precisa ser gravável.
4. O programa criará automaticamente licenses.db e issuer.keys na pasta do executável.

Inicialmente o banco recebe v1 e três parâmetros numéricos: MaxAdditionalLicenses = 5 (valor de exemplo configurável), FirstLicensePrice = 300, AdditionalLicensePrice = 100. A interface somente altera Value. Novos parâmetros são inseridos externamente via SQLite; Name e Type não são editáveis por esta interface.

## Uso
- Temporária: informe a data inclusiva; UUID LIBERADO. 
- Primeira: cole a identificação WXREQ1.<base64url>, confira o preço e confirme o Pix.
- Adicional: cole a identificação da nova máquina e a última licença comercial da família, confira o preço e confirme o Pix.
- Perpétua pessoal: gera exclusivamente para a UUID SMBIOS da máquina em que o emissor está executando.
- Consulte e reemita uma licença existente sem nova cobrança, usando a versão vigente.
- Após gerar/reemitir, copie a chave ou salve license.txt. A emissão comercial é registrada antes de apresentar a chave. Se perder o arquivo, reemita.
- Versões são únicas e textuais, até 25 caracteres. A de maior Id é vigente. Após qualquer emissão na versão, ela não pode ser modificada ou excluída.
- O mesmo UUID comercial não pode ser cadastrado mais de uma vez.
- O aplicativo não consulta Pix; a confirmação é responsabilidade do operador.

## Integração futura
LicenseContract.cs contém o contrato de solicitação, emissão e validação. A API ainda não foi alterada. Na futura integração, ela deverá incorporar no binário o material exportado em Ferramentas e a versão esperada; não deverá confiar em um arquivo de material do verificador fornecido pelo cliente. A API gerará a solicitação com EncodeRequest(UUID SMBIOS), lerá license.txt na pasta do seu executável e utilizará ValidateForMachine com a data local. A interface Wordex deverá receber o estado da licença, bloquear os serviços quando inválida e mostrar o aviso da licença temporária/diálogo de aquisição acordados.

As chaves de identificação são codificadas, não autenticam a identidade ou pagamento de um cliente. As licenças são cifradas com AES-256-GCM e assinadas com RSA-PSS SHA-256. A chave pública é suficiente para verificar a autoria; a API também precisa da chave AES para ler o conteúdo. Quem controla a máquina pode recuperar a chave AES do binário ou alterar o executável, mas a chave AES não autoriza novas assinaturas. O mecanismo offline não impede engenharia reversa, clonagem de SMBIOS ou alterações no relógio local. A versão esperada impede a aceitação de versões antigas no executável atualizado, não revoga executáveis antigos.

## Proteção e backup
Nunca envie licenses.db ou issuer.keys ao cliente. O arquivo issuer.keys é criado uma vez e protegido pelo DPAPI do usuário Windows atual. Não o exclua: ele é indispensável para verificar e emitir licenças compatíveis. Guarde backups do banco e das chaves, com o aplicativo fechado; o DPAPI depende também do perfil/credenciais Windows originais. Ainda não há recuperação portável de chaves para outro perfil; essa etapa deve ser definida e testada antes de emissão comercial. Não substitua as chaves após distribuir uma API sem planejar migração.

## Homologação proposta (Windows)
- Publicar, abrir e verificar criação do banco.
- Gerar uma licença temporária; conferir que v1 passa a IsUsed=1.
- Em Ferramentas, copiar solicitação da máquina local e emitir primeira licença após confirmação de Pix de teste.
- Verificar rejeição da mesma UUID e reemissão.
- Testar adicional com a solicitação de outra máquina, limite e rejeição de licença não pertencente ao banco.
- Criar uma versão, editar/excluir enquanto não utilizada, depois emitir e conferir a proteção.
- Editar valores de parâmetros; tentar cadastrar externamente tipos inválidos e nomes duplicados.
- Testar licença pessoal local, licença alterada, UUID divergente, vencimento e versões em ambiente de teste da API.

Esta entrega contém o projeto-fonte, não um executável previamente compilado.
