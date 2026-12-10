# ASSINADOR PDF DEV METAS

Assinador de PDF para Windows, local e gratuito. Assina com **certificado digital ICP-Brasil em token A3** ou, sem certificado, com **código OTP por e-mail**. Gera um carimbo visível no estilo já conhecido dos leitores de PDF e uma **página de registro de assinaturas** ao final do documento.

## Funcionalidades

- **Dois modos de assinatura**
  - **Token A3 (ICP-Brasil):** assinatura PAdES pelo driver PKCS#11 do token (SafeNet/Thales eToken e SafeSign). O PIN é digitado no programa e vai direto para o token. Funciona também com eTokens antigos que não têm o mecanismo `SHA256_RSA_PKCS`: o hash é calculado no PC e o token só faz a operação RSA.
  - **OTP por e-mail:** um código de 6 dígitos é enviado pelo Outlook. Ele vale 10 minutos, é de uso único e aceita até 5 tentativas. Depois de conferido, o PDF recebe o carimbo e um selo digital local, que acusa qualquer alteração posterior.
- **Várias assinaturas de uma vez:** marque quantos retângulos quiser, em qualquer página, e assine todos com um único PIN.
- **Carimbo visível:** nome em destaque à esquerda e "Assinado de forma digital por ... Dados: ..." à direita, com a logo DEV METAS clara ao fundo.
- **Registro de assinaturas**
  - **1ª rodada:** uma página é acrescentada ao final do PDF *antes* de assinar, então fica protegida pelas assinaturas. Ela traz o SHA-256 do original, os assinantes, o certificado, os horários e as páginas assinadas.
  - **Rodadas seguintes:** acrescentar página quebraria as assinaturas anteriores. Por isso o programa gera `<arquivo>_registro.pdf` à parte, com **todos** os assinantes lidos das assinaturas do próprio PDF e a situação de integridade de cada um.
- **Original preservado:** o resultado sai em `<arquivo>_assinado.pdf`.
- **Log local** em `%APPDATA%\AssinadorPDF\assinaturas.csv`.

## Uso

1. Baixe o `.exe` em **Releases** e dê dois cliques, ou arraste um PDF sobre ele. Não precisa instalar Python.
2. Arraste na página o retângulo de cada assinatura. O botão direito apaga uma marca. A rodinha do mouse e as teclas Page Up/Page Down trocam de página.
3. Escolha o modo (token ou OTP) e clique em **Assinar**.

### Requisitos

- Windows 10 ou 11.
- **Modo token:** driver do token instalado (por exemplo, o SafeNet Authentication Client). Se faltar, o programa mostra como instalar e um botão de download.
- **Modo OTP:** Outlook clássico configurado. O "novo Outlook" não permite envio por automação.

### Como verificar um PDF assinado

- **Adobe Acrobat Reader:** painel Assinaturas.
- **Certificados ICP-Brasil:** validador oficial do ITI, <https://validar.iti.gov.br>.
- **Selo OTP:** é autoassinado, então os leitores mostram "validade desconhecida". O selo continua acusando qualquer alteração feita depois da assinatura.

## Rodar pelo código

```powershell
pip install -r requirements.txt
python assinador.py [arquivo.pdf]
```

O comando para gerar o `.exe` único com PyInstaller (cerca de 45 MB) está no cabeçalho de `assinador.py`.

## Limitações conhecidas

- Sem carimbo de tempo de TSA: a hora vem do relógio do PC.
- Em página girada, o carimbo fica no lugar certo, mas o texto não gira junto.
- O `.exe` não tem assinatura de editor, então o Windows SmartScreen pode avisar na primeira execução ("Mais informações" → "Executar assim mesmo").

## Licença

[AGPL-3.0](LICENSE). O projeto usa o [PyMuPDF](https://github.com/pymupdf/PyMuPDF), distribuído sob AGPL-3.0, por isso o assinador também é AGPL. As demais dependências são MIT, Apache/BSD ou PSF: [pyHanko](https://github.com/MatthiasValvekens/pyHanko), python-pkcs11, asn1crypto, cryptography e pywin32.

"DEV METAS" e a logo do alvo vermelho são marcas do autor. Este projeto não tem vínculo com a Adobe nem com a Thales.
