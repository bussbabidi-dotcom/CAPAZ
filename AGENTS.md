# Regras para IAs e assistentes de código

Estas regras valem para qualquer IA (Codex, Cursor, Copilot, Gemini, Claude). Leia antes de mexer em qualquer coisa.

## Arquivos temporários e de teste
- NUNCA crie pastas ou arquivos temporários, de teste, de rascunho, backups (.bak, _old, "copia", "(1)"), prints/screenshots, logs ou saídas de teste DENTRO da pasta do projeto.
- Temporário vai em %TEMP% (`tempfile.mkdtemp` / `TemporaryDirectory`) e é apagado ao terminar. Os robôs já usam pastas em %TEMP%: capaz_copias_leves, capaz_7_melhores, capas_ui, capaz_psd_cache, recorte_preview.
- Dados locais que o programa JÁ grava ao lado dos scripts (estão no .gitignore, NUNCA vão para o git): opcoes_por_foto.json, cache_*.json, escolhas_capas.json, cursos_por_foto.json, resultado_capas.csv, preflight_capas.csv, historico_sessoes/, foto_padrao/, perfil_capas.npz, repertorio_edicao*.
- Versionados de propósito (são do programa, sem fotos de pessoas): previa_capas/ (fundos e brasões gerados dos moldes), recorte_calibracao.json, automacao_capas_config.json, face_detection_yunet_2023mar.onnx.
- Não crie arquivos novos desse tipo. Dado novo vai para `%LOCALAPPDATA%\CAPAZ`.

## Fotos e dados de clientes
- NUNCA copie, salve ou commite fotos de clientes/formandos dentro do projeto (nem miniaturas, recortes, "cópias leves" ou proxies). Nada de imagens de pessoas no git.
- NUNCA commite JSON/CSV/planilhas com nomes de alunos, CPF, e-mail, caminhos do servidor (\192.168.0.29...) ou do Drive.

## Credenciais
- NUNCA guarde senhas, credenciais ou tokens no projeto (ficam em Documentos).

## Git e cópias de segurança
- Desfazer mudança = git (a dona usa o GitHub Desktop). Não crie cópias de segurança de arquivos.
- Não faça commit nem push sem a dona pedir.

## Testes
- Use `tmp_path` / pasta temporária. Nunca grave na pasta do projeto nem em pastas reais de clientes.
- Só processe os alunos/nomes que a dona passar. Nunca a planilha inteira, nem simulando.

## Antes de terminar
- Rode `git status`: ele deve mostrar apenas o código que você mudou de propósito.
- Apague qualquer arquivo ou pasta que você criou para testar.

## Notas deste projeto (CAPAZ)
- Os moldes PSD ficam em `..\..\capas\CAPA` (fora do projeto). NÃO copie moldes para cá.
- Scripts principais: AUTOMAÇAO-PASTA.py, "1 faz capas_ui.pyw", recortar_fotos.py, perfil_capas.py, drive_miniaturas.py, edicao_ia.py, repertorio_edicao.py.

## Como responder
- Responda à dona em português simples, sem jargão.
