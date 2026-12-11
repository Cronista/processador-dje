# Retomar — Processador de DJE

> Ponto de partida para continuar o desenvolvimento a partir do GitHub/nuvem, em qualquer computador.
> Atualizado em 11/12/2026. Manual do usuário em [MANUAL.docx](MANUAL.docx).

---

## 1. O que é

App **Streamlit** que automatiza a triagem do **Diário da Justiça Eletrônico do TJRJ (DJERJ)**,
Caderno Administrativo. No menu lateral são obrigatórios a **competência do DO** (mês e ano) e o **período do DO**
(data inicial e final dos DJEs, digitadas a cada uso). As Abas 1, 4 e 5 leem os DJEs desse período nas pastas `DO/`
e `Acervo/` juntas (o mesmo nome nas duas: vale o da `DO/`), o que permite rodar competências passadas. Os arquivos
vão para `Resultados/<AAAA-MM MÊS>/` com a competência no nome
(ex.: `DO-exp_Processado_Agrupado_NOVEMBRO-2026_20261117_161727.xlsx`):

| Aba | O que faz |
|---|---|
| 1. Indexação | Planilha com as páginas que têm portaria de cargo/função (CAI-, DAI-, DAS-) ou apostila/"tornar sem efeito" com efeito financeiro. Aba "Detalhes" com o motivo de cada ato. |
| 2. Separação | Recorta essas páginas em `DJE_Separados/<DD MÊS>/<NN>.pdf`. Com "Sobrescrever" marcado, apaga a pasta inteira antes (ela é copiada como controle: não pode ter páginas a mais). |
| 3. Distribuição | Divide as páginas entre a equipe de revisão (diferença máxima de 1 página). |
| 4. Requisitados | TXT com as portarias de cargo/função de servidores com matrícula iniciada por 5. |
| 5. Saídas da folha e estabilidade | Planilha + TXT com exonerações de comissionados/requisitados que **não** foram renomeados, e o relatório `D.O. ESTABILIDADE FOLHA_<MÊS>-<ANO>_….xlsx` (seção 4.5). |

A Aba 2 procura o DJE de cada data da planilha na `DO/` e, se não estiver lá, no `Acervo/`.

Usuários não técnicos abrem pelo `Iniciar.bat` (cria o `venv`, instala dependências, abre o navegador).

---

## 2. Onde as coisas estão

| O quê | Onde |
|---|---|
| Código-fonte | GitHub `Cronista/processador-dje` (privado), branch `main` |
| Código (tudo o que é do sistema) | [sistema/](sistema/) |
| Interface (Streamlit) e geração de Excel/TXT | [sistema/app.py](sistema/app.py) |
| Regras de análise do texto do DJE | [sistema/analise_dje.py](sistema/analise_dje.py) |
| Teste contra o gabarito | [sistema/tests/testar_exemplos.py](sistema/tests/testar_exemplos.py) |
| Exemplos reais + gabarito do usuário | [sistema/exemplos_apostilas/](sistema/exemplos_apostilas/) (`DO/`, `acervo/`, `gabarito.txt`) |
| Dependências | `sistema/requirements.txt` (obrigatórias), `sistema/requirements-ocr.txt` (OCR opcional) |
| PDFs de trabalho (`DO/`, `Acervo/`, `DJE_Separados/`) e arquivos gerados (`Resultados/`) | Na raiz, só no computador do usuário — **fora do Git** |
| Na raiz também | `Iniciar.bat`, `MANUAL.docx`, `RETOMAR.md`, `CLAUDE.md` e o `venv` |

---

## 3. Como rodar e testar

```bash
python -m venv venv
venv\Scripts\activate            # Windows
pip install -r sistema/requirements.txt
pip install -r sistema/requirements-ocr.txt   # opcional
streamlit run sistema/app.py
python sistema/tests/testar_exemplos.py       # deve terminar com "Tudo certo."
```

Os comandos rodam da **raiz** do projeto. Os PDFs do DJE vão em `DO/` (nome começando por `AAAAMMDD`). DJEs de datas anteriores, usados para
consultar a portaria original citada por apostilas, vão em `Acervo/`.

Para testar a interface sem navegador há o `streamlit.testing.v1.AppTest` (foi assim que as abas foram
validadas durante o desenvolvimento).

---

## 4. Regras de negócio (definidas com o usuário)

### 4.1 Divisão do texto em atos
O texto de cada PDF é dividido em atos pelo **título na própria linha** (`PORTARIA ... nº`, `APOSTILA`,
`APOSTILAMENTO`, `DECISÃO`, `ATO EXECUTIVO`, `AVISO`...) e pela linha `id: NNNNNNNN` do DJERJ.
Uma linha `PORTARIA Nº X, publicada...` é **citação**, não título. Só atos do tipo portaria entram na
busca de cargo/função — decisões não contam, mesmo citando CAI-6 e exoneração.
Ato **sem linha de título** (começa no `id:`) que se identifica como "Esta Portaria"/"A presente Portaria"
também é portaria (ex.: dispensa de S.CAI-1 do 9º NUR, 15/10 p.89 — decisão do usuário, 17/11/2026).

### 4.2 Portaria de cargo/função (Aba 1)
Conta a página quando a **mesma portaria** tem `CAI-`/`DAI-`/`DAS-` e nomeação/designação/dispensa/exoneração.

### 4.3 Apostilas e "tornar sem efeito" (Aba 1)
Conta quando altera portaria de **cargo em comissão/função gratificada** e:
- muda a data **"a contar"** (de um dia para outro), ou
- muda o **símbolo** (ex.: DAI → DAS), ou
- torna a portaria sem efeito **e** há menção a cargo/função (no próprio ato ou na portaria original).
  "Tornar sem efeito" sem menção a CAI/DAI/DAS, cargo em comissão ou função gratificada, cuja portaria
  original não está nas pastas, **não conta** (ex.: PORTARIA 2725, 02/09 p.197 — decisão do usuário, 09/11/2026).

Não contam: correção de nome, matrícula, lotação, remoção, horário, "cargo efetivo", substituto eventual.
Quando a apostila só reescreve o ato ("fica declarado que a referida portaria..."), a **portaria original**
é buscada no DJE da data citada (pastas DO e Acervo) e as datas "a contar" e os símbolos são comparados.
Não confirmado → a página entra no índice e na coluna `PÁGINAS A VERIFICAR`.
Página já contabilizada por outro ato → `VERIFICAR (dispensável)`.

### 4.4 Saídas da folha (Aba 5)
Exoneração/dispensa de CAI/DAI/DAS de quem **não tem vínculo efetivo**:
"Comissionado"/"exclusivamente comissionado", matrícula `4000…` ou requisitado (`5…`, mais de 5 dígitos).
Estáveis (ficam de fora): Técnico de Atividade Judiciária, Analista Judiciário, Técnico Judiciário,
Oficial de Justiça (também a sigla **TAJ**; a matrícula pode vir como "Mat." ou "Matrícula"). **Renomeação** (nomear/designar a mesma pessoa no mesmo DJE ou em DJE posterior da
pasta DO) → "NÃO SAIU". **Estabilidade provisória** mencionada no ato de exoneração → "NÃO SAIU"
(comissionado ou efetivo); se o ato exonera mais de um servidor e a menção não está no artigo dele → "VERIFICAR". A busca é **pelo nome** (a matrícula muda); só vale o nome logo após
"Nomear"/"Designar", para não confundir com "vaga decorrente da exoneração de FULANO".

### 4.5 Estabilidade provisória (Aba 5, relatório separado)
Modelo do usuário: `Resultados/2026-10 OUTUBRO/D.O. ESTABILIDADE FOLHA OUTUBRO 2026.xlsx`. Aba `Planilha1`, só as
colunas `matrícula(s)`, `D.O.` (data do DJE), `verificado em ` (data da geração) e `OBS` — sem colunas extras
(decisão do usuário, 11/12/2026). Entra **toda** exoneração/dispensa de portaria do período que menciona
"estabilidade provisória", de **efetivo ou comissionado** (os 4 casos do modelo são efetivos, que a lista de saídas
descarta). Ato com vários servidores: entram só os que têm a menção no próprio artigo; se nenhum artigo a tem, entram
todos com OBS "conferir". Ato sem exoneração identificada (ex.: tabela) → uma linha com OBS "conferir".
Folha de outubro (DJEs de 10/09 a 09/10): 32106, 31541, 26064, 25899 — conferido no teste.

### 4.6 Trechos desenhados e OCR
Páginas salvas pelo **"Imprimir em PDF" do Windows** (é o caso dos exemplos) convertem parte do texto
em desenho. O **DJE original** (Word + iTextSharp) traz texto normal — 0 trechos desenhados em 198
páginas verificadas. O sistema detecta esses trechos e, se o RapidOCR estiver instalado, lê o conteúdo
e o insere entre `⟪ ⟫`; senão, marca `⟦trecho ilegível⟧`.

---

## 5. Estado atual (11/12/2026)

- `sistema/tests/testar_exemplos.py`: 20/20 verificações corretas com OCR (Python 3.14, PyMuPDF 2.1), incluindo a
  estabilidade da folha de outubro (páginas em `sistema/exemplos_apostilas/estabilidade/`).
- Período do DO (11/12/2026): datas digitadas no menu lateral; Abas 1, 4 e 5 leem DO + Acervo pelo período
  (decisão do usuário: todas as rotinas). Gerados: estabilidade de NOVEMBRO 2026 (13/10 a 09/11, 5 casos) e
  DEZEMBRO 2026 (10/11 a 08/12; 08/12 foi feriado, então o último DJE é 07/12; 4 casos). O corte
  muda de mês para mês (feriados): por isso as datas são digitadas, sem regra automática.
- OCR: o onnxruntime não tem versão para o **Python 3.15**. O `Iniciar.bat` cria o `venv` com o 3.14 ou o
  3.13 quando instalados (`py -3.14`); com o 3.15 o app funciona, mas sem OCR.
- Organização (17/11/2026): código em `sistema/`; arquivos gerados em `Resultados/<AAAA-MM MÊS>/`, com a
  competência do DO no nome (campo obrigatório: sem ele, os botões das Abas 1, 4 e 5 ficam desabilitados).
  O seletor das Abas 2 e 3 lista as planilhas de todas as subpastas de `Resultados/`. Os arquivos gerados antes
  disso foram para `Resultados/ANTERIORES (sem competencia)/`.
- Aba 2: "Sobrescrever" agora apaga a `DJE_Separados` inteira antes de separar (antes só regravava as páginas da
  planilha e deixava as que saíram do índice — decisão do usuário, 17/11/2026). Com PDF aberto, nada é apagado.
  Problemas na separação aparecem em aviso amarelo, não só no log.
- Portaria sem título reconhecida: nos DJEs de 09/09 a 09/11 a única página nova no índice foi 15/10 p.89.
- Aba 5: a coluna TRECHO do Excel traz o texto completo do ato (antes era cortado em 300 caracteres).
- Divisão em atos validada nos DJEs completos de 03/08 e 10/08: nenhuma portaria de cargo perdida;
  6 falsos positivos antigos (decisões) eliminados.
- Histórico do Git: estado inicial → limpeza → apostilas → Aba 5 → OCR.

## 6. Pendências e limitações conhecidas

- Estabilidade provisória: o relatório foi calibrado com os 4 casos reais da folha de outubro; não há exemplo real
  de ato com vários servidores nem em tabela.
- Aba 5: renomeação publicada depois do último DJE do período não é vista; exoneração em **tabela**
  sem renomeação aparece como uma linha "(relação de servidores)" para conferência manual.
- Não há exemplos reais de **requisitado exonerado** nem de **renomeação em outro dia** (testados só
  com PDFs sintéticos durante o desenvolvimento).
- Aba 4 não inclui apostilas de requisitados (decisão do usuário).
- Para calibrar novos casos: acrescentar PDFs em `sistema/exemplos_apostilas/`, uma linha no `gabarito.txt` e
  um item em `sistema/tests/testar_exemplos.py`.
