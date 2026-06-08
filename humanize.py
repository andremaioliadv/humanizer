"""
Humaniza a petição de Ação Rescisória, preservando formatação, tabelas e figuras.
"""
from docx import Document
import shutil, os

SRC = "/root/.claude/uploads/62a8b7ec-0e28-56f5-a236-29e42e919428/12ab02ca-Acao_Rescisoria_Enir_VERSAO_FINAL_ENXUTA_8junho2026.docx"
DST = "/home/user/humanizer/Acao_Rescisoria_Enir_HUMANIZADA.docx"

shutil.copy2(SRC, DST)
doc = Document(DST)

def set_single_run(para, text):
    """Substitui o texto de parágrafo de run único preservando a formatação do run."""
    if not para.runs:
        para.add_run(text)
        return
    r = para.runs[0]
    r.text = text
    # Limpa runs extras
    for extra in para.runs[1:]:
        extra.text = ""

# ── Parágrafos de substituição simples (1 run) ──────────────────────────────

replacements = {

    # I. Distribuição por prevenção (texto corrido)
    10: (
        "A rescisória está funcionalmente conectada a esses feitos: o que se pretende é "
        "desconstituir a coisa julgada dos próprios Embargos de Terceiro, a mesma que esta "
        "Corte, no AI nº 5017367-79.2025.8.08.0000, identificou como único obstáculo ao "
        "exame da impenhorabilidade do imóvel matrícula nº 34.208 e à preservação da meação da Autora."
    ),
    12: (
        "A base principal da prevenção é o art. 164, § 1º, do Regimento Interno do TJES, "
        "que reconhece o vínculo funcional entre feitos conexos. O art. 930, parágrafo único, "
        "do CPC é invocado em caráter subsidiário, como reforço sistemático ao mesmo resultado."
    ),
    13: (
        "Na hipótese de não reconhecimento da prevenção da Relatoria, por alteração de lotação "
        "ou impedimento superveniente, requer-se a distribuição à 3ª Câmara Cível, órgão que "
        "apreciou os recursos conexos."
    ),

    # I. Síntese do caso
    24: (
        "A Autora — senhora idosa — é cônjuge do empresário falido e coproprietária, em "
        "comunhão parcial, de dois imóveis adquiridos em 1996, portanto onze anos antes da "
        "constituição da empresa cuja falência foi decretada em 2020 "
        "(Proc. nº 0024349-45.2013.8.08.0024)."
    ),
    26: (
        "No curso da falência, ambos os bens foram encaminhados à alienação. O imóvel de "
        "matrícula nº 28.497 já havia sido arrematado quando esta 3ª Câmara Cível, por "
        "unanimidade, preservou a meação da Autora no AI nº 5017367-79.2025.8.08.0000, com "
        "reserva de 50% do produto. Quanto ao imóvel de matrícula nº 34.208, a Câmara "
        "suspendeu os atos expropriatórios por ausência de intimação pessoal."
    ),
    28: (
        "O que sobra é o imóvel de matrícula nº 34.208 (Av. Guarani, nº 855, Bairro das "
        "Laranjeiras, Serra/ES): a última moradia da família, ocupada há mais de trinta anos, "
        "e o único teto da requerente. Ela não tem renda própria; sua única conta bancária "
        "é a destinada ao recebimento do BPC/LOAS."
    ),
    30: (
        "A hipossuficiência da Autora, antes assentada em declaração própria, está agora "
        "documentalmente comprovada pelo extrato de recebimento e pela carta de concessão do "
        "BPC/LOAS. Trata-se de renda de subsistência mínima, de caráter alimentar e "
        "existencial, incompatível com bloqueios judiciais, penhora on-line ou exigência de "
        "depósito prévio rescisório, pena de comprometer o mínimo vital (art. 20 da Lei "
        "8.742/1993), como se demonstrará adiante."
    ),
    32: (
        "A requerente jamais foi citada, intimada ou notificada para qualquer incidente do "
        "processo falimentar. Sua primeira — e única — intervenção se deu pelos embargos de "
        "terceiro, via processual adequada para quem é atingido por constrição em processo "
        "de que não faz parte."
    ),
    34: (
        "Merece registro, ainda, que a averbação de indisponibilidade de 2020 não foi "
        "precedida nem sucedida de incidente de fraude contra credores, fraude à execução, "
        "desconsideração da personalidade jurídica, confusão patrimonial, hipoteca ou "
        "qualquer reconhecimento de origem ilícita. A sentença de decretação da falência "
        "apontou simplesmente a ausência de plano de recuperação, sem imputar irregularidade "
        "alguma ao cônjuge do sócio:"
    ),
    39: (
        "Esta Corte, por unanimidade, no AI nº 5017367-79.2025.8.08.0000, foi clara nesse "
        "ponto: a cronologia de aquisição dos bens em 1996 afasta qualquer presunção de "
        "origem ilícita ou de reversão do ilícito em benefício familiar."
    ),
    41: (
        "A ausência de qualquer incidente dessa natureza é decisiva: não se suprime a "
        "moradia da coproprietária mediante presunção genérica de proveito familiar."
    ),
    43: (
        "Para defender a própria casa, a embargante opôs os Embargos de Terceiro "
        "nº 5033592-10.2022.8.08.0024. Eles foram julgados improcedentes por sentença que, "
        "como as imagens extraídas dos próprios autos demonstram, confundiu o imóvel "
        "residencial — efetivo objeto dos embargos — com a antiga sede comercial da empresa "
        "falida, situada em endereço completamente distinto."
    ),
    45: (
        "Ao risco de perda do imóvel soma-se outro golpe igualmente imediato: com base na "
        "mesma sentença, a Massa Falida instaurou cumprimento de sentença para cobrar a "
        "condenação por litigância de má-fé — multa de 10%, indenização de 20% e honorários "
        "sucumbenciais —, já requerendo penhora on-line, bloqueio continuado de ativos e "
        "busca de veículos contra uma senhora idosa que jamais integrou a sociedade falida."
    ),
    47: (
        "A urgência, portanto, é dupla: preservar o imóvel matrícula nº 34.208 e sustar os "
        "efeitos executivos do capítulo sancionatório, que repousa sobre os mesmos vícios de "
        "fato, contraditório e fundamentação que esta rescisória busca corrigir."
    ),
    49: (
        "É preciso delimitar o objeto desta rescisória: não se quer reabrir a falência nem "
        "rediscutir a realização do ativo. O que se pede é a desconstituição de coisa julgada "
        "formada sobre suporte fático trocado, sem instrução probatória adequada e com base "
        "em documento de processo estranho, sem contraditório — o mesmo título judicial que "
        "esta Corte, no AI nº 5017367-79.2025.8.08.0000, identificou como único obstáculo "
        "ao exame da impenhorabilidade."
    ),

    # II. Pressupostos
    51: (
        "Passa-se à demonstração dos pressupostos de admissibilidade (arts. 966 a 975 do "
        "CPC), todos preenchidos, conforme o quadro abaixo:"
    ),
    53: (
        "A hipossuficiência, além da presunção do art. 99, § 3º, do CPC, está documentalmente "
        "comprovada: o extrato de recebimento e a carta de concessão do BPC/LOAS demonstram "
        "que a Autora não dispõe de renda capaz de suportar custas, depósito prévio ou "
        "constrições judiciais sem comprometer sua sobrevivência."
    ),

    # III. Linha do tempo
    55: "A síntese cronológica a seguir expõe os marcos decisivos do caso:",
    57: "Os principais marcos processuais são detalhados abaixo:",

    # IV. Transcrição
    60: (
        "Para permitir o cotejo entre a sentença e o acervo probatório, transcreve-se, em "
        "corpo reduzido, o pronunciamento rescindendo:"
    ),

    # V. Erro de fato
    72: (
        "O erro de fato invocado não está na valoração da prova de moradia nem na "
        "discordância sobre o peso das declarações de vizinhos, das fotografias ou da fatura "
        "de água. O vício é anterior e mais simples: a sentença trabalhou com o suporte "
        "documental errado. Tomou o Relatório do Administrador Judicial, que descreve visita "
        "à sede comercial da empresa falida na Av. dos Coqueiros, nº 922, como se aquelas "
        "informações dissessem respeito ao imóvel residencial da Autora, na Av. Guarani, "
        "nº 855, matrícula nº 34.208. Essa é a troca objetiva — o núcleo do erro de fato rescindível."
    ),
    73: (
        "Esse equívoco contaminou a decisão inteira. Com base em documento que retratava "
        "outro imóvel, a sentença concluiu que o bem residencial estava fechado, que não "
        "havia moradores, que havia placa de \"Aluga-se\" e que a impenhorabilidade não "
        "encontrava amparo nos autos. A premissa era objetivamente falsa: o relatório não "
        "descrevia a residência da Autora; descrevia a sede comercial abandonada."
    ),
    74: (
        "Daí a precisão técnica do pedido: a sentença admitiu fato inexistente — que o "
        "Relatório do AJ descrevia o imóvel residencial — e ignorou fato documentalmente "
        "comprovado — que havia dois imóveis distintos, em endereços e bairros distintos, "
        "com documentação própria. Não se pede reexame probatório; pede-se o reconhecimento "
        "de um erro de percepção verificável pela simples comparação entre documentos que "
        "já estão nos autos."
    ),
    80: (
        "A demonstração documental do erro está nos próprios autos e dispensa qualquer "
        "dilação probatória. As imagens a seguir — originárias dos Embargos de Declaração "
        "(ID 41156884) e do Relatório do Administrador Judicial (ID 19540755) — permitem "
        "ao julgador visualizar diretamente a confusão:"
    ),
    92: (
        "A esse vício somou-se outro: a fatura da CESAN (ID 18705045), juntada pela própria "
        "Autora, foi lida pelo juízo como prova do suposto \"caráter Comercial Coletivo I\" "
        "do imóvel."
    ),
    94: (
        "A leitura é equivocada. \"Comercial Coletivo I\" é simplesmente a categoria tarifária "
        "adotada pela concessionária de água, sem qualquer relação com a natureza jurídica "
        "do imóvel. A fatura está emitida em nome da Autora, no endereço residencial: "
        "Av. Guarani, Bairro das Laranjeiras, Serra/ES."
    ),
    100: (
        "As imagens a seguir, extraídas integralmente do Relatório de Renúncia do "
        "Administrador Judicial (ID 19540755), permitem ao julgador constatar, por exame "
        "direto, que o documento se refere exclusivamente à sede comercial da empresa "
        "falida, e não ao imóvel residencial da Autora:"
    ),
    110: (
        "A comparação entre as Figuras 1 e 2 e as Figuras 3 e 4 permite constatar "
        "diretamente: (i) a residência da requerente é uma construção térrea em bairro "
        "residencial, ocupada continuamente pela família; (ii) o local descrito no Relatório "
        "do AJ é uma estrutura comercial abandonada, com muro pichado e placa de \"Aluga-se\", "
        "em zona industrial diversa. Não há aqui divergência interpretativa — há erro de "
        "percepção fática, objetivo e verificável do exame direto dos autos, enquadrável no "
        "art. 966, VIII, c/c § 1º, do CPC."
    ),
    113: (
        "Há ainda outra prova pré-constituída que a sentença simplesmente ignorou: o Boletim "
        "de Ocorrência (ID 17837755), lavrado pelo cônjuge da Autora antes mesmo dos "
        "embargos. O BO relata a invasão da residência (Av. Guarani, nº 855) por equipe do "
        "leiloeiro, que ultrapassou o muro com drones e escadas, causando abalo psicológico "
        "à idosa. É prova documental inequívoca da ocupação familiar à época dos atos expropriatórios."
    ),
    115: (
        "O encadeamento é claro: premissa falsa → conclusão equivocada → improcedência → "
        "sanção por má-fé → execução em curso. Cada item, por si, bastaria; juntos, "
        "evidenciam erro de percepção fática objetivo, verificável do exame direto dos "
        "próprios autos."
    ),

    # VI. Quadro comparativo — intro
    117: (
        "Sistematiza-se, a seguir, o confronto entre os excertos literais da sentença, o "
        "conjunto probatório e as normas violadas. Cada item bastaria, por si, à rescisão; "
        "em conjunto, revelam pronunciamento maculado por vícios convergentes."
    ),

    # VII. Coisa julgada
    121: (
        "A sentença rescindenda foi proferida em 21/03/2024. Os Embargos de Declaração, "
        "opostos em 11/04/2024, apontaram expressamente a confusão entre o imóvel residencial "
        "de matrícula nº 34.208 e a antiga sede comercial, o uso de documento de processo "
        "alheio e a falta de instrução probatória."
    ),
    122: (
        "Os aclaratórios só foram examinados 165 dias depois, em 23/09/2024, quando foram "
        "não conhecidos. A apelação subsequente foi declarada intempestiva, a despeito de o "
        "Ministério Público ter opinado pelo seu conhecimento — ainda que pelo não provimento "
        "—, conforme consta dos autos dos embargos."
    ),
    124: (
        "O objetivo não é rediscutir a admissibilidade da apelação. O que importa demonstrar "
        "é que o retardo de 165 dias na apreciação dos declaratórios, seguido do seu não "
        "conhecimento, gerou confusão objetiva quanto à contagem do prazo e resultou na "
        "certificação de intempestividade do recurso."
    ),
    126: (
        "Com isso, os vícios materiais — o erro de fato, a decisão-surpresa e o cerceamento "
        "de defesa — nunca chegaram a ser examinados em segundo grau. A rescisória não "
        "funciona aqui como sucedâneo recursal; é a via própria e adequada para desconstituir "
        "coisa julgada formada sobre premissas fáticas equivocadas, nos exatos termos do "
        "art. 966, V e VIII, do CPC."
    ),

    # VIII. Agravo de instrumento
    130: (
        "O Agravo de Instrumento nº 5017367-79.2025.8.08.0000 não substitui o juízo "
        "rescindente, mas cumpre papel probatório relevante: demonstra, por pronunciamento "
        "colegiado e unânime desta Corte, que a marcha expropriatória padeceu de vício "
        "substancial e que a impenhorabilidade do imóvel matrícula nº 34.208 só não foi "
        "apreciada por força da coisa julgada que esta rescisória busca desconstituir."
    ),
    132: (
        "Transcreve-se, pela sua relevância direta para o juízo rescindente, a ementa do "
        "acórdão da 3ª Câmara Cível, sob a relatoria da eminente Desembargadora "
        "Débora Maria Ambos Corrêa da Silva:"
    ),
    139: (
        "Da ementa extraem-se cinco constatações decisivas para o juízo rescindente, todas "
        "favoráveis à Autora e incompatíveis com as premissas da sentença rescindenda:"
    ),

    # IX. Processo estranho
    146: (
        "Há ainda um vício que atinge diretamente a estrutura decisória: a sentença recorreu "
        "a documento externo aos autos — a petição inicial e a procuração da ação "
        "indenizatória nº 5007853-65.2023.8.08.0035, ajuizada contra a Azul Linhas Aéreas "
        "— para concluir que a requerente residiria em outro endereço, revogar a gratuidade, "
        "aplicar sanção por má-fé e requisitar inquérito policial."
    ),
    148: (
        "Os Embargos de Declaração esclareceram o ponto: o endereço constante daquela "
        "petição era o da nora da requerente, que contratou o advogado e protocolou a ação. "
        "Uma simples comparação com os comprovantes de residência, qualificação e telefone "
        "da procuração bastaria para identificar o equívoco."
    ),

    # X. Provas ignoradas
    151: (
        "Os Embargos de Terceiro não foram proposta vazia. Vieram instruídos com documentação "
        "extensa: fotografias da família no imóvel ao longo dos anos, comprovantes de TV e "
        "internet, boletos bancários, plano de saúde, certidões negativas do sócio falido, "
        "declarações de vizinhos, contas de água, internet e telefonia de 1998 a 2021, "
        "certidão de matrícula, contrato de aquisição de 1996, documentos pessoais e "
        "certidão de casamento."
    ),
    153: (
        "Os Embargos de Declaração registraram expressamente a omissão quanto a esses pedidos "
        "— provas capazes de esclarecer o ponto central do litígio: a moradia permanente da "
        "Autora no imóvel matrícula nº 34.208."
    ),
    154: (
        "O Magistrado, porém, julgou antecipadamente, sob o argumento de que o processo "
        "comportava julgamento no estado. A medida não se sustenta: toda a fundamentação "
        "girava em torno de fatos controvertidos e passíveis de prova direta — residência, "
        "posse, natureza do imóvel, suposta ausência de moradores, interpretação da fatura "
        "de água, divergências entre as declarações de vizinhos e endereço colhido de processo alheio."
    ),
    155: (
        "Se as declarações de vizinhos lhe pareciam insuficientes ou as datas contraditórias, "
        "a resposta processual cabível era abrir a instrução — não encerrar o processo com "
        "sanção de má-fé. O indeferimento da prova, sem qualquer motivação específica, em "
        "matéria que envolvia a moradia de uma pessoa idosa, configurou cerceamento de defesa "
        "e violação manifesta aos arts. 369, 370, 371 e 489, § 1º, IV, do CPC, e ao "
        "art. 5º, LIV e LV, da CRFB."
    ),
    156: (
        "O entendimento do Superior Tribunal de Justiça é o mesmo, reconhecendo o cerceamento "
        "de defesa precisamente na hipótese — verificada nos autos rescindendos — de "
        "julgamento antecipado com indeferimento de prova oportunamente requerida:"
    ),
    159: (
        "O paralelo com o paradigma é preciso: também aqui o juízo encerrou a lide "
        "antecipadamente, em matéria fática controvertida sobre a destinação residencial do "
        "bem, e julgou contra a embargante por falta de prova — a mesma prova que havia sido "
        "requerida e recusada. O cerceamento, por si só, já autorizaria a rescisão com base "
        "no art. 966, V, do CPC; somado aos demais vícios, torna-a inafastável."
    ),

    # XI. Bem de família
    162: (
        "A impenhorabilidade do bem de família não é favor ao devedor. É regra de contenção "
        "da responsabilidade patrimonial, fundada na dignidade humana, no direito social à "
        "moradia e na proteção ao mínimo existencial — concretização infraconstitucional dos "
        "arts. 1º, III, e 6º da CRFB."
    ),
    164: (
        "No caso concreto, a proteção é ainda mais forte. A Autora possuía dois imóveis "
        "adquiridos em 1996; o de matrícula nº 28.497 já foi arrematado. O de matrícula "
        "nº 34.208 é o último domicílio familiar. A reserva da meação no primeiro bem, "
        "reconhecida por esta Corte, não compensa — pelo contrário, ressalta — a perda "
        "existencial que seria a alienação da última residência."
    ),
    166: (
        "Acresce a condição etária da requerente, tutelada pelo Estatuto da Pessoa Idosa "
        "(Lei nº 10.741/2003). O art. 2º assegura todas as oportunidades de preservação da "
        "moradia, saúde e dignidade; o art. 37 garante moradia digna, preferencialmente no "
        "seio da família. Tribunais estaduais têm reconhecido a impenhorabilidade mesmo em "
        "situações em que incidiriam exceções legais expressas, em homenagem à dignidade da "
        "pessoa idosa — a exemplo do TJPR no AI nº 0085201-02.2024.8.16.0000 (3ª Câmara "
        "Cível, execução fiscal de IPTU)."
    ),
    168: (
        "Por ser matéria de ordem pública, a impenhorabilidade pode ser reconhecida enquanto "
        "não consumada a expropriação (Jurisprudência em Teses do STJ nº 44, Tese 17). Nesta "
        "rescisória, a coisa julgada viciada é o próprio objeto da desconstituição — não um "
        "obstáculo ao controle do erro de fato."
    ),
    170: (
        "A ideia de que o crédito deveria prevalecer sobre a moradia não tem amparo "
        "constitucional. O crédito se satisfaz nos limites da lei; a moradia familiar só "
        "cede nas exceções taxativas da Lei nº 8.009/90. Não há credor de pensão alimentícia, "
        "fraude demonstrada, origem ilícita, hipoteca válida nem qualquer outra exceção "
        "aplicável. Criar exceção judicial específica para a falência, em prejuízo do último "
        "teto de uma idosa, contraria a própria lógica do sistema — conclusão que o "
        "AI nº 5017367-79.2025.8.08.0000 expressamente endossou ao consignar que \"a tese de "
        "origem ilícita dos bens não se sustenta pela cronologia\"."
    ),

    # XII. Fundamentos jurídicos
    172: (
        "Antes de examinar cada fundamento individualmente, cabe fixar o quadro de "
        "convergência. O eixo central é o erro de fato verificável (Camada 1) e a violação "
        "manifesta à proteção do bem de família (Camada 2), fundamentos que por si sós "
        "autorizam a rescisão. As Camadas 3, 4 e 5 atuam de forma autônoma e cumulativa, "
        "tornando o juízo rescindente inafastável:"
    ),
    178: (
        "O art. 966, VIII, do CPC permite rescindir a decisão de mérito transitada em julgado "
        "quando ela estiver fundada em erro de fato verificável do exame dos autos. O § 1º "
        "do mesmo artigo é preciso: há erro de fato quando a decisão admite fato inexistente "
        "ou ignora fato efetivamente ocorrido, desde que o ponto não tenha sido objeto de "
        "controvérsia e de pronunciamento do juiz. Trata-se de hipótese autônoma, que não se "
        "confunde com retificação de erro material (art. 494 do CPC) nem com divergência de "
        "valoração probatória: o que se exige é premissa fática objetivamente falsa, "
        "identificável pela simples leitura dos documentos, sem instrução complementar."
    ),
    180: (
        "Aplicada essa moldura ao caso, e conforme já demonstrado documentalmente no "
        "Capítulo V, identificam-se dois erros perfeitamente enquadráveis nas duas "
        "modalidades do § 1º do art. 966:"
    ),
    184: (
        "Sobre esses pontos não houve controvérsia específica na sentença: ela admitiu e "
        "desconsiderou, respectivamente, satisfazendo a exigência da parte final do "
        "§ 1º do art. 966 do CPC."
    ),
    185: (
        "A identidade do imóvel descrito no Relatório do AJ nunca foi objeto de pronunciamento "
        "de mérito. A sentença não confrontou a Av. Guarani, nº 855 (Bairro das Laranjeiras), "
        "com a Av. dos Coqueiros, nº 922 (Lagoa de Carapebus): simplesmente pressupôs que o "
        "relatório se referia ao mesmo bem, sem examinar a questão. Os Embargos de Declaração "
        "que apontaram a troca foram não conhecidos, sem que a premissa equivocada fosse "
        "superada com qualquer fundamento. Não houve decisão sobre ponto controvertido — "
        "houve erro de percepção sobre fato documentalmente verificável, exatamente o que o "
        "art. 966, § 1º, do CPC identifica como rescindível."
    ),
    187: (
        "A jurisprudência deste Tribunal e do STJ é convergente: o erro de fato rescindível "
        "se configura quando a decisão repousa sobre premissa fática falsa que escapou à "
        "percepção do julgador, em ponto incontroverso. Havendo controvérsia e pronunciamento, "
        "o caso é de erro de julgamento, não corrigível por essa via. O critério parte da "
        "lição de Didier Jr. e Cunha, expressamente adotada por esta Corte:"
    ),
    189: (
        "A subsunção é direta. Usar um Relatório do AJ que se referia à sede comercial da "
        "Av. dos Coqueiros como se descrevesse o imóvel residencial de matrícula nº 34.208 "
        "é, com precisão, \"uma falha que escapou à vista do juiz\", e não a adoção de "
        "critério interpretativo algum. O magistrado não sopesou versões para escolher uma: "
        "simplesmente não notou que o documento descrevia outro bem. O vício está no campo "
        "do erro de percepção, não no da valoração da prova."
    ),
    192: (
        "O presente caso é o inverso exato. Aqui não houve controvérsia nem pronunciamento "
        "de mérito sobre a identidade do imóvel descrito no Relatório do AJ: os Embargos de "
        "Declaração foram não conhecidos sem que a premissa equivocada fosse superada, de "
        "modo que o ponto nunca foi realmente decidido. Não se pretende, como naquele "
        "precedente, rever interpretação de provas já debatidas; o que se pede é o "
        "reconhecimento de erro de percepção verificável do exame direto dos autos. A mesma "
        "lógica que levou à improcedência naquele caso leva, por via inversa, à procedência "
        "neste: lá havia controvérsia e pronunciamento; aqui, não há nem um nem outro."
    ),
    195: (
        "O parâmetro fixado pela eminente Desembargadora, longe de obstar o pedido, "
        "confirma-o. A Autora não busca revisão da interpretação jurídica dada às provas "
        "— preserva intocada a valoração sobre moradia, fatura de água e endereço, pontos "
        "sobre os quais houve pronunciamento. O que se pede é a expunção de uma única "
        "premissa fática inexistente: o emprego de relatório que se referia a outro imóvel. "
        "O pedido se enquadra exatamente no espaço que a própria relatoria considera o "
        "único terreno legítimo para a rescisória. E não há cogitar de sucedâneo recursal: "
        "não se deduz alegação nova, mas invoca-se erro perceptivo já documentado nos autos, "
        "sobre ponto que nunca foi controvertido — o que o art. 966, § 1º, do CPC "
        "precisamente define como rescindível."
    ),
    213: (
        "Essas violações, consideradas em conjunto, reforçam o cabimento do juízo rescindente "
        "e tornam insustentável a manutenção do julgado."
    ),
    215: (
        "A Súmula 343/STF não incide. Para afastá-la, basta verificar que, à data da "
        "sentença rescindenda (21/03/2024), a jurisprudência do STJ sobre os pontos centrais "
        "já estava pacificada — esse é o momento relevante para aferir a incidência do "
        "verbete, conforme o EREsp 1.711.942/RS (2ª Seção, Rel. Min. João Otávio de Noronha, "
        "j. 12/02/2025, Info 840)."
    ),
    216: (
        "O REsp 1.514.567/SP é de março de 2023; o REsp 1.815.055/SP, de agosto de 2020; "
        "o REsp 1.361.473/DF, de maio de 2017; o REsp 1.818.926/DF, de abril de 2021; e a "
        "Súmula 486/STJ é de 2012. Todos esses precedentes, favoráveis à proteção do bem de "
        "família, antecedem a sentença rescindenda com ampla margem. Não há controvérsia "
        "jurisprudencial que justifique o óbice da Súmula 343/STF."
    ),
    217: (
        "Além disso, o inciso VIII do art. 966 do CPC — o erro de fato — é hipótese "
        "rescindente autônoma, que não se enquadra no campo de incidência da Súmula 343/STF, "
        "cujo teor se refere à \"ofensa a literal disposição de lei\". O STJ é pacífico nesse "
        "ponto (EREsp 503.234/ES, Corte Especial, Rel. Min. Franciulli Netto, DJ 01/08/2005): "
        "a Súmula 343/STF não impede rescisória fundada em erro de fato."
    ),

    # XIII. Jurisprudência
    219: (
        "Conforme entendimento consolidado do Superior Tribunal de Justiça, basta, para a "
        "configuração do bem de família, a comprovação de que o imóvel sirva de residência "
        "familiar, independentemente de unicidade patrimonial:"
    ),
    223: (
        "Precedente da Primeira Turma do STJ, posterior à sentença rescindenda, avançou na "
        "proteção ao fixar que a impenhorabilidade alcança a integralidade do imóvel "
        "residencial, mesmo havendo coproprietários estranhos à execução:"
    ),
    225: (
        "O precedente é diretamente aplicável: ainda que subsistisse a tese da \"reversão em "
        "proveito familiar\" — o que se rechaça —, a impenhorabilidade abrangeria a totalidade "
        "do imóvel residencial indivisível, e não apenas a meação."
    ),
    227: (
        "Ao afirmar que a impenhorabilidade \"não se aplica aos processos de falência\", a "
        "sentença contrariou a jurisprudência do STJ, que amplia, e não restringe, o alcance "
        "protetivo da Lei nº 8.009/90:"
    ),
    230: (
        "É preciso distinguir o caso concreto: o precedente trata de imóvel de pessoa jurídica "
        "em que residem os sócios. Aqui, a requerente não integra sequer a estrutura societária "
        "— é coproprietária por direito próprio, em copropriedade conjugal constituída onze "
        "anos antes da empresa. Se o STJ protege o bem de família registrado em nome de pessoa "
        "jurídica, com mais razão protege a residência registrada em copropriedade da própria "
        "Autora, adquirida em 1996."
    ),
    232: (
        "A Segunda Seção do STJ, em repetitivo julgado em 05/06/2025, fixou as teses sobre "
        "exceção à impenhorabilidade do bem de família. A transcrição é necessária pela "
        "relevância sistemática:"
    ),
    235: (
        "Aplicado o Tema 1.261 ao caso concreto: a requerente não é sócia da empresa falida, "
        "não deu o imóvel em garantia real e não há hipoteca. Por exclusão, a Tese 2(b) é "
        "inaplicável em seus próprios termos — seus pressupostos fáticos sequer estão presentes."
    ),
    236: (
        "A analogia mais próxima é com a Tese 2(a): se o credor tem o ônus de provar a "
        "reversão quando há garantia real prestada por sócio, com mais razão esse ônus subsiste "
        "quando não há garantia, hipoteca nem qualquer ato voluntário da coproprietária. O caso "
        "concreto é ainda mais favorável à Autora do que o paradigma."
    ),
    238: (
        "A jurisprudência do STJ é firme na distinção entre verba de natureza alimentar "
        "(gênero) e pensão alimentícia (espécie):"
    ),
    242: (
        "A Súmula nº 486 do STJ assegura a proteção até mesmo ao imóvel locado a terceiros, "
        "desde que a renda obtida sirva à subsistência da família. Com mais razão, a simples "
        "ausência temporária não descaracteriza a natureza residencial permanente do bem:"
    ),
    245: (
        "A omissão de intimação pessoal da coproprietária nos atos expropriatórios é, por si, "
        "vício suficiente à nulidade, conforme orientação reafirmada pelo STJ e acolhida por "
        "esta Corte no AI nº 5017367-79.2025.8.08.0000:"
    ),
    248: (
        "A consequência prática é decisiva: ao rescindir a sentença e proferir novo julgamento, "
        "pode e deve este Tribunal reconhecer, inclusive de ofício, a impenhorabilidade do bem, "
        "bastando a verificação da residência familiar, amplamente comprovada nos autos originários."
    ),

    # XIV. Execução por má-fé
    251: (
        "A urgência ganhou outro elemento. A mesma sentença que julgou improcedentes os embargos "
        "condenou a requerente, por litigância de má-fé, à multa de 10% e à indenização de 20% "
        "sobre o valor da causa (arts. 80, II, e 81 do CPC). Com fundamento nesse capítulo, a "
        "Massa Falida instaurou cumprimento de sentença nos autos nº 5033592-10.2022.8.08.0024, "
        "já em fase de constrição patrimonial contra a idosa."
    ),
    253: (
        "O quadro é este: execução patrimonial em andamento contra uma senhora idosa, sem renda "
        "própria, cujas contas bancárias já estão bloqueadas em razão da falência do cônjuge. "
        "O único título executivo é o capítulo de má-fé da sentença que esta rescisória busca "
        "desconstituir."
    ),
    255: (
        "Cobra-se da Autora sanção processual fundada exatamente nas premissas que esta ação "
        "demonstra serem falsas e formadas sem contraditório. A condenação por má-fé não é "
        "capítulo autônomo: ela deriva da sentença e partilha de seu destino."
    ),
    257: (
        "Considerou-se que a requerente havia alterado a verdade dos fatos (art. 80, II, do "
        "CPC), conclusão extraída das duas premissas viciadas já demonstradas: o uso de "
        "processo estranho sem contraditório (Cap. IX) e o julgamento antecipado com "
        "indeferimento da prova requerida (Cap. X). A lógica é contraditória: nega-se a prova "
        "e pune-se a falta dela. O STJ é consistente em recusar a presunção de má-fé, exigindo "
        "demonstração de dolo processual e oportunidade prévia de defesa "
        "(REsp 1.926.646/SP; AgInt no AREsp 1.722.332/MT; REsp 1.331.660/SP)."
    ),
    259: (
        "Se a cronologia afasta a presunção de origem ilícita e o ônus probatório recai sobre "
        "o credor, a defesa da requerente foi legítima, não temerária. Tratar como má-fé o "
        "exercício do direito de defesa — com base em documento de processo alheio e após "
        "negar a prova requerida — é converter o contraditório em ilícito (CRFB, art. 5º, LV; "
        "CPC, arts. 10, 79, 80, II, e 81). Manter essa execução na pendência da rescisória "
        "não é apenas injusto: perpetua o próprio vício que se busca corrigir."
    ),
    261: (
        "O título executivo está contaminado pelos mesmos vícios rescindentes. Embora a "
        "propositura da rescisória não suspenda automaticamente o cumprimento da decisão, o "
        "art. 969 do CPC reserva expressamente o espaço para a tutela provisória. A "
        "probabilidade do direito é clara — vícios objetivos e pronunciamento colegiado desta "
        "Corte —, e o perigo de dano é concreto: penhora on-line e bloqueio continuado de "
        "contas de pessoa idosa que sobrevive exclusivamente do BPC/LOAS, na única conta "
        "bancária que possui."
    ),

    # XV. Tutela cautelar
    264: (
        "O pedido é de tutela cautelar de urgência incidental (art. 300 c/c art. 301 do CPC), "
        "de natureza conservativa. Não se busca antecipar os efeitos finais da rescisória, "
        "mas apenas manter o status quo — preservar o imóvel matrícula nº 34.208 enquanto o "
        "processo tramita."
    ),
    265: (
        "Com o acórdão do AI nº 5017367-79.2025.8.08.0000, o processo falimentar retomará em "
        "breve a marcha expropriatória sobre o imóvel matrícula nº 34.208, com avaliação, "
        "intimação pessoal e habilitação ao direito de preferência da coproprietária. O "
        "periculum in mora é atual e concreto, exigindo a concessão de TUTELA CAUTELAR "
        "INCIDENTAL com fundamento no art. 969 c/c arts. 300 e 301 do CPC."
    ),
    267: (
        "A probabilidade do direito está demonstrada por três fundamentos: (i) prova "
        "documental pré-constituída — o confronto entre o Relatório do AJ (Av. dos Coqueiros, "
        "Figuras 3 e 4) e o imóvel embargado (Av. Guarani, matrícula nº 34.208, Figura 1); "
        "(ii) o pronunciamento colegiado desta Corte no AI nº 5017367-79.2025.8.08.0000, que "
        "reconheceu os vícios e atribuiu ao credor o ônus de provar a reversão ilícita; e "
        "(iii) a jurisprudência consolidada do STJ (REsps 1.514.567/SP, 1.815.055/SP e "
        "1.861.107/RS; Súmula 486; Tema Repetitivo 1.261), convergente com a tese rescindente."
    ),
    269: (
        "O perigo vai além do patrimônio. Cumprida a intimação pessoal determinada por esta "
        "Corte, a marcha expropriatória avançará de imediato, e a alienação a terceiro de "
        "boa-fé, com expedição de carta de arrematação, consolida a transferência (art. 903 "
        "do CPC) — como já ocorreu com o imóvel matrícula nº 28.497. Dinheiro não restitui "
        "residência. Some-se que a requerente vive exclusivamente do BPC/LOAS: penhora "
        "on-line e bloqueio continuado atingiriam a única fonte de sobrevivência da idosa."
    ),
    270: (
        "Para a parte contrária, a manutenção do status quo não implica qualquer risco "
        "equivalente: o bem permanece conservado, íntegro, disponível ao processo — "
        "reversibilidade total. A negativa, ao contrário, produziria dano irreversível. O "
        "juízo de proporcionalidade pende claramente em favor da concessão (art. 300, § 3º, "
        "do CPC)."
    ),
}

# ── Aplicar substituições simples ───────────────────────────────────────────
for idx, new_text in replacements.items():
    para = doc.paragraphs[idx]
    if len(para.runs) == 1:
        para.runs[0].text = new_text
    else:
        # Multi-run: usar função de substituição simplificada
        set_single_run(para, new_text)

# ── Parágrafo [8] — 3 runs (nome em negrito no meio) ────────────────────────
p8 = doc.paragraphs[8]
p8.runs[0].text = (
    "Requer-se, de início, a distribuição desta ação por prevenção à "
    "Eminente Desembargadora "
)
# runs[1] mantém o nome em negrito: "Débora Maria Ambos Corrêa da Silva"
p8.runs[2].text = (
    ", que relatou os recursos oriundos dos Embargos de Terceiro "
    "nº 5033592-10.2022.8.08.0024 — inclusive a apelação declarada intempestiva — "
    "e o Agravo de Instrumento nº 5017367-79.2025.8.08.0000."
)

# ── Parágrafo [37] — 3 runs (frase em negrito no meio) ──────────────────────
p37 = doc.paragraphs[37]
p37.runs[0].text = (
    "Vale deixar claro: o art. 81 da Lei nº 11.101/2005 estende os efeitos da falência "
    "ao sócio de responsabilidade ilimitada — não ao cônjuge do sócio. "
)
# runs[1] mantém negrito: "a Autora jamais foi sócia, administradora, avalista ou garantidora da empresa falida."
p37.runs[2].text = (
    " A condição de cônjuge, por si só, não a inclui no raio da quebra, muito menos "
    "a torna presumidamente responsável por bens adquiridos onze anos antes de a "
    "sociedade sequer existir."
)

# ── Parágrafo [149] — 9 runs (apenas "tríplice violação" em negrito) ─────────
p149 = doc.paragraphs[149]
# run[0]: "Configura-se " → "Trata-se de "
p149.runs[0].text = "Trata-se de "
# run[1]: "tríplice violação" (bold) → manter
# run[2]: ": (i) " → manter
# run[3]: "processual" → humanizar sequência a partir do run[4]
p149.runs[4].text = (
    " — uso de documento de processo estranho sem contraditório, em infração aos "
    "arts. 9º e 10 do CPC e ao art. 5º, LV, da CRFB; (ii) "
)
# run[5]: "probatória" → manter
p149.runs[6].text = (
    " — o equívoco de endereço de outro processo virou fundamento para negar moradia, "
    "revogar gratuidade e remeter peças à polícia; e (iii) "
)
# run[7]: "quanto à má-fé" → "sancionatória"
p149.runs[7].text = "sancionatória"
p149.runs[8].text = (
    " — o STJ é categórico em exigir prévio contraditório e demonstração de dolo "
    "processual antes de qualquer sanção por litigância de má-fé (arts. 79, 80, II, "
    "e 81, c/c art. 10, do CPC; AgInt no AREsp 1.722.332/MT). Sanções aplicadas sem "
    "esses requisitos são nulas."
)

doc.save(DST)
print(f"Documento salvo em: {DST}")
