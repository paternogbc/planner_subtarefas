# =============================================================================
# Vertentes · Painel de Tarefas
# Lê a exportação do Microsoft Planner (.xlsx) e gera visão por pessoa,
# com subtarefas (checklist) explodidas em linhas.
#
# Aceita a exportação em inglês (Tasks/Users, "Completed"...) e em
# português (Tarefas/Usuários, "Concluída"...) automaticamente — não é
# preciso saber em que idioma o Planner estava configurado.
#
# Execute com:  shiny::runApp()
# =============================================================================

library(shiny)
library(bslib)
library(readxl)
library(dplyr)
library(tidyr)
library(stringr)
library(DT)
library(ggplot2)
library(writexl)

# ------------------------------------------------------------------ constantes

PALETA <- c(
  "Completed"   = "#2E7D32",
  "In progress" = "#F2A93B",
  "Not started" = "#9AA7AD"
)

STATUS_PT <- c(
  "Completed"   = "Concluída",
  "In progress" = "Em andamento",
  "Not started" = "Não iniciado"
)

PRIOR_PT <- c(
  "Urgent"    = "Urgente",
  "Important" = "Importante",
  "Medium"    = "Média",
  "Low"       = "Baixa"
)

# Mapa de colunas: cabeçalho em português -> nome canônico (inglês) usado
# internamente pelo resto do app. Colunas que já chegam em inglês (arquivo
# exportado com o Planner em inglês) não têm correspondência aqui e
# simplesmente passam direto — por isso os dois idiomas funcionam com o
# mesmo código, sem duplicar lógica.
MAPA_COLUNAS_TAREFAS <- c(
  "Identificação da tarefa"                    = "Task ID",
  "Nome da tarefa"                              = "Task Name",
  "Categoria"                                   = "Bucket",
  "Meta"                                        = "Goal",
  "Atribuído a"                                 = "Assigned To",
  "Criado por"                                  = "Created By",
  "Criado em"                                   = "Created Date",
  "Data de conclusão"                           = "Due date",
  "Data de início"                              = "Start date",
  "É Recorrente"                                = "Is Recurring",
  "Atrasados"                                   = "Late",
  "Concluído em"                                = "Completed Date",
  "Concluída por"                               = "Completed By",
  "Itens concluídos da lista de verificação"    = "Completed Checklist Items",
  "Itens da lista de verificação"               = "Checklist Items",
  "Rótulos"                                     = "Labels",
  "Notas"                                       = "Notes",
  "Prioridade"                                  = "Priority"
  # Status não entra aqui: é a mesma palavra nos dois idiomas. Prioridade
  # precisa do mapa (o cabeçalho muda), mas os VALORES em português já
  # chegam prontos para exibição — ver preparar_tarefas: o recode() com
  # .default preserva o que não reconhecer, então "Urgente"/"Concluída"
  # passam direto sem precisar de tradução adicional.
)

MAPA_COLUNAS_USUARIOS <- c(
  "ID do Usuário"    = "User ID",
  "Nome do usuário"  = "User Name"
)

MAPA_COLUNAS_BUCKETS <- c(
  "ID de Bucket"   = "Bucket ID",
  "Nome do Bucket" = "Bucket Name"
)

#' Renomeia as colunas de um data frame conforme um mapa de/para
#'
#' Só renomeia o que encontrar no mapa — colunas que já estiverem no nome
#' canônico (arquivo em inglês) ficam como estão. É isso que faz o mesmo
#' código ler os dois idiomas sem `if` espalhado pelo resto do app.
padronizar_colunas <- function(df, mapa) {
  atuais <- names(df)
  idx <- match(atuais, names(mapa))
  names(df) <- ifelse(!is.na(idx), unname(mapa[idx]), atuais)
  df
}

tema <- bs_theme(
  version = 5,
  bg = "#FFFFFF", fg = "#1A1A1A",
  primary = "#1F4E5F", secondary = "#7A8B93",
  base_font = font_google("Inter"),
  heading_font = font_google("Inter")
)

# ------------------------------------------------------------------ funções

#' Lê as três abas relevantes da exportação do Planner, em inglês ou português
ler_planner <- function(caminho) {
  abas <- excel_sheets(caminho)

  aba_tarefas   <- if ("Tarefas" %in% abas) "Tarefas" else "Tasks"
  aba_usuarios  <- if ("Usuários" %in% abas) "Usuários" else "Users"
  # A aba de buckets mantém o nome "Buckets" nos dois idiomas — só o
  # cabeçalho das colunas dentro dela muda.

  stopifnot(
    "A planilha não parece uma exportação do Planner (falta a aba de tarefas)." =
      aba_tarefas %in% abas
  )

  tarefas <- read_excel(caminho, sheet = aba_tarefas, col_types = "text") |>
    padronizar_colunas(MAPA_COLUNAS_TAREFAS)

  usuarios <- if (aba_usuarios %in% abas) {
    read_excel(caminho, sheet = aba_usuarios, col_types = "text") |>
      padronizar_colunas(MAPA_COLUNAS_USUARIOS)
  } else {
    tibble(`User ID` = character(), `User Name` = character())
  }

  baldes <- if ("Buckets" %in% abas) {
    read_excel(caminho, sheet = "Buckets", col_types = "text") |>
      padronizar_colunas(MAPA_COLUNAS_BUCKETS)
  } else {
    tibble(`Bucket ID` = character(), `Bucket Name` = character())
  }

  list(tarefas = tarefas, usuarios = usuarios, baldes = baldes)
}

#' Remove acentos e padroniza caixa, para comparação tolerante
normalizar <- function(x) {
  x |>
    str_squish() |>
    iconv(to = "ASCII//TRANSLIT") |>
    tolower()
}

#' Constrói o dicionário de nomes a partir da aba Users
#'
#' Aceita, para a mesma pessoa: nome completo, primeiro nome, e
#' "primeiro + último" — todos apontando para o nome completo oficial.
construir_dicionario <- function(usuarios) {
  if (is.null(usuarios) || nrow(usuarios) == 0) return(character(0))

  completos <- str_squish(usuarios$`User Name`)
  completos <- completos[nzchar(completos) & !is.na(completos)]

  chaves <- list()
  for (nome in completos) {
    partes <- str_split(nome, "\\s+")[[1]]
    variantes <- unique(c(
      nome,                                        # Breno Ferreira de Melo
      partes[1],                                   # Breno
      if (length(partes) > 1)                      # Breno Melo
        paste(partes[1], partes[length(partes)])
    ))
    for (v in variantes) chaves[[normalizar(v)]] <- nome
  }
  unlist(chaves)
}

#' Resolve um nome escrito no checklist para o nome completo oficial
#'
#' Retorna o nome completo quando reconhecido; caso contrário devolve
#' o texto original com marca de não reconhecido.
resolver_nome <- function(escrito, dicionario) {
  chave <- normalizar(escrito)
  if (length(dicionario) && chave %in% names(dicionario)) {
    unname(dicionario[[chave]])
  } else {
    paste0(str_squish(escrito), " (?)")
  }
}

#' Tenta casar um texto inteiro com uma ou mais pessoas conhecidas
#'
#' Divide por vírgula ou " e " (ex.: "Gustavo, Janei" ou "Caio e Pedro") e só
#' aceita o casamento se TODOS os pedaços resultantes forem nomes conhecidos
#' da aba Users. Isso é o que evita falso positivo — um trecho como
#' "dia 23/04" ou "projeto X" nunca é aceito como pessoa, porque não bate
#' com nenhum nome do dicionário.
#'
#' Retorna vetor de nomes oficiais, ou NULL se não for um casamento completo.
casar_como_pessoas <- function(texto, dicionario) {
  if (is.na(texto) || !nzchar(str_squish(texto))) return(NULL)
  candidatos <- str_split(texto, ",\\s*|\\s+e\\s+")[[1]] |> str_squish()
  candidatos <- candidatos[nzchar(candidatos)]
  if (length(candidatos) == 0) return(NULL)

  chaves <- normalizar(candidatos)
  achou <- chaves %in% names(dicionario)
  if (!all(achou)) return(NULL)

  unname(dicionario[chaves])
}

#' Extrai responsável(is) de um único item de checklist
#'
#' Tenta, nesta ordem, sempre confirmando contra a aba Users:
#'   1. Marcação @Nome, em qualquer posição do texto (formato recomendado)
#'   2. Nome no INÍCIO do item, seguido de vírgula — "Gustavo, revisar XX"
#'      ou "Gustavo e Janei, revisar XX"
#'   3. Segmento separado por " - ", testando o ÚLTIMO pedaço como pessoa(s)
#'      e depois o PRIMEIRO (formato hoje mais comum na prática)
#'   4. "(Nome)" no fim do item (formato mais antigo)
#'
#' O texto da subtarefa exibido/exportado é sempre o item ORIGINAL, sem
#' remover o nome — só a lista de responsáveis é extraída à parte. Se nada
#' bater, o item fica sem responsável, mas o texto nunca se perde.
extrair_item <- function(item, dicionario) {

  # 1) @Nome em qualquer posição
  ats <- str_extract_all(item, "@[\\p{L}À-ÿ]+")[[1]]
  if (length(ats) > 0) {
    nomes <- str_remove(ats, "@")
    resolvidos <- vapply(nomes, resolver_nome, character(1), dicionario = dicionario)
    return(list(acao = item, pessoas = unname(resolvidos)))
  }

  # 2) nome(s) no início, seguido de vírgula: "Gustavo, revisar XX"
  partes_v <- str_split(item, ",", n = 2)[[1]]
  if (length(partes_v) == 2) {
    p_ini <- casar_como_pessoas(partes_v[1], dicionario)
    if (!is.null(p_ini)) {
      return(list(acao = item, pessoas = p_ini))
    }
  }

  # 3) segmentos separados por hífen: "Nome - ação" ou "ação - Nome"
  partes <- str_split(item, "\\s+[-–]\\s+")[[1]]
  if (length(partes) >= 2) {
    p_fim <- casar_como_pessoas(partes[length(partes)], dicionario)
    if (!is.null(p_fim)) {
      return(list(acao = item, pessoas = p_fim))
    }
    p_ini <- casar_como_pessoas(partes[1], dicionario)
    if (!is.null(p_ini)) {
      return(list(acao = item, pessoas = p_ini))
    }
  }

  # 4) "(Nome)" no fim do item — formato mais antigo
  par <- str_match(item, "\\(([^()]+)\\)\\s*$")[, 2]
  if (!is.na(par)) {
    p <- casar_como_pessoas(par, dicionario)
    if (!is.null(p)) {
      return(list(acao = item, pessoas = p))
    }
  }

  # nada reconhecido: mantém o item inteiro, sem inventar responsável
  list(acao = item, pessoas = "— sem responsável —")
}

#' Explode tarefas por pessoa responsável — uma linha por pessoa por tarefa
#'
#' Espelha a lógica de explodir_checklist, mas no nível da tarefa: quando
#' uma tarefa tem mais de um responsável, ela aparece uma vez para cada um.
explodir_tarefas_por_pessoa <- function(tarefas) {
  tarefas |>
    filter(!is.na(Responsavel), nzchar(Responsavel)) |>
    mutate(Pessoa = str_split(Responsavel, ";")) |>
    unnest(Pessoa) |>
    mutate(Pessoa = str_squish(Pessoa)) |>
    filter(nzchar(Pessoa))
}

#' Visão consolidada por pessoa: tarefas em bloco, depois subtarefas em bloco
#'
#' Esta é a forma recomendada de consultar a exportação. Dentro de cada
#' pessoa, todas as TAREFAS aparecem primeiro (ordenadas por prazo), seguidas
#' de todas as SUBTAREFAS (também ordenadas por prazo). A coluna Nível deixa
#' claro qual é qual, e Tarefa relacionada ancora cada subtarefa à tarefa-mãe.
tabela_visao_pessoa <- function(tarefas, subtarefas) {
  t <- explodir_tarefas_por_pessoa(tarefas) |>
    transmute(Pessoa, Nivel = "Tarefa", Item = Tarefa, `Tarefa relacionada` = "",
              Componente, Status, Prioridade, Prazo, Atrasada, Notas)

  s <- subtarefas |>
    transmute(Pessoa, Nivel = "Subtarefa", Item = Subtarefa,
              `Tarefa relacionada` = Tarefa,
              Componente, Status, Prioridade, Prazo, Atrasada, Notas = "")

  bind_rows(t, s) |>
    mutate(Nivel = factor(Nivel, levels = c("Tarefa", "Subtarefa"))) |>
    arrange(Pessoa, Nivel, Prazo, `Tarefa relacionada`, Item) |>
    mutate(Nivel = as.character(Nivel))
}

#' Troca GUIDs separados por ';' pelos nomes correspondentes
resolver_ids <- function(x, de, para) {
  mapa <- setNames(para, de)
  vapply(x, function(s) {
    if (is.na(s) || !nzchar(s)) return(NA_character_)
    ids <- str_trim(str_split(s, ";")[[1]])
    nomes <- ifelse(ids %in% names(mapa), mapa[ids], ids)
    paste(unname(nomes), collapse = "; ")
  }, character(1), USE.NAMES = FALSE)
}

#' Normaliza a tabela de tarefas: nomes legíveis, datas, rótulos em português
#'
#' Mantém o máximo de informação útil da exportação original. Só ficam de
#' fora os campos que são puramente identificadores técnicos (Task ID) —
#' todo campo que referencia uma pessoa (Assigned To, Created By,
#' Completed By) é resolvido para nome, nunca exposto como GUID.
preparar_tarefas <- function(dados) {
  u <- dados$usuarios
  b <- dados$baldes

  dados$tarefas |>
    mutate(
      Tarefa       = `Task Name`,
      Meta         = coalesce(Goal, ""),
      Componente   = if (nrow(b)) {
                       resolver_ids(Bucket, b$`Bucket ID`, b$`Bucket Name`)
                     } else Bucket,
      Responsavel  = if (nrow(u)) {
                       resolver_ids(`Assigned To`, u$`User ID`, u$`User Name`)
                     } else `Assigned To`,
      CriadoPor    = if (nrow(u)) {
                       resolver_ids(`Created By`, u$`User ID`, u$`User Name`)
                     } else `Created By`,
      ConcluidoPor = if (nrow(u)) {
                       resolver_ids(`Completed By`, u$`User ID`, u$`User Name`)
                     } else `Completed By`,
      Status       = recode(Status, !!!STATUS_PT, .default = Status),
      Prioridade   = recode(Priority, !!!PRIOR_PT, .default = Priority),
      Prazo        = suppressWarnings(as.Date(`Due date`)),
      Inicio       = suppressWarnings(as.Date(`Start date`)),
      Criada       = suppressWarnings(as.Date(`Created Date`)),
      Concluida    = suppressWarnings(as.Date(`Completed Date`)),
      Atrasada     = tolower(coalesce(Late, "false")) == "true",
      Recorrente   = ifelse(tolower(coalesce(`Is Recurring`, "false")) == "true",
                            "Sim", "Não"),
      Rotulos      = coalesce(Labels, ""),
      Progresso    = coalesce(`Completed Checklist Items`, ""),
      Notas        = coalesce(Notes, ""),
      Checklist    = coalesce(`Checklist Items`, "")
    ) |>
    select(Tarefa, Componente, Meta, Status, Prioridade, Responsavel,
           Prazo, Inicio, Atrasada, Recorrente, Progresso, Checklist,
           Rotulos, Notas, CriadoPor, Criada, ConcluidoPor, Concluida)
}

#' Explode o checklist em uma linha por subtarefa, extraindo o responsável
#'
#' Reconhece três formatos, checando cada candidato contra a lista real de
#' usuários (nunca "adivinha" um nome a partir de texto livre):
#'   @Nome            — recomendado, em qualquer posição do item
#'   Nome - ação  /  ação - Nome   — hífen, o mais comum na prática hoje
#'   ação (Nome)      — parênteses no fim, formato mais antigo
explodir_checklist <- function(tarefas, dicionario = character(0)) {
  base <- tarefas |>
    filter(nzchar(Checklist)) |>
    mutate(Item = str_split(Checklist, ";")) |>
    unnest(Item) |>
    mutate(Item = str_squish(Item)) |>
    filter(nzchar(Item))

  if (nrow(base) == 0) {
    return(tibble(Pessoa = character(), Subtarefa = character(),
                  Tarefa = character(), Componente = character(),
                  Status = character(), Prioridade = character(),
                  Prazo = as.Date(character()), Atrasada = logical()))
  }

  extraidos <- lapply(base$Item, extrair_item, dicionario = dicionario)

  base |>
    mutate(
      Subtarefa = vapply(extraidos, function(e) e$acao, character(1)),
      Pessoas   = lapply(extraidos, function(e) e$pessoas)
    ) |>
    unnest(Pessoas) |>
    rename(Pessoa = Pessoas) |>
    mutate(Pessoa = str_squish(Pessoa)) |>
    select(Pessoa, Subtarefa, Tarefa, Componente, Status, Prioridade, Prazo, Atrasada) |>
    arrange(Pessoa, Prazo, Tarefa, Subtarefa)
}

#' Lista unificada de pessoas
#'
#' Prioriza os nomes oficiais da aba Users; acrescenta ao final quaisquer
#' nomes não reconhecidos que tenham aparecido nos checklists, para que
#' erros de digitação fiquem visíveis em vez de sumirem.
listar_pessoas <- function(tarefas, subtarefas, usuarios) {
  oficiais <- if (!is.null(usuarios) && nrow(usuarios) > 0) {
    sort(unique(str_squish(usuarios$`User Name`)))
  } else character(0)

  de_tarefas <- tarefas$Responsavel |>
    na.omit() |> str_split(";") |> unlist() |> str_squish()

  observados <- unique(c(de_tarefas, subtarefas$Pessoa))
  observados <- setdiff(observados, c("", "— sem responsável —", NA))

  nao_reconhecidos <- sort(setdiff(observados, oficiais))

  c(intersect(oficiais, observados), nao_reconhecidos)
}

#' Colaboração: com quem a pessoa divide tarefas
colaboracao <- function(tarefas, pessoa) {
  if (is.null(pessoa) || pessoa == "Todas") return(tibble())
  # nomes marcados como não reconhecidos não existem no nível de tarefa
  if (str_detect(pessoa, "\\(\\?\\)$")) return(tibble())

  tarefas |>
    filter(!is.na(Responsavel), str_detect(Responsavel, fixed(pessoa))) |>
    mutate(colegas = str_split(Responsavel, ";")) |>
    unnest(colegas) |>
    mutate(colegas = str_squish(colegas)) |>
    filter(colegas != pessoa, nzchar(colegas)) |>
    count(Colega = colegas, name = "Tarefas em comum") |>
    arrange(desc(`Tarefas em comum`))
}

caixa <- function(valor, rotulo, cor = "#1F4E5F") {
  div(
    class = "p-3 border rounded-3 h-100",
    style = "background:#F7F9FA;",
    div(style = paste0("font-size:1.9rem;font-weight:600;line-height:1;color:", cor), valor),
    div(style = "font-size:.8rem;color:#6B7A80;margin-top:.35rem", rotulo)
  )
}

# ------------------------------------------------------------------ interface

ui <- page_sidebar(
  title = "Vertentes · Painel de Tarefas",
  theme = tema,
  fillable = FALSE,

  sidebar = sidebar(
    width = 320,
    fileInput("arquivo", "Exportação do Planner (.xlsx)",
              accept = ".xlsx", buttonLabel = "Procurar", placeholder = "Nenhum arquivo"),
    uiOutput("filtro_pessoa"),
    uiOutput("filtro_componente"),
    uiOutput("filtro_status"),
    hr(),
    div(style = "font-size:.75rem;color:#8A9499;line-height:1.5",
        strong("Formatos reconhecidos no checklist:"), br(),
        tags$code("Ação do item @Nome"), br(),
        tags$code("Nome, ação do item"), br(),
        tags$code("Nome - ação do item"), br(),
        tags$code("Ação do item (Nome)"), br(), br(),
        "Um nome só é aceito se bater com a aba Users — texto que não é ",
        "pessoa nunca vira responsável por engano. O texto da subtarefa ",
        "exibido é sempre o item original, sem remover o nome.", br(), br(),
        "Nunca use ponto e vírgula dentro do texto de um item — é o ",
        "separador da exportação."),
    hr(),
    downloadButton("baixar_visao", "Baixar visão por pessoa", class = "btn-primary btn-sm w-100"),
    div(style = "font-size:.72rem;color:#8A9499;margin:.3rem 0 .6rem",
        "Tarefas e subtarefas juntas, em bloco, ordenadas por prazo."),
    downloadButton("baixar_tar", "Baixar tarefas (tabela completa)",
                   class = "btn-outline-secondary btn-sm w-100")
  ),

  conditionalPanel(
    "output.carregado != true",
    div(class = "text-center p-5",
        style = "color:#8A9499",
        h4("Carregue a exportação do Planner para começar"),
        p("Arquivo .xlsx com as abas Tasks, Users e Buckets."))
  ),

  conditionalPanel(
    "output.carregado == true",
    navset_card_underline(
      nav_panel(
        "Visão geral",
        layout_columns(
          col_widths = c(2, 2, 2, 2, 2, 2),
          uiOutput("kpi_tarefas"), uiOutput("kpi_sub"),
          uiOutput("kpi_andamento"), uiOutput("kpi_concluidas"),
          uiOutput("kpi_atrasadas"), uiOutput("kpi_semdono")
        ),
        div(style = "height:1rem"),
        layout_columns(
          col_widths = c(6, 6),
          card(card_header("Status por componente"), plotOutput("g_componente", height = 320)),
          card(card_header("Prioridade"), plotOutput("g_prioridade", height = 320))
        ),
        card(card_header("Subtarefas por pessoa"), plotOutput("g_pessoas", height = 340))
      ),
      nav_panel("Visão por pessoa", card(DTOutput("t_visao"))),
      nav_panel("Subtarefas", card(DTOutput("t_sub"))),
      nav_panel("Tarefas",    card(DTOutput("t_tar"))),
      nav_panel(
        "Colaboração",
        card(
          card_header("Com quem esta pessoa divide tarefas"),
          DTOutput("t_colab"),
          div(class = "p-3", style = "font-size:.8rem;color:#8A9499",
              "Selecione uma pessoa na barra lateral para ver as conexões.")
        )
      )
    )
  )
)

# ------------------------------------------------------------------ servidor

server <- function(input, output, session) {

  bruto <- reactive({
    req(input$arquivo)
    tryCatch(
      ler_planner(input$arquivo$datapath),
      error = function(e) {
        showNotification(paste("Erro ao ler o arquivo:", conditionMessage(e)),
                         type = "error", duration = 8)
        NULL
      }
    )
  })

  tarefas_all <- reactive({
    req(bruto())
    preparar_tarefas(bruto())
  })

  dicionario <- reactive({
    req(bruto())
    construir_dicionario(bruto()$usuarios)
  })

  sub_all <- reactive({
    explodir_checklist(tarefas_all(), dicionario = dicionario())
  })

  # Avisa quando houver nome de checklist sem correspondência na aba Users
  observeEvent(sub_all(), {
    desconhecidos <- sub_all()$Pessoa |>
      unique() |>
      (\(x) x[str_detect(x, "\\(\\?\\)$")])()
    if (length(desconhecidos) > 0) {
      showNotification(
        paste0("Nomes não reconhecidos no checklist: ",
               paste(str_remove(desconhecidos, " \\(\\?\\)$"), collapse = ", "),
               ". Verifique a grafia ou a aba Users."),
        type = "warning", duration = 12
      )
    }
  })

  output$carregado <- reactive(!is.null(bruto()))
  outputOptions(output, "carregado", suspendWhenHidden = FALSE)

  # ---- filtros dinâmicos

  output$filtro_pessoa <- renderUI({
    req(tarefas_all())
    selectInput("pessoa", "Pessoa",
                choices = c("Todas",
                            listar_pessoas(tarefas_all(), sub_all(),
                                           bruto()$usuarios)),
                selected = "Todas")
  })

  output$filtro_componente <- renderUI({
    req(tarefas_all())
    comps <- tarefas_all()$Componente |> na.omit() |> unique() |> sort()
    selectInput("componente", "Componente", choices = c("Todos", comps), selected = "Todos")
  })

  output$filtro_status <- renderUI({
    req(tarefas_all())
    sts <- tarefas_all()$Status |> na.omit() |> unique()
    checkboxGroupInput("status", "Status", choices = sts, selected = sts)
  })

  # ---- aplicação dos filtros

  tarefas <- reactive({
    d <- tarefas_all()
    if (!is.null(input$componente) && input$componente != "Todos")
      d <- filter(d, Componente == input$componente)
    if (!is.null(input$status))
      d <- filter(d, Status %in% input$status)
    if (!is.null(input$pessoa) && input$pessoa != "Todas")
      d <- filter(d, !is.na(Responsavel), str_detect(Responsavel, fixed(input$pessoa)))
    d
  })

  subtarefas <- reactive({
    d <- sub_all()
    if (!is.null(input$componente) && input$componente != "Todos")
      d <- filter(d, Componente == input$componente)
    if (!is.null(input$status))
      d <- filter(d, Status %in% input$status)
    if (!is.null(input$pessoa) && input$pessoa != "Todas")
      d <- filter(d, Pessoa == input$pessoa)
    d
  })

  # ---- indicadores

  output$kpi_tarefas    <- renderUI(caixa(nrow(tarefas()), "Tarefas"))
  output$kpi_sub        <- renderUI(caixa(nrow(subtarefas()), "Subtarefas"))
  output$kpi_andamento  <- renderUI(caixa(sum(tarefas()$Status == "Em andamento"),
                                          "Em andamento", "#F2A93B"))
  output$kpi_concluidas <- renderUI(caixa(sum(tarefas()$Status == "Concluída"),
                                          "Concluídas", "#2E7D32"))
  output$kpi_atrasadas  <- renderUI(caixa(sum(tarefas()$Atrasada, na.rm = TRUE),
                                          "Atrasadas", "#A03A3A"))
  output$kpi_semdono    <- renderUI(caixa(sum(sub_all()$Pessoa == "— sem responsável —"),
                                          "Subtarefas sem dono", "#A03A3A"))

  # ---- gráficos

  tema_g <- theme_minimal(base_size = 11) +
    theme(panel.grid.minor = element_blank(),
          panel.grid.major.y = element_blank(),
          axis.title = element_blank(),
          legend.title = element_blank(),
          legend.position = "bottom")

  output$g_componente <- renderPlot({
    d <- tarefas()
    validate(need(nrow(d) > 0, "Sem dados para os filtros selecionados."))
    d |>
      count(Componente, Status) |>
      ggplot(aes(reorder(Componente, n, sum), n, fill = Status)) +
      geom_col(width = .68) +
      coord_flip() +
      scale_fill_manual(values = setNames(unname(PALETA), STATUS_PT[names(PALETA)])) +
      tema_g
  })

  output$g_prioridade <- renderPlot({
    d <- tarefas()
    validate(need(nrow(d) > 0, "Sem dados para os filtros selecionados."))
    ordem <- c("Urgente", "Importante", "Média", "Baixa")
    d |>
      mutate(Prioridade = factor(Prioridade, levels = rev(ordem))) |>
      count(Prioridade, Status) |>
      ggplot(aes(Prioridade, n, fill = Status)) +
      geom_col(width = .6) +
      coord_flip() +
      scale_fill_manual(values = setNames(unname(PALETA), STATUS_PT[names(PALETA)])) +
      tema_g
  })

  output$g_pessoas <- renderPlot({
    d <- subtarefas()
    validate(need(nrow(d) > 0, "Nenhuma subtarefa para os filtros selecionados."))
    d |>
      count(Pessoa, Status) |>
      ggplot(aes(reorder(Pessoa, n, sum), n, fill = Status)) +
      geom_col(width = .68) +
      coord_flip() +
      scale_fill_manual(values = setNames(unname(PALETA), STATUS_PT[names(PALETA)])) +
      tema_g
  })

  # ---- tabelas

  opcoes_dt <- list(
    pageLength = 15, scrollX = TRUE, dom = "ftip",
    language = list(
      search = "Buscar:", lengthMenu = "Mostrar _MENU_",
      info = "_START_ a _END_ de _TOTAL_",
      paginate = list(previous = "Anterior", `next` = "Próxima"),
      zeroRecords = "Nenhum registro encontrado"
    )
  )

  output$t_visao <- renderDT({
    d <- tabela_visao_pessoa(tarefas(), subtarefas())
    validate(need(nrow(d) > 0, "Sem dados para os filtros selecionados."))
    datatable(d, rownames = FALSE, options = opcoes_dt, filter = "top") |>
      formatStyle("Nivel",
                 backgroundColor = styleEqual(c("Tarefa", "Subtarefa"),
                                              c("#EDF3F5", "#FFFFFF")),
                 fontWeight = styleEqual(c("Tarefa", "Subtarefa"), c("bold", "normal")))
  })

  output$t_sub <- renderDT({
    subtarefas() |>
      select(Pessoa, Subtarefa, Tarefa, Componente, Status, Prioridade, Prazo) |>
      datatable(rownames = FALSE, options = opcoes_dt, filter = "top")
  })

  output$t_tar <- renderDT({
    tarefas() |>
      select(Tarefa, Componente, Status, Prioridade, Responsavel, Prazo,
             Progresso, Atrasada, Notas) |>
      datatable(rownames = FALSE, options = opcoes_dt, filter = "top")
  })

  output$t_colab <- renderDT({
    d <- colaboracao(tarefas_all(), input$pessoa)
    validate(need(nrow(d) > 0, "Selecione uma pessoa para ver as conexões."))
    datatable(d, rownames = FALSE,
              options = list(pageLength = 15, dom = "tip"))
  })

  # ---- exportação

  sufixo <- reactive({
    p <- if (is.null(input$pessoa) || input$pessoa == "Todas") "todas" else input$pessoa
    paste0(str_replace_all(p, "\\s+", "_"), "_", format(Sys.Date(), "%Y%m%d"))
  })

  output$baixar_visao <- downloadHandler(
    filename = function() paste0("VERTENTES_visao_pessoa_", sufixo(), ".xlsx"),
    content = function(f) {
      write_xlsx(list(`Visão por pessoa` = tabela_visao_pessoa(tarefas(), subtarefas())), f)
    }
  )

  output$baixar_tar <- downloadHandler(
    filename = function() paste0("VERTENTES_tarefas_", sufixo(), ".xlsx"),
    content = function(f) write_xlsx(list(Tarefas = tarefas()), f)
  )
}

shinyApp(ui, server)
