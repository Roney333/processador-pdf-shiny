# ========================================================================
# APLICAÇÃO SHINY PARA PROCESSAMENTO DE PDF DE PESQUISA DE PREÇO
#
# OBJETIVO:
# 1. Fornecer uma interface web para upload de um arquivo PDF.
# 2. Executar a lógica de extração e conferência do script original.
# 3. Disponibilizar o arquivo Excel resultante para download direto no navegador.
# ========================================================================

# --- 1. Carregar Todas as Bibliotecas Necessárias ---
library(shiny)
library(pdftools)
library(stringr)
library(dplyr)
library(tidyr)
library(openxlsx)
library(bslib)

# --- AUMENTAR LIMITE DE UPLOAD PARA 50MB ---
options(shiny.maxRequestSize = 50 * 1024^2)


# ===================================================================================
# INÍCIO DA LÓGICA DO SCRIPT ORIGINAL (COLOCADA DENTRO DO APP)
# As funções agora farão parte do ambiente da aplicação Shiny.
# ===================================================================================

# --- FUNÇÃO ESPECIALISTA PARA FORMATOS A/B (com lógicas separadas) ---
extract_format_AB <- function(all_lines, state_vars) {
  all_quotes_list <- list()
  for (i in seq_along(all_lines)) {
    line <- all_lines[i]
    if (str_detect(line, "R\\$\\s*[\\d.,]+") && str_detect(line, "\\d{2}/\\d{2}/\\d{4}")) {
      inciso_match <- str_match(line, "^\\s*\\d+\\s+([IVXLCDM]+)")
      inciso <- if (!is.na(inciso_match[1,2])) inciso_match[1,2] else ""
      if (inciso == "I") {
        tokens <- str_squish(line) %>% str_split("\\s+") %>% .[[1]]
        preco_simbolo_idx <- which(str_detect(tokens, "R\\$"))[1]
        if (is.na(preco_simbolo_idx)) next
        preco_unitario <- str_remove(tokens[preco_simbolo_idx], "R\\$")
        if (nchar(preco_unitario) == 0 && length(tokens) > preco_simbolo_idx) {
          preco_unitario <- tokens[preco_simbolo_idx + 1]
        }
        if (length(tokens) >= 5) {
          n_cotacao <- tokens[1]
          inciso_val <- tokens[2]
          compone <- tokens[length(tokens)]
          data_cotacao <- tokens[length(tokens) - 1]
          payload_tokens <- tokens[3:(preco_simbolo_idx - 1)]
          quantidade_idx_in_payload <- -1
          for (j in 1:length(payload_tokens)) {
            if (str_detect(payload_tokens[j], "^[\\d\\.]+$")) {
              quantidade_idx_in_payload <- j
              break
            }
          }
          nome_na_linha <- ""
          if (quantidade_idx_in_payload > 1) {
            nome_na_linha <- paste(payload_tokens[1:(quantidade_idx_in_payload - 1)], collapse = " ")
          }
          if (quantidade_idx_in_payload != -1) {
            quantidade <- payload_tokens[quantidade_idx_in_payload]
            if (quantidade_idx_in_payload < length(payload_tokens)) {
              unidade <- paste(payload_tokens[(quantidade_idx_in_payload + 1):length(payload_tokens)], collapse = " ")
            } else {
              unidade <- ""
            }
          } else {
            quantidade <- "N/A"
            unidade <- "N/A"
          }
          nome_partes_superiores <- c()
          for (j in (i - 1):max(1, i - 4)) {
            if (str_detect(all_lines[j], "Nº\\s+Inciso\\s+Nome")) break
            nome_partes_superiores <- c(str_squish(all_lines[j]), nome_partes_superiores)
          }
          nome_completo <- str_squish(paste(paste(nome_partes_superiores, collapse=" "), nome_na_linha, collapse=" "))
          if (nchar(nome_completo) > 0 && !str_detect(nome_completo, "Compras\\.gov\\.br")) {
            nome_completo <- paste(nome_completo, "Compras.gov.br")
          }
          preco_numerico <- as.numeric(str_replace(preco_unitario, ",", "."))
          preco_formatado <- if (!is.na(preco_numerico)) {
            str_replace(sprintf("%.4f", preco_numerico), "\\.", ",")
          } else {
            preco_unitario
          }
          all_quotes_list[[length(all_quotes_list) + 1]] <- tibble(
            `Número da Pesquisa`=state_vars$numero_pesquisa, UASG=state_vars$uasg, `Título da Pesquisa`=state_vars$titulo,
            Item=state_vars$item_num, CATMAT=state_vars$catmat, `Descrição do Item`=state_vars$item_desc,
            `Nº Cotação`=n_cotacao, Inciso=inciso_val, Nome=nome_completo, Quantidade=quantidade, Unidade=unidade,
            `Preço unitário`=preco_formatado, Data=data_cotacao, Compõe=compone,
            `Endereço Eletrônico` = NA_character_, Anexo = NA_character_
          )
        }
      } else {
        match <- str_match(line, "(.*)(R\\$\\s*[\\d.,]+)\\s+(\\d{2}/\\d{2}/\\d{4})\\s+(\\w+)$")
        if (!is.na(match[1,1])) {
          restante <- str_squish(match[1,2])
          preco_unitario <- str_remove_all(match[1,3], "[R$\\s]")
          data_cotacao <- match[1,4]
          compone <- match[1,5]
          n_cotacao <- str_extract(restante, "^\\d+")
          match_resto <- str_match(restante, "^\\d+\\s+[IVXLCDM]+\\s+(.*?)\\s+([\\d\\.,]+)$")
          nome_na_linha <- ""
          quantidade <- ""
          if(!is.na(match_resto[1,1])){
            nome_na_linha <- str_squish(match_resto[1,2])
            quantidade <- str_remove_all(match_resto[1,3], "[\\.,]")
          }
          unidade <- ""
          nome_partes_superiores <- c()
          if (i > 1) {
            for (j in (i - 1):max(1, i - 2)) {
              linha_superior <- all_lines[j]
              if (str_detect(linha_superior, "Nº\\s+Inciso\\s+Nome")) break
              if (nchar(str_squish(linha_superior)) > 0) {
                nome_partes_superiores <- c(str_squish(linha_superior), nome_partes_superiores)
              }
            }
          }
          nome_parte_inferior <- ""
          if ((i + 1) <= length(all_lines)) {
            linha_inferior <- all_lines[i+1]
            if (!str_detect(linha_inferior, "Nº\\s+Inciso") && !str_detect(linha_inferior, "R\\$\\s*") && !str_detect(linha_inferior, "^\\s*Data da Cotação") && !str_detect(linha_inferior, "^\\s*Id da Compra") && nchar(str_squish(linha_inferior)) > 0) {
              nome_parte_inferior <- str_squish(linha_inferior)
            }
          }
          nome_completo <- str_squish(paste(paste(nome_partes_superiores, collapse=" "), nome_na_linha, nome_parte_inferior, collapse=" "))
          nome_completo <- str_remove(nome_completo, "\\s*-\\s*CNPJ.*$")
          preco_numerico <- as.numeric(str_replace(preco_unitario, ",", "."))
          preco_formatado <- if (!is.na(preco_numerico)) {
            str_replace(sprintf("%.4f", preco_numerico), "\\.", ",")
          } else {
            preco_unitario
          }
          endereco_eletronico <- NA_character_
          anexo <- NA_character_
          if (str_detect(nome_completo, "Mídias Especializadas")) {
            search_window_start <- i + 1
            search_window_end <- min(i + 15, length(all_lines))
            if (search_window_start <= search_window_end) {
              search_block <- paste(all_lines[search_window_start:search_window_end], collapse = " \n ")
              anexo_match <- str_match(search_block, "(ITEM\\s+\\d+[\\s\\d]*\\.pdf)")
              if (!is.na(anexo_match[1, 1])) {
                anexo <- str_squish(anexo_match[1, 1])
              }
              if (str_detect(search_block, "https?://")) {
                url_block <- search_block
                if (!is.na(anexo)) {
                  url_block <- str_remove(url_block, fixed(anexo))
                }
                url_block <- str_split(url_block, "Nº\\s+Inciso\\s+Nome|Legenda:")[[1]][1]
                url_block <- str_remove_all(url_block, "\\d{2}:\\d{2}")
                url_block <- str_remove_all(url_block, "Endereço Eletrônico|Anexos|Hora da Cotação|Data da Cotação|Marca/Modelo|Informações Adicionais")
                url_match <- str_match(url_block, "(https?://[\\s\\S]*)")
                if(!is.na(url_match[1,2])){
                  potential_url <- url_match[1,2]
                  endereco_eletronico <- str_replace_all(potential_url, "\\s+", "")
                }
              }
            }
          }
          all_quotes_list[[length(all_quotes_list) + 1]] <- tibble(
            `Número da Pesquisa`=state_vars$numero_pesquisa, UASG=state_vars$uasg, `Título da Pesquisa`=state_vars$titulo,
            Item=state_vars$item_num, CATMAT=state_vars$catmat, `Descrição do Item`=state_vars$item_desc,
            `Nº Cotação`=n_cotacao, Inciso=inciso, Nome=nome_completo, Quantidade=quantidade, Unidade=unidade,
            `Preço unitário`=preco_formatado, Data=data_cotacao, Compõe=compone,
            `Endereço Eletrônico` = endereco_eletronico, Anexo = anexo
          )
        }
      }
    }
  }
  return(all_quotes_list)
}

# --- FUNÇÃO ESPECIALISTA PARA FORMATO C (o formato complexo) ---
extract_format_C <- function(all_lines, state_vars) {
  all_quotes_list <- list()
  for (i in seq_along(all_lines)) {
    line <- all_lines[i]
    if (str_detect(line, "Cotação de preços para o item")) {
      fornecedor <- str_match(line, "Fornecedor: (.*?) - CNPJ:")[,2]
      linha_inciso <- ""
      linha_financeira <- ""
      for (j in (i + 1):min(i + 10, length(all_lines))) {
        if (str_detect(all_lines[j], "^\\s*\\d+\\s+[IVXLCDM]+")) {
          linha_inciso <- all_lines[j]
        }
        if (str_detect(all_lines[j], "R\\$")) {
          linha_financeira <- all_lines[j]
          break
        }
      }
      if (nchar(linha_inciso) > 0 && nchar(linha_financeira) > 0) {
        n_cotacao <- str_match(linha_inciso, "^\\s*(\\d+)")[,2]
        inciso <- str_match(linha_inciso, "^\\s*\\d+\\s+([IVXLCDM]+)")[,2]
        tokens_financeiro <- str_squish(linha_financeira) %>% str_split("\\s+") %>% .[[1]]
        quantidade <- tokens_financeiro[1]
        preco_unitario <- str_remove(tokens_financeiro[2], "R\\$")
        data_cotacao <- tokens_financeiro[3]
        compone <- tokens_financeiro[4]
        preco_numerico <- as.numeric(str_replace(preco_unitario, ",", "."))
        preco_formatado <- if (!is.na(preco_numerico)) {
          str_replace(sprintf("%.4f", preco_numerico), "\\.", ",")
        } else {
          preco_unitario
        }
        all_quotes_list[[length(all_quotes_list) + 1]] <- tibble(
          `Número da Pesquisa`=state_vars$numero_pesquisa, UASG=state_vars$uasg, `Título da Pesquisa`=state_vars$titulo,
          Item=state_vars$item_num, CATMAT=state_vars$catmat, `Descrição do Item`=state_vars$item_desc,
          `Nº Cotação`=n_cotacao, Inciso=inciso, Nome=fornecedor, Quantidade=quantidade, Unidade="N/I",
          `Preço unitário`=preco_formatado, Data=data_cotacao, Compõe=compone,
          `Endereço Eletrônico` = NA_character_, Anexo = NA_character_
        )
      }
    }
  }
  return(all_quotes_list)
}

# --- FUNÇÃO PRINCIPAL / O "DETETIVE" ---
extract_price_data <- function(filepath) {
  text_from_pages <- pdf_text(filepath)
  full_text <- paste(text_from_pages, collapse = "\n")
  all_lines <- unlist(str_split(full_text, "\n"))
  state_vars <- list(numero_pesquisa=NA, uasg=NA, titulo=NA, item_num=NA, catmat=NA, item_desc=NA)
  final_results <- list()
  pesquisa_starts <- which(str_detect(all_lines, "Relatório de pesquisa de preço"))
  pesquisa_starts <- c(pesquisa_starts, length(all_lines) + 1)
  for (p in 1:(length(pesquisa_starts) - 1)) {
    start_line <- pesquisa_starts[p]
    end_line <- pesquisa_starts[p+1] - 1
    pesquisa_lines <- all_lines[start_line:end_line]
    header_idx <- which(str_detect(pesquisa_lines, "Número da Pesquisa\\s+UASG"))
    if(length(header_idx) > 0) {
      data_line <- pesquisa_lines[header_idx[1] + 1]
      parts <- str_squish(data_line) %>% str_split("\\s+") %>% .[[1]]
      if(length(parts) >= 2) { state_vars$numero_pesquisa <- parts[1]; state_vars$uasg <- parts[2] }
    }
    titulo_idx <- which(str_detect(pesquisa_lines, "^\\s*Título:"))
    if(length(titulo_idx) > 0) { state_vars$titulo <- str_remove(pesquisa_lines[titulo_idx[1]], "Título:") %>% str_squish() }
    item_starts <- which(str_detect(pesquisa_lines, "^\\s*Item:\\s*\\d+"))
    item_starts <- c(item_starts, length(pesquisa_lines) + 1)
    for (k in 1:(length(item_starts) - 1)) {
      item_start_line <- item_starts[k]
      item_end_line <- item_starts[k+1] - 1
      item_lines <- pesquisa_lines[item_start_line:item_end_line]
      state_vars$item_num <- str_extract(item_lines[1], "\\d+")
      desc_start_idx <- which(str_detect(item_lines, "Descrição do item"))
      desc_end_idx <- which(str_detect(item_lines, "Consolidação dos preços cotados"))
      if (length(desc_start_idx) > 0 && length(desc_end_idx) > 0) {
        full_desc <- paste(item_lines[(desc_start_idx[1]+1):(desc_end_idx[1]-1)], collapse=" ") %>% str_squish()
        desc_matches <- str_match(full_desc, "^(\\d+)\\s*-\\s*(.*)")
        if(!is.na(desc_matches[1,1])) { state_vars$catmat <- desc_matches[1,2]; state_vars$item_desc <- desc_matches[1,3] }
        else { state_vars$catmat <- "N/A"; state_vars$item_desc <- full_desc }
      }
      item_text <- paste(item_lines, collapse="\n")
      if (str_detect(item_text, "Cotação de preços para o item")) {
        final_results <- c(final_results, extract_format_C(item_lines, state_vars))
      } else {
        final_results <- c(final_results, extract_format_AB(item_lines, state_vars))
      }
    }
  }
  if (length(final_results) > 0) return(distinct(bind_rows(final_results)))
  else return(data.frame())
}

# --- Função de Extração de Medianas do PDF (do script 2) ---
extract_all_pdf_medians <- function(pdf_path) {
  tryCatch({
    pdf_pages <- pdf_text(pdf_path)
  }, error = function(e) {
    stop("Erro fatal ao ler o PDF. Verifique se o arquivo está no local correto e não está corrompido.")
  })
  full_pdf_text <- paste(pdf_pages, collapse = "\n\n")
  blocks <- str_split(full_pdf_text, "Item:\\s*")[[1]]
  if (length(blocks) < 2) {
    stop("ERRO: Nenhum 'Item:' foi encontrado para dividir o documento. A extração não pode continuar.")
  }
  item_blocks <- blocks[-1]
  results_df <- tibble(Item = integer(), `MEDIANA (PAINEL DE PREÇOS)` = double())
  for (block in item_blocks) {
    item_number <- as.integer(str_extract(block, "^\\d+"))
    median_value <- NA_real_
    if (!is.na(item_number)) {
      block_lines <- str_split(block, "\n")[[1]]
      header_line_idx <- which(str_detect(block_lines, "Menor Preço.*Média.*Mediana"))
      if (length(header_line_idx) > 0) {
        search_window <- block_lines[(header_line_idx[1] + 1):min(header_line_idx[1] + 5, length(block_lines))]
        for (line in search_window) {
          if (str_count(line, "R\\$") >= 3) {
            price_values <- str_extract_all(line, "R\\$\\s*[\\d,.]+")[[1]]
            if (length(price_values) >= 3) {
              median_str <- price_values[3]
              median_value <- as.numeric(str_replace(str_remove(median_str, "R\\$\\s*"), ",", "."))
              break
            }
          }
        }
      }
    }
    results_df <- results_df %>% add_row(Item = item_number, `MEDIANA (PAINEL DE PREÇOS)` = median_value)
  }
  return(results_df)
}

# ===================================================================================
# PARTE DA INTERFACE DO USUÁRIO (UI)
# Define a aparência da página web.
# ===================================================================================
ui <- fluidPage(
  theme = bslib::bs_theme(bootswatch = "cerulean"),
  
  titlePanel("Ferramenta de Processamento de Pesquisa de Preço"),
  
  sidebarLayout(
    sidebarPanel(
      width = 3,
      h4("1. Carregar Arquivo"),
      fileInput("pdf_file", "Selecione o arquivo PDF:",
                accept = c(".pdf")),
      
      hr(),
      
      h4("2. Processar e Gerar"),
      actionButton("process_button", "Processar PDF e Gerar Excel", icon = icon("cogs"), class = "btn-primary btn-lg"),
      
      hr(),
      
      h4("3. Baixar Resultado"),
      uiOutput("download_button_ui")
    ),
    
    mainPanel(
      width = 9,
      h3(icon("file-alt"), "Instruções e Status"),
      wellPanel(
        p("Bem-vindo! Esta ferramenta automatiza a extração e análise de dados de relatórios de pesquisa de preço em PDF."),
        tags$ol(
          tags$li("Clique em 'Selecione o arquivo PDF' para carregar o seu documento."),
          tags$li("Após o nome do arquivo aparecer, clique no botão azul 'Processar PDF e Gerar Excel'."),
          tags$li("Aguarde a mensagem de status indicar que o processo foi concluído."),
          tags$li("Um botão de download verde aparecerá. Clique nele para baixar sua planilha.")
        )
      ),
      h3(icon("info-circle"), "Status do Processamento"),
      verbatimTextOutput("status_text")
    )
  )
)

# ===================================================================================
# PARTE DO SERVIDOR (SERVER)
# Contém toda a lógica de processamento que reage às ações do usuário.
# ===================================================================================
server <- function(input, output, session) {
  
  resultado <- reactiveVal(NULL)
  log_text <- reactiveVal("Aguardando o upload do arquivo PDF...")
  
  observeEvent(input$pdf_file, {
    req(input$pdf_file)
    log_text(paste("Arquivo '", input$pdf_file$name, "' carregado. Pronto para processar."))
  })
  
  output$status_text <- renderText({
    log_text()
  })
  
  observeEvent(input$process_button, {
    req(input$pdf_file)
    
    log_text("Iniciando o processo...\nIsso pode levar alguns segundos.\n\n--- LOG DE PROCESSAMENTO ---")
    
    progress <- shiny::Progress$new()
    on.exit(progress$close())
    progress$set(message = "Processando PDF...", value = 0)
    
    input_file_path <- input$pdf_file$datapath
    
    tryCatch({
      
      progress$inc(0.2, detail = "Extraindo dados do PDF...")
      log_text(paste(log_text(), "\n[1/3] Extraindo dados..."))
      
      dados_extracao_pdf <- extract_price_data(input_file_path)
      
      if (nrow(dados_extracao_pdf) == 0) {
        stop("Nenhum dado válido foi extraído do PDF. Verifique o formato do arquivo.")
      }
      
      progress$inc(0.3, detail = "Realizando cálculos e conferência...")
      log_text(paste(log_text(), "\n[2/3] Realizando cálculos..."))
      
      all_pdf_medians <- extract_all_pdf_medians(input_file_path)
      
      extracao_df <- dados_extracao_pdf
      extracao_df$`Preço unitário` <- as.numeric(gsub(",", ".", as.character(extracao_df$`Preço unitário`)))
      
      base_data <- extracao_df %>%
        filter(Compõe == "Sim" & !is.na(`Preço unitário`)) %>%
        group_by(Item) %>%
        arrange(`Nº Cotação`) %>%
        mutate(price_num = paste0("PREÇO ", row_number())) %>%
        filter(row_number() <= 3) %>%
        summarise(
          CATMAT = first(CATMAT),
          `Descrição do Item` = first(`Descrição do Item`),
          prices_data = list(tibble(price_num, `Preço unitário`))
        ) %>%
        unnest(prices_data) %>%
        pivot_wider(names_from = price_num, values_from = `Preço unitário`) %>%
        ungroup()
      
      price_cols <- c("PREÇO 1", "PREÇO 2", "PREÇO 3")
      for (col in price_cols) {
        if (!col %in% names(base_data)) {
          base_data[[col]] <- NA_real_
        }
      }
      
      base_data$Item <- as.integer(base_data$Item)
      all_pdf_medians$Item <- as.integer(all_pdf_medians$Item)
      
      dados_conferencia <- base_data %>%
        left_join(all_pdf_medians, by = "Item") %>%
        arrange(Item) %>%
        mutate(
          excel_row = row_number() + 2,
          `MÉDIA DOS PREÇOS` = paste0("AVERAGE(D", excel_row, ":F", excel_row, ")"),
          `MEDIANA DOS PREÇOS` = paste0("MEDIAN(D", excel_row, ":F", excel_row, ")"),
          `DESVIO PADRÃO DOS PREÇOS` = paste0("STDEVPA(D", excel_row, ":F", excel_row, ")"),
          `COEFICIENTE DE VARIAÇÃO` = paste0("IFERROR(I", excel_row, "/G", excel_row, ", 0)"),
          `USAR MEDIANA?` = paste0('IF(J', excel_row, '>0.25, "SIM", "NÃO")'),
          `VALOR DE REFERÊNCIA` = paste0('IF(K', excel_row, '="SIM", H', excel_row, ', G', excel_row, ')'),
          `Valor unitário de referência = ou < que a mediana do Compras?` = paste0('IF(OR(ISBLANK(L', excel_row, '), ISBLANK(M', excel_row, ')), "Verificar", IF(L', excel_row, '<=M', excel_row, ', "ATENDE", "NÃO ATENDE"))')
        )
      
      progress$inc(0.4, detail = "Montando arquivo Excel...")
      log_text(paste(log_text(), "\n[3/3] Montando o arquivo Excel..."))
      
      aba1_data <- dados_extracao_pdf %>%
        select(any_of(c('Nº Cotação', 'Inciso', 'Nome', 'Quantidade', 'Unidade',
                        'Preço unitário', 'Data', 'Compõe', 'Endereço Eletrônico',
                        'Anexo', 'Número da Pesquisa', 'UASG', 'Título da Pesquisa',
                        'Item', 'CATMAT', 'Descrição do Item')))
      
      if ("Endereço Eletrônico" %in% names(aba1_data)) {
        urls <- na_if(aba1_data$`Endereço Eletrônico`, "")
        formulas_de_link <- ifelse(!is.na(urls), paste0('=HYPERLINK("', urls, '","', urls, '")'), NA)
        aba1_data$`Endereço Eletrônico` <- formulas_de_link
        class(aba1_data$`Endereço Eletrônico`) <- "formula"
      }
      
      output_cols <- c("Item", "CATMAT", "Descrição do Item", "PREÇO 1", "PREÇO 2", "PREÇO 3", "MÉDIA DOS PREÇOS", "MEDIANA DOS PREÇOS", "DESVIO PADRÃO DOS PREÇOS", "COEFICIENTE DE VARIAÇÃO", "USAR MEDIANA?", "VALOR DE REFERÊNCIA", "MEDIANA (PAINEL DE PREÇOS)", "Valor unitário de referência = ou < que a mediana do Compras?")
      aba2_data <- dados_conferencia %>% select(any_of(output_cols))
      
      formula_cols <- c("MÉDIA DOS PREÇOS", "MEDIANA DOS PREÇOS", "DESVIO PADRÃO DOS PREÇOS", "COEFICIENTE DE VARIAÇÃO", "USAR MEDIANA?", "VALOR DE REFERÊNCIA", "Valor unitário de referência = ou < que a mediana do Compras?")
      for(col in formula_cols){
        class(aba2_data[[col]]) <- "formula"
      }
      
      wb <- createWorkbook()
      
      addWorksheet(wb, "Extração_PDF")
      header_style_aba1 <- createStyle(textDecoration = "bold", fgFill = "#4F81BD", fontColour = "white", halign = "center", border = "TopBottomLeftRight")
      writeData(wb, "Extração_PDF", aba1_data, headerStyle = header_style_aba1)
      setColWidths(wb, "Extração_PDF", cols = 1:ncol(aba1_data), widths = "auto")
      
      addWorksheet(wb, "Conferência")
      regra_txt <- "Regra: Usar média se CV<=25%"
      col_start_regra <- which(names(aba2_data) == "DESVIO PADRÃO DOS PREÇOS")
      col_end_regra <- which(names(aba2_data) == "USAR MEDIANA?")
      writeData(wb, "Conferência", regra_txt, startCol = col_start_regra, startRow = 1)
      mergeCells(wb, "Conferência", cols = col_start_regra:col_end_regra, rows = 1)
      style_regra <- createStyle(halign = "center", textDecoration = "bold", fgFill = "#FCE4D6")
      addStyle(wb, "Conferência", style = style_regra, rows = 1, cols = col_start_regra:col_end_regra, gridExpand = TRUE)
      
      header_style_aba2 <- createStyle(textDecoration = "bold", fgFill = "#D9E1F2", halign = "center", valign = "center", border = "TopBottomLeftRight", wrapText = TRUE)
      writeData(wb, "Conferência", aba2_data, startRow = 2, headerStyle = header_style_aba2)
      
      currency_style <- createStyle(numFmt = "R$ #,##0.0000")
      percent_style <- createStyle(numFmt = "0.00%")
      currency_cols <- c("PREÇO 1", "PREÇO 2", "PREÇO 3", "MÉDIA DOS PREÇOS", "MEDIANA DOS PREÇOS", "DESVIO PADRÃO DOS PREÇOS", "VALOR DE REFERÊNCIA", "MEDIANA (PAINEL DE PREÇOS)")
      percent_cols <- c("COEFICIENTE DE VARIAÇÃO")
      
      for(col_name in names(aba2_data)){
        col_idx <- which(names(aba2_data) == col_name)
        if(col_name %in% currency_cols){
          addStyle(wb, "Conferência", style = currency_style, rows = 3:(nrow(aba2_data) + 2), cols = col_idx, gridExpand = TRUE, stack = TRUE)
        } else if (col_name %in% percent_cols){
          addStyle(wb, "Conferência", style = percent_style, rows = 3:(nrow(aba2_data) + 2), cols = col_idx, gridExpand = TRUE, stack = TRUE)
        }
      }
      setColWidths(wb, "Conferência", cols = 1:ncol(aba2_data), widths = "auto")
      
      resultado(wb)
      
      progress$inc(0.1, detail = "Concluído!")
      log_text(paste(log_text(), "\n\n--- SUCESSO! ---\nO arquivo Excel foi gerado. Clique no botão de download para baixá-lo."))
      
    }, error = function(e) {
      log_text(paste("ERRO DURANTE O PROCESSAMENTO:\n\n", e$message))
      resultado(NULL)
    })
  })
  
  output$download_button_ui <- renderUI({
    req(resultado())
    downloadButton("download_excel", "Baixar Planilha Gerada", icon = icon("download"), class = "btn-success btn-lg")
  })
  
  output$download_excel <- downloadHandler(
    filename = function() {
      paste0("Resultado_Final_", format(Sys.time(), "%Y-%m-%d_%H-%M-%S"), ".xlsx")
    },
    content = function(file) {
      saveWorkbook(resultado(), file, overwrite = TRUE)
    }
  )
}

# ===================================================================================
# INICIA A APLICAÇÃO SHINY
# ===================================================================================
shinyApp(ui = ui, server = server)