<?php

namespace App\Console\Commands;

use Carbon\Carbon;
use Illuminate\Console\Attributes\Description;
use Illuminate\Console\Attributes\Signature;
use Illuminate\Console\Command;
use Illuminate\Support\Str;
use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;
use RuntimeException;

#[Signature('detalhamento:formatar-tarifador {arquivo : Caminho do CSV (separado por , ou ;) ou planilha .xlsx/.xls do tarifador} {--saida= : Caminho do .xlsx de saída (padrão: mesmo diretório e nome, extensão .xlsx)} {--detalhamento= : Caminho do Detalhamento.xlsx onde a aba Tarifador será criada/substituída (padrão: Detalhamento.xlsx na mesma pasta do arquivo de entrada)}')]
#[Description('Formata o CSV ou planilha do tarifador: remove as 2 primeiras linhas, remove os segundos da Data/Hora, cria a coluna Destino formatado (adiciona DDD 11 a números de 8 ou 9 dígitos), cria as colunas ID e Data e ID (chaves de cruzamento com a aba Detalhamento) após Código de Conta, usa o Código de Conta como Centro de Custo quando for da Savoy (ex: Savoy Aricanduva) e copia o resultado para a aba Tarifador do Detalhamento.xlsx.')]
class DetalhamentoFormatarTarifador extends Command
{
    public function handle(): int
    {
        $entrada = $this->argument('arquivo');

        if (! is_file($entrada)) {
            $this->error("Arquivo não encontrado: {$entrada}");

            return self::FAILURE;
        }

        $saida = $this->option('saida')
            ?? Str::of($entrada)->beforeLast('.')->append('_formatado.xlsx')->toString();

        $detalhamento = $this->option('detalhamento')
            ?? dirname($entrada).'/Detalhamento.xlsx';

        $linhas = Str::lower(pathinfo($entrada, PATHINFO_EXTENSION)) === 'csv'
            ? $this->lerCsv($entrada)
            : $this->lerPlanilha($entrada);

        // Apaga a linha 1 (título do relatório) e a linha 2 (período/filtros).
        array_shift($linhas);
        array_shift($linhas);

        if ($linhas === []) {
            $this->error('O arquivo de entrada está vazio após remover as linhas 1 e 2.');

            return self::FAILURE;
        }

        $cabecalhoOriginal = array_shift($linhas);
        $indiceDataHora = array_search('Data/Hora', $cabecalhoOriginal, true);
        $indiceDestino = array_search('Destino', $cabecalhoOriginal, true);
        $indiceCodigoConta = array_search('Código de Conta', $cabecalhoOriginal, true);
        $indiceCentroCusto = array_search('Centro de Custo', $cabecalhoOriginal, true);
        $indiceValor = array_search('Valor(R$)', $cabecalhoOriginal, true);

        if ($indiceDataHora === false) {
            $this->error('Não foi encontrada a coluna "Data/Hora" no arquivo.');

            return self::FAILURE;
        }

        if ($indiceDestino === false) {
            $this->error('Não foi encontrada a coluna "Destino" no arquivo.');

            return self::FAILURE;
        }

        if ($indiceCodigoConta === false) {
            $this->error('Não foi encontrada a coluna "Código de Conta" no arquivo.');

            return self::FAILURE;
        }

        if ($indiceCentroCusto === false) {
            $this->error('Não foi encontrada a coluna "Centro de Custo" no arquivo.');

            return self::FAILURE;
        }

        $cabecalho = $this->inserirApos($cabecalhoOriginal, [
            $indiceDestino => ['Destino formatado'],
            $indiceCodigoConta => ['ID', 'Data e ID'],
        ]);

        $linhasSaida = [$cabecalho];

        foreach ($linhas as $colunas) {
            if ($colunas === [null] || $colunas === [] || blank($colunas[$indiceDataHora] ?? null)) {
                continue;
            }

            $dataHora = Carbon::createFromFormat('d/m/Y H:i:s', $colunas[$indiceDataHora]);
            $colunas[$indiceDataHora] = $dataHora->format('d/m/Y H:i');

            $destinoFormatado = $this->formatarDestino($colunas[$indiceDestino]);

            if ($indiceValor !== false) {
                $colunas[$indiceValor] = $this->converterValor($colunas[$indiceValor]);
            }

            if ($this->ehCodigoContaSavoy($colunas[$indiceCodigoConta] ?? null)) {
                $colunas[$indiceCentroCusto] = $colunas[$indiceCodigoConta];
            }

            // O formato Y-m-d "  " H:i espelha exatamente o ID gerado na aba Detalhamento,
            // para que o PROCV entre as duas abas encontre correspondência por igualdade de texto.
            $data = $dataHora->format('Y-m-d');
            $hora = $dataHora->format('H:i');
            $id = "{$data}  {$hora} - {$destinoFormatado}";
            $dataEId = "{$data} - {$destinoFormatado}";

            $linhasSaida[] = $this->inserirApos($colunas, [
                $indiceDestino => [$destinoFormatado],
                $indiceCodigoConta => [$id, $dataEId],
            ]);
        }

        $spreadsheet = $this->montarPlanilha($linhasSaida);
        (new Xlsx($spreadsheet))->save($saida);
        $this->info("Arquivo formatado gerado em: {$saida}");

        $this->copiarParaDetalhamento($linhasSaida, $detalhamento);
        $this->info("Aba 'Tarifador' atualizada em: {$detalhamento}");

        $this->line('Total de linhas processadas: '.(count($linhasSaida) - 1));

        return self::SUCCESS;
    }

    /**
     * A Savoy tem vários shoppings no mesmo Centro de Custo; o shopping vem no Código de Conta
     * (ex: "Savoy Aricanduva"). Nesses casos o Centro de Custo passa a ser o Código de Conta,
     * para separar de onde vem cada ligação.
     */
    private function ehCodigoContaSavoy(?string $codigoConta): bool
    {
        return Str::of($codigoConta ?? '')->trim()->lower()->startsWith('savoy');
    }

    /**
     * Converte o valor do tarifador (texto com vírgula decimal, ex: "0,04") em número,
     * para que a coluna Valor(R$) fique no formato Geral e possa ser somada na planilha.
     */
    private function converterValor(?string $valor): float
    {
        return (float) str_replace(',', '.', $valor ?? '0');
    }

    /**
     * Adiciona DDD 11 a números com 8 ou 9 dígitos e remove o 0 de discagem interurbana de números
     * com 12 ou 13 dígitos (ex: 021964742752 => 21964742752), deixando-os no mesmo formato do CDR.
     * Equivalente a: =SE(OU(NÚM.CARACT(D5)=9;NÚM.CARACT(D5)=8);11&D5;D5)
     */
    private function formatarDestino(string $destino): string
    {
        return match (true) {
            \in_array(\strlen($destino), [8, 9], true) => "11{$destino}",
            \in_array(\strlen($destino), [12, 13], true) && str_starts_with($destino, '0') => substr($destino, 1),
            default => $destino,
        };
    }

    /**
     * Insere, em uma única passagem, os valores de $insercoes logo após o índice de coluna
     * original correspondente (ex: [$indiceDestino => ['Destino formatado']]).
     *
     * @param  array<int, string|null>  $linha
     * @param  array<int, array<int, string>>  $insercoes
     * @return array<int, string|null>
     */
    private function inserirApos(array $linha, array $insercoes): array
    {
        $resultado = [];

        foreach ($linha as $i => $valor) {
            $resultado[] = $valor;

            if (isset($insercoes[$i])) {
                array_push($resultado, ...$insercoes[$i]);
            }
        }

        return $resultado;
    }

    /**
     * @param  array<int, array<int, string|null>>  $linhas
     */
    private function montarPlanilha(array $linhas): Spreadsheet
    {
        $spreadsheet = new Spreadsheet;
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->fromArray($linhas, null, 'A1', true);

        foreach (range('A', $sheet->getHighestColumn()) as $coluna) {
            $sheet->getColumnDimension($coluna)->setAutoSize(true);
        }

        $sheet->setAutoFilter("A1:{$sheet->getHighestColumn()}{$sheet->getHighestRow()}");

        return $spreadsheet;
    }

    /**
     * @param  array<int, array<int, string|null>>  $linhas
     */
    private function copiarParaDetalhamento(array $linhas, string $detalhamento): void
    {
        $spreadsheet = is_file($detalhamento)
            ? IOFactory::load($detalhamento)
            : new Spreadsheet;

        if ($spreadsheet->sheetNameExists('Tarifador')) {
            $spreadsheet->removeSheetByIndex($spreadsheet->getIndex($spreadsheet->getSheetByName('Tarifador')));
        }

        $sheet = $spreadsheet->createSheet();
        $sheet->setTitle('Tarifador');
        $sheet->fromArray($linhas, null, 'A1', true);

        foreach (range('A', $sheet->getHighestColumn()) as $coluna) {
            $sheet->getColumnDimension($coluna)->setAutoSize(true);
        }

        $sheet->setAutoFilter("A1:{$sheet->getHighestColumn()}{$sheet->getHighestRow()}");

        (new Xlsx($spreadsheet))->save($detalhamento);
    }

    /**
     * Lê a primeira aba de uma planilha (.xlsx/.xls), convertendo cada célula preenchida para texto.
     *
     * @return array<int, array<int, string|null>>
     */
    private function lerPlanilha(string $caminho): array
    {
        $linhas = IOFactory::load($caminho)->getActiveSheet()->toArray(null, true, false, false);

        return array_map(
            fn (array $linha) => array_map(fn (mixed $valor) => $valor === null ? null : (string) $valor, $linha),
            $linhas,
        );
    }

    /**
     * Lê o CSV do tarifador (ISO-8859-1) e converte cada campo para UTF-8.
     * O separador (, ou ;) é detectado pela linha de cabeçalho (3ª linha), pois o sistema exporta nos dois formatos.
     *
     * @return array<int, array<int, string|null>>
     */
    private function lerCsv(string $caminho): array
    {
        $handle = fopen($caminho, 'r');

        if ($handle === false) {
            throw new RuntimeException("Não foi possível abrir o arquivo: {$caminho}");
        }

        $separador = $this->detectarSeparador($caminho);
        $linhas = [];

        while (($linha = fgetcsv($handle, 0, $separador, '"')) !== false) {
            $linhas[] = array_map(
                fn (?string $valor) => $valor === null ? null : mb_convert_encoding($valor, 'UTF-8', 'ISO-8859-1'),
                $linha,
            );
        }

        fclose($handle);

        return $linhas;
    }

    private function detectarSeparador(string $caminho): string
    {
        $cabecalho = array_slice(file($caminho, FILE_IGNORE_NEW_LINES) ?: [], 2, 1)[0] ?? '';

        return substr_count($cabecalho, ';') > substr_count($cabecalho, ',') ? ';' : ',';
    }
}
