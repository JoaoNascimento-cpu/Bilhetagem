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

#[Signature('detalhamento:formatar-csv {arquivo : Caminho do CSV (separado por ;) ou planilha .xlsx/.xls de detalhamento a formatar} {--saida= : Caminho do .xlsx de saída (padrão: mesmo diretório e nome, extensão .xlsx)}')]
#[Description('Formata um CSV ou planilha de detalhamento (CDR): separa data e hora, cria janelas de horário (hora -/--/+/++), remove o DDI do destino, monta os ID\'s (Data+Hora+Telefone) com as mesmas janelas e adiciona a coluna Cliente após o Preço, exportando para XLSX.')]
class DetalhamentoFormatarCsv extends Command
{
    /**
     * Sufixo de cada variação => deslocamento em minutos aplicado à hora original.
     * Gera, nessa ordem: hora, hora -, hora --, hora +, hora ++ (e o mesmo para ID).
     */
    private const array VARIACOES_MINUTOS = [
        '' => 0,
        ' -' => -1,
        ' --' => -2,
        ' +' => 1,
        ' ++' => 2,
    ];

    public function handle(): int
    {
        $entrada = $this->argument('arquivo');

        if (! is_file($entrada)) {
            $this->error("Arquivo não encontrado: {$entrada}");

            return self::FAILURE;
        }

        $saida = $this->option('saida')
            ?? Str::of($entrada)->beforeLast('.')->append('_formatado.xlsx')->toString();

        $linhas = Str::lower(pathinfo($entrada, PATHINFO_EXTENSION)) === 'csv'
            ? $this->lerCsv($entrada)
            : $this->lerPlanilha($entrada);

        if ($linhas === []) {
            $this->error('O arquivo de entrada está vazio.');

            return self::FAILURE;
        }

        $cabecalhoOriginal = array_shift($linhas);
        $indiceData = array_search('Data', $cabecalhoOriginal, true);
        $indiceDestino = array_search('Destino', $cabecalhoOriginal, true);
        $indicePreco = array_search('Preco', $cabecalhoOriginal, true);

        if ($indiceData === false) {
            $this->error('Não foi encontrada a coluna "Data" no arquivo.');

            return self::FAILURE;
        }

        if ($indiceDestino === false) {
            $this->error('Não foi encontrada a coluna "Destino" no arquivo.');

            return self::FAILURE;
        }

        if ($indicePreco === false) {
            $this->error('Não foi encontrada a coluna "Preco" no arquivo.');

            return self::FAILURE;
        }

        $cabecalhoIds = array_map(fn (string $sufixo) => "ID{$sufixo}", array_keys(self::VARIACOES_MINUTOS));

        $cabecalho = [
            'Data',
            ...array_map(fn (string $sufixo) => "hora{$sufixo}", array_keys(self::VARIACOES_MINUTOS)),
            ...$this->montarColunasRestantes($cabecalhoOriginal, $indiceData, [
                $indiceDestino => ['Destino Formatado', ...$cabecalhoIds],
                $indicePreco => ['Cliente'],
            ]),
        ];

        $spreadsheet = new Spreadsheet;
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->setTitle('Detalhamento');
        $sheet->fromArray($cabecalho, null, 'A1', true);

        $linhaExcel = 2;

        foreach ($linhas as $colunas) {
            if ($colunas === [null] || $colunas === [] || blank($colunas[$indiceData] ?? null)) {
                continue;
            }

            $dataHora = Carbon::createFromFormat('Y-m-d H:i:s', $colunas[$indiceData]);
            $data = $dataHora->format('Y-m-d');
            $destinoFormatado = $this->formatarDestino($colunas[$indiceDestino]);
            $colunas[$indicePreco] = $this->converterPreco($colunas[$indicePreco]);

            $horas = [];
            foreach (self::VARIACOES_MINUTOS as $sufixo => $minutos) {
                $horas[$sufixo] = $dataHora->clone()->addMinutes($minutos)->format('H:i');
            }

            $ids = array_map(
                fn (string $hora) => "{$data}  {$hora} - {$destinoFormatado}",
                $horas,
            );

            $linhaSaida = [
                $data,
                ...array_values($horas),
                ...$this->montarColunasRestantes($colunas, $indiceData, [
                    $indiceDestino => [$destinoFormatado, ...array_values($ids)],
                    $indicePreco => [''],
                ]),
            ];

            $sheet->fromArray($linhaSaida, null, "A{$linhaExcel}", true);
            $linhaExcel++;
        }

        foreach (range('A', $sheet->getHighestColumn()) as $coluna) {
            $sheet->getColumnDimension($coluna)->setAutoSize(true);
        }

        $sheet->setAutoFilter("A1:{$sheet->getHighestColumn()}{$sheet->getHighestRow()}");

        (new Xlsx($spreadsheet))->save($saida);

        $this->info("Arquivo formatado gerado em: {$saida}");
        $this->line('Total de linhas processadas: '.$linhaExcel - 2);

        return self::SUCCESS;
    }

    /**
     * Remove o DDI (55) de números com 12 ou 13 dígitos, mantendo o DDD à frente do número.
     * Equivalente a: =SE(OU(NÚM.CARACT(J2)=12;NÚM.CARACT(J2)=13);EXT.TEXTO(J2;3;NÚM.CARACT(J2)-1);J2)
     */
    private function formatarDestino(string $destino): string
    {
        return \in_array(\strlen($destino), [12, 13], true)
            ? substr($destino, 2)
            : $destino;
    }

    /**
     * Converte o preço do CDR (texto com vírgula decimal, ex: "0,040000") em número,
     * para que a coluna fique no formato Geral e possa ser somada na planilha.
     */
    private function converterPreco(?string $preco): float
    {
        return (float) str_replace(',', '.', $preco ?? '0');
    }

    /**
     * Retorna as colunas originais (exceto Data), inserindo os valores de $insercoes logo após
     * o índice de coluna original correspondente (ex: [$indiceDestino => ['Destino Formatado']]).
     *
     * @param  array<int, string|null>  $linha
     * @param  array<int, array<int, string>>  $insercoes
     * @return array<int, string|null>
     */
    private function montarColunasRestantes(array $linha, int $indiceData, array $insercoes): array
    {
        $resultado = [];

        foreach ($linha as $indice => $valor) {
            if ($indice === $indiceData) {
                continue;
            }

            $resultado[] = $valor;

            if (isset($insercoes[$indice])) {
                array_push($resultado, ...$insercoes[$indice]);
            }
        }

        return $resultado;
    }

    /**
     * @return array<int, array<int, string|null>>
     */
    private function lerCsv(string $caminho): array
    {
        $handle = fopen($caminho, 'r');

        if ($handle === false) {
            throw new RuntimeException("Não foi possível abrir o arquivo: {$caminho}");
        }

        $linhas = [];

        while (($linha = fgetcsv($handle, 0, ';', '"')) !== false) {
            $linhas[] = $linha;
        }

        fclose($handle);

        return $linhas;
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
}
