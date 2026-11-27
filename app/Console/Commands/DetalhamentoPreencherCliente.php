<?php

namespace App\Console\Commands;

use Illuminate\Console\Attributes\Description;
use Illuminate\Console\Attributes\Signature;
use Illuminate\Console\Command;
use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;

#[Signature('detalhamento:preencher-cliente {arquivo : Caminho do Detalhamento.xlsx (com as abas Detalhamento e Tarifador)}')]
#[Description('Preenche a coluna Cliente da aba de detalhamento (CDR) fazendo um PROCV do ID (e das variações ID -, ID --, ID +, ID ++) contra o ID da aba Tarifador, lendo o Centro de Custo correspondente. Cria a coluna "Data e ID" após ID ++ e usa como último critério de busca para os registros que sobrarem sem cliente.')]
class DetalhamentoPreencherCliente extends Command
{
    public function handle(): int
    {
        $arquivo = $this->argument('arquivo');

        if (! is_file($arquivo)) {
            $this->error("Arquivo não encontrado: {$arquivo}");

            return self::FAILURE;
        }

        $spreadsheet = IOFactory::load($arquivo);

        $abaTarifador = $spreadsheet->getSheetByName('Tarifador');

        if ($abaTarifador === null) {
            $this->error('Não foi encontrada a aba "Tarifador" no arquivo.');

            return self::FAILURE;
        }

        $abaDetalhamento = $this->encontrarAbaDetalhamento($spreadsheet, $abaTarifador);

        if ($abaDetalhamento === null) {
            $this->error('Não foi encontrada a aba de detalhamento (CDR) no arquivo.');

            return self::FAILURE;
        }

        [$mapaPorId, $mapaPorDataEId] = $this->montarMapasDoTarifador($abaTarifador);

        if ($mapaPorId === null || $mapaPorDataEId === null) {
            $this->error('A aba "Tarifador" precisa das colunas "ID", "Data e ID" e "Centro de Custo".');

            return self::FAILURE;
        }

        $resultado = $this->preencherClientes($abaDetalhamento, $mapaPorId, $mapaPorDataEId);

        if ($resultado === null) {
            $this->error('A aba de detalhamento precisa das colunas "Data", "Destino Formatado", "ID", "ID -", "ID --", "ID +", "ID ++" e "Cliente".');

            return self::FAILURE;
        }

        [$totalLinhas, $encontrados] = $resultado;

        (new Xlsx($spreadsheet))->save($arquivo);

        $this->info("Arquivo atualizado em: {$arquivo}");
        $this->line("Clientes encontrados: {$encontrados} de {$totalLinhas}");

        return self::SUCCESS;
    }

    private function encontrarAbaDetalhamento(Spreadsheet $spreadsheet, Worksheet $abaTarifador): ?Worksheet
    {
        foreach ($spreadsheet->getAllSheets() as $sheet) {
            if ($sheet !== $abaTarifador) {
                return $sheet;
            }
        }

        return null;
    }

    /**
     * @return array{0: ?array<string, ?string>, 1: ?array<string, ?string>}
     */
    private function montarMapasDoTarifador(Worksheet $aba): array
    {
        $linhas = $aba->toArray(null, true, true, false);
        $cabecalho = $linhas[0] ?? [];

        $indiceId = array_search('ID', $cabecalho, true);
        $indiceDataEId = array_search('Data e ID', $cabecalho, true);
        $indiceCentroCusto = array_search('Centro de Custo', $cabecalho, true);

        if ($indiceId === false || $indiceDataEId === false || $indiceCentroCusto === false) {
            return [null, null];
        }

        $mapaPorId = [];
        $mapaPorDataEId = [];

        foreach (array_slice($linhas, 1) as $linha) {
            $centro = $linha[$indiceCentroCusto] ?? null;
            $id = $linha[$indiceId] ?? null;
            $dataEId = $linha[$indiceDataEId] ?? null;

            if (! empty($id) && ! isset($mapaPorId[$id])) {
                $mapaPorId[$id] = $centro;
            }

            if (! empty($dataEId) && ! isset($mapaPorDataEId[$dataEId])) {
                $mapaPorDataEId[$dataEId] = $centro;
            }
        }

        return [$mapaPorId, $mapaPorDataEId];
    }

    /**
     * @param  array<string, ?string>  $mapaPorId
     * @param  array<string, ?string>  $mapaPorDataEId
     * @return array{0: int, 1: int}|null
     */
    private function preencherClientes(Worksheet $aba, array $mapaPorId, array $mapaPorDataEId): ?array
    {
        $linhas = $aba->toArray(null, true, true, false);
        $cabecalho = $linhas[0] ?? [];

        $indiceData = array_search('Data', $cabecalho, true);
        $indiceDestinoFormatado = array_search('Destino Formatado', $cabecalho, true);
        $indiceCliente = array_search('Cliente', $cabecalho, true);
        $indicesId = [
            array_search('ID', $cabecalho, true),
            array_search('ID -', $cabecalho, true),
            array_search('ID --', $cabecalho, true),
            array_search('ID +', $cabecalho, true),
            array_search('ID ++', $cabecalho, true),
        ];

        if (in_array(false, [$indiceData, $indiceDestinoFormatado, $indiceCliente, ...$indicesId], true)) {
            return null;
        }

        $indiceIdMaisMais = $indicesId[4];

        $novoCabecalho = $this->inserirApos($cabecalho, [$indiceIdMaisMais => ['Data e ID']]);
        $novasLinhas = [$novoCabecalho];
        $encontrados = 0;

        foreach (array_slice($linhas, 1) as $linha) {
            $dataEId = ($linha[$indiceData] ?? '').' - '.($linha[$indiceDestinoFormatado] ?? '');

            $cliente = null;

            foreach ($indicesId as $indice) {
                $chave = $linha[$indice] ?? null;

                if (! empty($chave) && isset($mapaPorId[$chave])) {
                    $cliente = $mapaPorId[$chave];
                    break;
                }
            }

            if ($cliente === null && isset($mapaPorDataEId[$dataEId])) {
                $cliente = $mapaPorDataEId[$dataEId];
            }

            if ($cliente !== null) {
                $encontrados++;
            }

            $linha[$indiceCliente] = $cliente ?? '';

            $novasLinhas[] = $this->inserirApos($linha, [$indiceIdMaisMais => [$dataEId]]);
        }

        $spreadsheet = $aba->getParentOrThrow();
        $indice = $spreadsheet->getIndex($aba);
        $titulo = $aba->getTitle();
        $spreadsheet->removeSheetByIndex($indice);

        $novaAba = $spreadsheet->createSheet($indice);
        $novaAba->setTitle($titulo);
        $novaAba->fromArray($novasLinhas, null, 'A1', true);

        foreach (range('A', $novaAba->getHighestColumn()) as $coluna) {
            $novaAba->getColumnDimension($coluna)->setAutoSize(true);
        }

        $novaAba->setAutoFilter("A1:{$novaAba->getHighestColumn()}{$novaAba->getHighestRow()}");

        return [count($novasLinhas) - 1, $encontrados];
    }

    /**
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
}
