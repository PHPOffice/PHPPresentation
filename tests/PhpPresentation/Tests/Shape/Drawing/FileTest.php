<?php

/**
 * This file is part of PHPPresentation - A pure PHP library for reading and writing
 * presentations documents.
 *
 * PHPPresentation is free software distributed under the terms of the GNU Lesser
 * General Public License version 3 as published by the Free Software Foundation.
 *
 * For the full copyright and license information, please read the LICENSE
 * file that was distributed with this source code. For the full list of
 * contributors, visit https://github.com/PHPOffice/PHPPresentation/contributors.
 *
 * @see        https://github.com/PHPOffice/PHPPresentation
 *
 * @license     http://www.gnu.org/licenses/lgpl.txt LGPL version 3
 */

declare(strict_types=1);

namespace PhpOffice\PhpPresentation\Tests\Shape\Drawing;

use PhpOffice\PhpPresentation\Exception\FileNotFoundException;
use PhpOffice\PhpPresentation\Exception\PhpPresentationException;
use PhpOffice\PhpPresentation\Shape\Drawing\File;
use PHPUnit\Framework\Attributes\DataProvider;
use PHPUnit\Framework\TestCase;

/**
 * Test class for Drawing element.
 *
 * @coversDefaultClass \PhpOffice\PhpPresentation\Shape\Drawing
 */
class FileTest extends TestCase
{
    public function testConstruct(): void
    {
        $object = new File();
        self::assertEmpty($object->getPath());
    }

    public function testPathBasic(): void
    {
        $this->expectException(FileNotFoundException::class);
        $this->expectExceptionMessage('The file "" doesn\'t exist');

        $object = new File();
        self::assertInstanceOf(File::class, $object->setPath());
    }

    public function testPathWithoutVerifyFile(): void
    {
        $object = new File();

        self::assertInstanceOf(File::class, $object->setPath('', false));
        self::assertEmpty($object->getPath());
    }

    public function testPathWithoutAnExtension(): void
    {
        $path = (string) tempnam(sys_get_temp_dir(), 'PhpPresentation');
        copy(dirname(__DIR__, 4) . '/resources/images/PhpPresentationLogo.png', $path);

        $object = new File();
        $object->setPath($path);

        // the name says nothing, so the contents have to
        self::assertEquals('png', $object->getExtension());
        self::assertStringEndsWith($object->getImageIndex() . '.png', $object->getIndexedFilename());

        unlink($path);
    }

    public function testPathWithRealFile(): void
    {
        $object = new File();

        $imagePath = dirname(__DIR__, 4) . '/resources/images/PhpPresentationLogo.png';

        self::assertInstanceOf(File::class, $object->setPath($imagePath, false));
        self::assertEquals($imagePath, $object->getPath());
        self::assertEquals(0, $object->getWidth());
        self::assertEquals(0, $object->getHeight());
    }

    /**
     * @dataProvider dataProviderMimeType
     */
    #[DataProvider('dataProviderMimeType')]
    public function testMimeType(string $pathFile, string $mimeType): void
    {
        $object = new File();
        self::assertInstanceOf(File::class, $object->setPath($pathFile));
        self::assertEquals($mimeType, $object->getMimeType());
    }

    public function testMimeTypeWhenTheFileBecomesUnavailable(): void
    {
        $path = dirname(__DIR__, 4) . '/resources/images/tiger.svg';
        $object = $this->createPartialMock(File::class, ['getPath']);
        // The SVG can be read, but the file is gone when the MIME probe opens it again.
        $object->expects(self::exactly(3))->method('getPath')->willReturn($path, $path, $path . '.missing');

        $this->expectException(PhpPresentationException::class);
        $object->getMimeType();
    }

    public function testPathOfAFileWithNoMeasurableSize(): void
    {
        $object = new File();

        // an SVG has no pixel size for `getimagesize()` to report -- it answers `false`, and
        // the warning that used to raise is what `failOnWarning` in phpunit.xml.dist catches
        $object->setPath(dirname(__DIR__, 4) . '/resources/images/tiger.svg');

        self::assertEquals(0, $object->getWidth());
        self::assertEquals(0, $object->getHeight());
    }

    public function testPathOfAMetafile(): void
    {
        $object = new File();

        // `getimagesize()` knows no metafile : phpoffice/wmf measures it
        $object->setPath(dirname(__DIR__, 4) . '/resources/images/fish.wmf');

        self::assertEquals(217, $object->getWidth());
        self::assertEquals(159, $object->getHeight());
        self::assertEquals('wmf', $object->getExtension());
    }

    public function testPathOfAMetafileWithoutAnExtension(): void
    {
        $path = (string) tempnam(sys_get_temp_dir(), 'PhpPresentation');
        copy(dirname(__DIR__, 4) . '/resources/images/inkscape_shapes_emfplus.emf', $path);

        $object = new File();
        $object->setPath($path);

        self::assertEquals(200, $object->getWidth());
        self::assertEquals(151, $object->getHeight());
        self::assertEquals('emf', $object->getExtension());
        self::assertEquals('image/x-emf', $object->getMimeType());
        self::assertStringEndsWith($object->getImageIndex() . '.emf', $object->getIndexedFilename());

        unlink($path);
    }

    /**
     * @return array<array<string>>
     */
    public static function dataProviderMimeType(): array
    {
        return [
            [
                dirname(__DIR__, 4) . '/resources/images/PhpPresentationLogo.png',
                'image/png',
            ],
            [
                dirname(__DIR__, 4) . '/resources/images/tiger.svg',
                'image/svg+xml',
            ],
            [
                dirname(__DIR__, 4) . '/resources/images/fish.wmf',
                'image/x-wmf',
            ],
            [
                dirname(__DIR__, 4) . '/resources/images/inkscape_shapes.emf',
                'image/x-emf',
            ],
            [
                dirname(__DIR__, 4) . '/resources/images/inkscape_shapes_emfplus.emf',
                'image/x-emf',
            ],
        ];
    }
}
