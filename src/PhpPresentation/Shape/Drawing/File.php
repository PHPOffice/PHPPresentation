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

namespace PhpOffice\PhpPresentation\Shape\Drawing;

use PhpOffice\Common\File as CommonFile;
use PhpOffice\PhpPresentation\Exception\FileNotFoundException;
use PhpOffice\PhpPresentation\Exception\PhpPresentationException;
use PhpOffice\PhpPresentation\Shared\Metafile;

class File extends AbstractDrawingAdapter
{
    /**
     * @var string
     */
    protected $path = '';

    /**
     * Get Path.
     */
    public function getPath(): string
    {
        return $this->path;
    }

    /**
     * Set Path.
     *
     * @param string $pValue File path
     * @param bool $pVerifyFile Verify file
     */
    public function setPath(string $pValue = '', bool $pVerifyFile = true): self
    {
        if ($pVerifyFile) {
            if (!file_exists($pValue)) {
                throw new FileNotFoundException($pValue);
            }
        }
        $this->path = $pValue;

        if ($pVerifyFile) {
            if (0 == $this->width && 0 == $this->height) {
                // Not every file a shape can carry is one `getimagesize()` can measure -- an SVG
                // and a video both come back as `false`, and a size of nothing is what they had
                // before this asked.
                $imageSize = getimagesize($this->getPath());
                if (!is_array($imageSize)) {
                    // a metafile has a size too, which only phpoffice/wmf can measure
                    $imageSize = Metafile::getImageSize(CommonFile::fileGetContents($this->getPath()));
                }
                if (is_array($imageSize)) {
                    [$this->width, $this->height] = $imageSize;
                }
            }
        }

        return $this;
    }

    public function getContents(): string
    {
        return CommonFile::fileGetContents($this->getPath());
    }

    public function getExtension(): string
    {
        $extension = pathinfo($this->getPath(), PATHINFO_EXTENSION);
        if ('' !== $extension || !CommonFile::fileExists($this->getPath())) {
            return $extension;
        }

        // a path is free to carry no extension; the contents still say what the image is
        $contents = CommonFile::fileGetContents($this->getPath());
        $image = getimagesizefromstring($contents);
        if (is_array($image)) {
            return (string) image_type_to_extension($image[2], false);
        }
        $mimeType = Metafile::getMimeType($contents);

        return null !== $mimeType ? (string) Metafile::getExtension($mimeType) : '';
    }

    public function getMimeType(): string
    {
        if (!CommonFile::fileExists($this->getPath())) {
            throw new FileNotFoundException($this->getPath());
        }
        $contents = CommonFile::fileGetContents($this->getPath());
        $image = getimagesizefromstring($contents);

        if (is_array($image)) {
            return image_type_to_mime_type($image[2]);
        }

        $mimeType = Metafile::getMimeType($contents) ?? @mime_content_type($this->getPath());
        if (false === $mimeType) {
            throw new PhpPresentationException('Could not determine the MIME type of the drawing file.');
        }

        return $mimeType;
    }

    public function getIndexedFilename(): string
    {
        $output = str_replace('.' . $this->getExtension(), '', pathinfo($this->getPath(), PATHINFO_FILENAME));
        $output .= $this->getImageIndex();
        $output .= '.' . $this->getExtension();
        $output = str_replace(' ', '_', $output);

        return $output;
    }
}
