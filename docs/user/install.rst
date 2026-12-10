.. _install:

Installing
==========

|docx| is hosted on PyPI as ``power-docx`` and installs with ``pip`` (or any
PyPI-compatible installer such as ``uv``)::

    pip install power-docx

The package is imported as ``power_docx``::

    from power_docx import Document

.. note:: |docx| is the actively-maintained fork of ``python-docx``. Because the
   import package is ``power_docx`` rather than ``docx``, the two can be
   installed side-by-side. When migrating code from ``python-docx``, replace
   ``docx`` with ``power_docx`` in imports.


Optional extras
---------------

YAML support for :func:`power_docx.compose.from_yaml` and YAML design tokens
needs ``PyYAML``, available as an extra::

    pip install "power-docx[yaml]"

Rendering pages to PDF/PNG (:doc:`render`) uses external tools that are not
installed by ``pip``: LibreOffice for docx-to-PDF conversion and either
Poppler's ``pdftoppm`` or the ``pypdfium2`` package for rasterizing pages.
Everything else works without them.


Dependencies
------------

* Python 3.10 or later
* lxml >= 4.6.4 (excluding 5.0.0, 5.0.1, and 5.1.0, which cannot parse a
  ``str`` containing an XML declaration)
* Pillow >= 10.3.0
* typing_extensions >= 4.9.0

``pip`` takes care of installing these for you.
