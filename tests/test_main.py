from foreign_tax_helper.main import main


def test_main(capsys):
    main()
    assert "ForeignTaxHelper" in capsys.readouterr().out
