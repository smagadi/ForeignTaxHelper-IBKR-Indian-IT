from foriegn_tax_helper.main import main


def test_main(capsys):
    main()
    assert "ForiegnTaxHelper" in capsys.readouterr().out
