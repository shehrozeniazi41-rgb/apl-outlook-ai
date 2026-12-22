#!/usr/bin/env python3
"""Generate the add-in PNG icons during GitHub Pages deployment."""
import base64, pathlib

ICONS = {
    'icon-128.png': (
        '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'
    ),
    'icon-16.png': (
        'iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAABK0lEQVR4nGMU9yv/z0ABYEHmnFzUTJQm87haTANOLmpmMK/cQFDz'
        'vZiNDCcXzYcbwkSqZgYGBgbRq4lw1zLh07A0y4bhxbRQhpnJFgwMDAwMSkv8UWi8BghwszHYaYoz/P/PwOCmK8XAxcaCoRmvAb6G'
        'MgyszEwMa049ZOBkY2bw0JfCqg6nAQEmsgw/f/9laNt4meHvv/8MgSZyxBsgzs/BYKkqynDs9muG5x++M5y9/5bBQUucQYCbjTgD'
        '/IxkGZgYGRkctSQYXkwLZTBTFmFgZWZi8DGQIc6AQFM5hvdffzHI5a1lkMhazaBUsJ7h84/fDEGmmN5gwaKfwatrLwr/268/DKpF'
        'G7ApxZ8OiAFMDAyQtH2yPYBoTSfbA+BJmRE5N5KTmRgpzc4AZ7dXOthGcvUAAAAASUVORK5CYII='
    ),
    'icon-32.png': (
        'iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAACE0lEQVR4nO2XzWsTQRiHn2yamhaa4gdpaJWEFq30oFRtp2IhigdB'
        '0VaoTQu1h/4FBQ/SQ08B8w8IuQePBprexEuh9bApvVWlKBGjYEQDfuNHTD0Upht3aibirCD+TjOzs/N75n13X2Z8HZeub/IX1aQa'
        'tDNJI2Zier4+gJ1JIuYWjADYmaQLwvLKHEDMLbiiKwFMm+8EYZk2L0zlKEzldoSwVC/9SXNV2ymjADoyCtB9a0TZdkpZB+pJ9Owj'
        'd+1MzVg8eYeNF+9+CaHSb0UgcTKmNaajhgGCAT8Xj+13jY8NRvFbPvMAF/q7aAsGAFh7UuZx6T0A4VCQ030R8wCJoZhs384Xya4+'
        'lf0JxzMjAJ27WxnuDQNQqW6yuPaMbL4on5870kl7a7M5gCsiiuXbyvPSgxLlD18olj+yWigD0NxkcfnEAXMA40NR2XbuPJvfTkOi'
        'wTRo14GB7r30hNtkPz0jSM8I17z+2B4ORkI8KrlrgkraERhvYGcJR6TqSSsCuwJ+Ro5v5/bsjbvcf/6mZs6pQ2Gys3EAxkSU1OI6'
        '36v1T3taETh/tItQy9a///LtZ5c5QL7wmk9fKwBE2luIH+7QWVoPwPnxLT0sKed8q1S5t/FK9nVLs1YKJm8uay12Nb2iNc+pf/s8'
        '8B9AG0BMz2OnRj0ztVOj8oIiI+AVhNO8BsALiJ/NAXyq27GXl1MlgJf6AZtOnwLBGNwkAAAAAElFTkSuQmCC'
    ),
    'icon-64.png': (
        'iVBORw0KGgoAAAANSUhEUgAAAEAAAABACAYAAACqaXHeAAAEFUlEQVR4nO2bS0wTURSG/+kDyqO8LG9LG2p8BJEISEk0mrggYQGi'
        'sZAY4t4NW+PChXGh7g1LI4adiRRNjBtNVDaYSsAHBhM1oRIeCSoPEUGpCxyclnPbaXvvjB36r6Y9pyfnfPfMvXemuVJp+8UQdrAs'
        'ah2H71wVmQd3ec9fVuUnxeqAVCs8UrFAMAFEFu695OeWlBYavtYR9pkFggSgLD7VCo+UEgQFwbTtBwYqHgivgbqdwwAYrXhZ0SBs'
        '64DIHxhFrJq2AMhkjFi8LLk2ZReQHbCTZAJ2xujLiuwC1TvB/1Ufuwe3rqv7T8X9+5S+BZTFU5/VKGUBsIqNF0LKAuClNAC9E0hU'
        'rAkv3olQ01Ug12bBmxvtsFnNTJ+BwCQu3BpWFa+6/1TSq4CmANrqnVGLB4DWukrYbVYsra6riplI0Uppegt0Nbti+tisZrQ37NYg'
        'm01pBsC5KwdeT7Eq306vW2wyCmkGoNPrgiSp823yOOBy5IhN6K80A+Dzxm5/WZIE+DTqAk0AeD0OuItzSdvE9CL5vS+OjklGmgDw'
        'MSa/2YVVXL47Stpcjhw0eRwCs9qUcACZVjPa652k7f5IEEMTc5hbXCXtXc1ugZltSjiA1roK5GVZSZs/EMRGKIQHI59Je1v97pj7'
        'hmQlHABrSZuc/46Xn+YBAP7AJOljt1nRWlcpKjUAggGU5Nlw4kApafMHglvXgU/z+PxlhfTrVLF5SkZCAZxtcsFsoqdy5aiHQsDg'
        'yyDpd3x/Kcrys4TkBwgGwJr9308vYnxqIew71m1gNkk401TFPTdZwgDUOgtwoCKftPmJ0X4d/IYPs0ukv8jVQBiAzihJs0abAgMA'
        '+8rzUOss5JHWNgkBYDFJON1It+2rya/4OLdM2gYYYAB1T5KJSMj7gJM15XDYM0nboapCzPT64o555kgVrtx7hfXfG8mmFyYhHSBi'
        '6SrKzcTJmjLucbkDyM/OQEttBe+wAKLPK4mKO4DTjU5kWMTMrS0Hy1GQk8E1JvdMRYySLKvFhI4G+sEqUXGdBD0ldtS7i0jbk/EZ'
        'nLv5XFWcXbmZGLveBguxi+xqduP2sw9J5akU1w6INvkp9/6xNL/8E0MTc6TtsLsIe8rscefGEjcAkrS596e09msDj8am4orHejYA'
        '+L405Qbg6N4SVBZlk7bHb6ex+EPde35ZD0enmGu+z+uCidP7Mm4Aom991be/rIWVNTx9N0vayguycGxfSdwxKXGbBHv6XqCn7wWv'
        'cACA7t4hrvEopeyfo7yUBqB3AnorDUDvBPRWGoDeCeitNAC9E9BbJuDfSYrIYyZGlFyjXHO6A+SLndAFkaMPMDrAiBBYNYUBUJIx'
        'EoRoJ8e2dYDRIMQ6Npc+OJk+Oqvy9HiqgeB2eNro+gMh/yFW7Vhn9QAAAABJRU5ErkJggg=='
    ),
    'icon-80.png': (
        'iVBORw0KGgoAAAANSUhEUgAAAFAAAABQCAYAAACOEfKtAAAE7klEQVR4nO2dzU+cRRzHv8+yu4UFutuVBZbuwqZrCmqpUugu8bUx'
        '9S0YoAicTHv35KVpPLQePHgxPfQ/0JheTEgVQT3ZxIMS3tTGYlKKVhCotJFSDUTqrqfdsrvPzDzPzDPzIDuf2/M888zMfvj9Zp63'
        'DEZD77ksNNx4eU+c+Og9J/vhOunT57nOM+xE4F6TRsKOTEsCzcSl37liq1O7nYn3+0v2WRHJFLhT3l6TRmKnTJZEosByFFeMFZEe'
        '0xO1PACFv500/psKNKugXGE5KBGYM63lPSTnwiwKCwRqeWRIEqkprGGTF6ijj41ZFOoIFEQLFMRo6D2XLaf0XXjz04LtQx/32a4j'
        'd4GdPn2+vCKwWB5pnx3KSqAMykYgLdJEorBsBMpCCxSkbATSZluemTgH9zsRp7kwcBRvnWy1VLb73S/w69pfkntkjV0RgR7DwMDx'
        'ZsvlB1MtXO2YRZpI9AG7JAKfb6tHY7DKcvnBVDM+GPuJqy1RYcXsiggcSidslU9EapBK1snpjE1cF1i9z4vXnmqyfR5vGjuN6wJ7'
        'OmII+O2PJH2dMfi9rnfffYFDab5ICgb8eLndfuQ6jasCo6EqPHM4wn0+r3wncVXgG6kWeAyDeHxq4S7+zZDf+7/4RCPCNftkdM0y'
        'rgpkRdCH39zEd/NrxOO+Cg/6u+JOd8sWrglsjx9Aa3Q/8fg/DzL48odljM4sUesZcnk2dk3gcDf9h1+dW8X9rW2Mf/87MllyGnck'
        'wkg21DrdPcu4ItDrMXCqi37rlou8Pza2MDF/h1rWzcnEFYEnHm9EXS158N9+kMFXPy7nt0dn6Wk8mGoBZS6SiisCWRHz9dwqNja3'
        '89tjs0vUNI6FA+h+lP9ySATlAmsrfXjlKP0CuHjiuH1vC5M371LPGXYpjZUL7O2ModJXQTxenL45WGn8+jF6vbJQLpCVvlfnbhek'
        'b46x2SVQshi1lT68+qT6WzulAmPhANJJ+lj12cyi6f6V9U1MLtBn42Gbj8WcQKnAoTR9tiSlb47PGWn8wmMNiOyv5O0eF0oFDnKm'
        'b47RGXoaV3gMDDCuL51GmcBjiTCS9fQ7hlFC+uZYWd/E9C/02Zj1R3IaZe9EhrsTzDKXzqRw6UxKqJ32eAhtTUH8vHxPqB6rKIlA'
        'X4UHfZ3qnpqovLVTIvDkkSgOVPtVNAUAGDjeTH3O6CRKBKoel6KhKjzbWq+kLekCgwE/XjoSld1MCarSWLrA/s64K2/PejoOcr3t'
        's4v0FliRcOvO30hfGLdd79OHIxh5+wTxeMDvRU/HQXwycct23XaQGhqJSA26Dj1CLTMy+RtX3d/eWMPK+ia1jIqX71IFWhmHeAVm'
        's8CVKfqF93Nt9YiGrH9zw4NUgawIuLa4jhurG9z1s+R7DAOnbHz1xYM0gelkHVrqqqllRibFxqdri39ifvU+tYzsB63SBLKu/TLZ'
        'LDMFrTAyRY/CtqYg2uMh4XZISJuFz16extnL07Kqz3Nx/Doujl+X3g4J1z8u+r+jBQqiBQqiBQqiBQqiBQqiBQqiBQqiBQqiBQri'
        'AR4urGW2BJymkJ3rJQA6AoXRAgXJC9RpzKY4fQEdgcIUCNRRSMYs+gCTCNQSSyHJAxgprCWyHZgK3Gm6nCVaWYRWL4NsgiPLIBdU'
        'qBfiJqKXgjfB8aXgzdhrMpX8MwJNKf8BLBFxY6Nv1j8AAAAASUVORK5CYII='
    ),
}

def main():
    assets = pathlib.Path(__file__).resolve().parent.parent / 'assets'
    assets.mkdir(exist_ok=True)
    for name, encoded in ICONS.items():
        (assets / name).write_bytes(base64.b64decode(encoded))
        print('wrote', assets / name)

if __name__ == '__main__':
    main()
